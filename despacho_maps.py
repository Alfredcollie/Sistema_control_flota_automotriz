# -*- coding: utf-8 -*-
"""Cliente de Google Maps para Planificación de Despacho.

La clave se lee, en orden:
  1) variable de entorno GOOGLE_MAPS_API_KEY
  2) llavero del sistema (servicio ControlFlota)
  3) config_local.json -> google_maps_api_key (compatibilidad)

La ventana de configuración guarda la clave en el llavero. No se reescribe en
el código ni se registra en los logs.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import unicodedata
import urllib.error
import urllib.parse
import urllib.request
from difflib import SequenceMatcher

try:
    import keyring
except Exception:
    keyring = None


SERVICIO_LLAVERO = "ControlFlota"
CLAVE_LLAVERO = "GOOGLE_MAPS_API_KEY"
URL_GEOCODING = "https://maps.googleapis.com/maps/api/geocode/json"
TIMEOUT_GEOCODING = 15


class ErrorMaps(Exception):
    pass


# =========================================================
# CLAVE
# =========================================================
def _leer_config():
    try:
        from app_paths import CONFIG_FILE
        ruta = str(CONFIG_FILE)
        if os.path.exists(ruta):
            with open(ruta, "r", encoding="utf-8-sig") as f:
                return json.load(f) or {}
    except Exception:
        pass
    return {}


def obtener_clave(config=None):
    """Devuelve (clave, origen) o ('', '')."""
    clave = str(os.environ.get("GOOGLE_MAPS_API_KEY", "") or "").strip()
    if clave:
        return clave, "variable de entorno GOOGLE_MAPS_API_KEY"
    if keyring is not None:
        try:
            valor = keyring.get_password(SERVICIO_LLAVERO, CLAVE_LLAVERO)
            if valor and str(valor).strip():
                return str(valor).strip(), "llavero del sistema"
        except Exception:
            pass
    cfg = config if isinstance(config, dict) else _leer_config()
    for nombre in ("google_maps_api_key", "maps_api_key", "GOOGLE_MAPS_API_KEY"):
        valor = str(cfg.get(nombre) or "").strip()
        if valor:
            return valor, "config_local.json"
    return "", ""


def guardar_clave(clave):
    clave = str(clave or "").strip()
    if not clave:
        raise ErrorMaps("La clave de Google Maps está vacía.")
    if keyring is None:
        raise ErrorMaps(
            "No está disponible el llavero del sistema (keyring). "
            "Puede usar la variable de entorno GOOGLE_MAPS_API_KEY.")
    try:
        keyring.set_password(SERVICIO_LLAVERO, CLAVE_LLAVERO, clave)
    except Exception as e:
        raise ErrorMaps("No se pudo guardar la clave en el llavero: %s" % e)
    return True


def eliminar_clave():
    if keyring is None:
        return False
    try:
        keyring.delete_password(SERVICIO_LLAVERO, CLAVE_LLAVERO)
        return True
    except Exception:
        return False


def clave_configurada():
    clave, origen = obtener_clave()
    return bool(clave), origen


# =========================================================
# UTILIDADES DE DIRECCIÓN
# =========================================================
def normalizar_texto(valor):
    s = unicodedata.normalize("NFKD", str(valor or "")).encode(
        "ascii", "ignore").decode("ascii")
    s = re.sub(r"[^a-z0-9]+", " ", s.lower())
    return " ".join(s.split())


def construir_consulta(direccion, distrito):
    direccion = str(direccion or "").strip()
    distrito = str(distrito or "").strip()
    partes = [direccion]
    texto = normalizar_texto(direccion)
    if distrito and normalizar_texto(distrito) not in texto:
        partes.append(distrito)
        texto = texto + " " + normalizar_texto(distrito)
    if "lima" not in texto:
        partes.append("Lima")
        texto = texto + " lima"
    if "peru" not in texto:
        partes.append("Perú")
    return ", ".join(p for p in partes if p)


def hash_consulta(consulta):
    return hashlib.sha256(
        normalizar_texto(consulta).encode("utf-8")).hexdigest()


def _distrito_coincide(esperado, detectado, direccion_formateada=""):
    a = normalizar_texto(esperado)
    if not a:
        return False
    candidatos = [normalizar_texto(detectado), normalizar_texto(direccion_formateada)]
    for b in candidatos:
        if not b:
            continue
        if a == b or a in b or b in a:
            return True
        if SequenceMatcher(None, a, b).ratio() >= 0.86:
            return True
    return False


def _componentes(resultado):
    salida = {}
    for c in resultado.get("address_components") or []:
        nombre = c.get("long_name") or ""
        for tipo in c.get("types") or []:
            salida.setdefault(tipo, []).append(nombre)
    return salida


def _distrito_detectado(componentes):
    for tipo in ("locality", "sublocality_level_1", "administrative_area_level_3",
                 "administrative_area_level_2"):
        valores = componentes.get(tipo) or []
        if valores:
            return valores[0]
    return ""


def _get_json(url, params, timeout=TIMEOUT_GEOCODING):
    url_final = url + "?" + urllib.parse.urlencode(params)
    req = urllib.request.Request(
        url_final, headers={"User-Agent": "ControlFlota-Despacho/1.0"})
    try:
        with urllib.request.urlopen(req, timeout=timeout) as respuesta:
            cuerpo = respuesta.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        detalle = ""
        try:
            detalle = e.read().decode("utf-8", "replace")[:400]
        except Exception:
            pass
        raise ErrorMaps("Google Maps respondió HTTP %s. %s" % (e.code, detalle))
    except Exception as e:
        raise ErrorMaps("No se pudo conectar con Google Maps: %s" % e)
    try:
        return json.loads(cuerpo)
    except Exception:
        raise ErrorMaps("Respuesta no válida de Google Maps.")


def geocodificar(direccion, distrito, clave=None):
    """Geocodifica una dirección y valida el distrito.

    Devuelve un dict con estado 'validada', 'revisar' o 'sin_resultado'.
    No acepta automáticamente resultados aproximados ni de distrito distinto.
    """
    if not str(direccion or "").strip():
        raise ErrorMaps("La dirección está vacía.")
    if not str(distrito or "").strip():
        raise ErrorMaps("El distrito está vacío.")
    clave = str(clave or "").strip() or obtener_clave()[0]
    if not clave:
        raise ErrorMaps(
            "No hay clave de Google Maps configurada. "
            "Use «🗺 Google Maps» para cargarla.")
    consulta = construir_consulta(direccion, distrito)
    datos = _get_json(URL_GEOCODING, {
        "address": consulta,
        "language": "es",
        "region": "pe",
        "components": "country:PE",
        "key": clave,
    })
    status = str(datos.get("status") or "")
    if status == "ZERO_RESULTS":
        return {
            "consulta": consulta, "estado": "sin_resultado", "elegido": None,
            "candidatos": [], "mensaje": "Google no encontró la dirección.",
        }
    if status != "OK":
        mensaje = datos.get("error_message") or status or "Error desconocido"
        raise ErrorMaps("Google Geocoding: %s (%s)" % (status, mensaje))

    candidatos = []
    for r in (datos.get("results") or [])[:5]:
        geo = r.get("geometry") or {}
        loc = geo.get("location") or {}
        comp = _componentes(r)
        distrito_det = _distrito_detectado(comp)
        precision = str(geo.get("location_type") or "")
        parcial = bool(r.get("partial_match"))
        formateada = str(r.get("formatted_address") or "")
        coincide = _distrito_coincide(distrito, distrito_det, formateada)
        confiable = (
            not parcial
            and precision in ("ROOFTOP", "RANGE_INTERPOLATED")
            and coincide
        )
        candidato = {
            "lat": loc.get("lat"), "lng": loc.get("lng"),
            "place_id": r.get("place_id") or "",
            "direccion_normalizada": formateada,
            "distrito_detectado": distrito_det,
            "precision": precision,
            "partial_match": parcial,
            "distrito_coincide": coincide,
            "confiable": confiable,
            "componentes": comp,
        }
        if candidato["lat"] is None or candidato["lng"] is None:
            continue
        candidatos.append(candidato)

    elegido = next((c for c in candidatos if c["confiable"]), None)
    estado = "validada" if elegido else ("revisar" if candidatos else "sin_resultado")
    if not candidatos:
        mensaje = "Google no devolvió coordenadas utilizables."
    elif elegido:
        mensaje = "Dirección validada con el distrito."
    else:
        mensaje = ("Google devolvió coincidencias, pero no tienen confianza "
                   "suficiente o el distrito no coincide. Revise manualmente.")
    return {
        "consulta": consulta,
        "estado": estado,
        "elegido": elegido,
        "candidatos": candidatos,
        "mensaje": mensaje,
    }
