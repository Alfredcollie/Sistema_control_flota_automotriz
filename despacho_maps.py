# -*- coding: utf-8 -*-
"""Cliente de mapas para Planificación de Despacho.

Por defecto usa OpenRouteService (matriz) y Photon (geocodificación) a través
de la API propia en Render. Esa API guarda ORS_API_KEY en su entorno. En el
escritorio solo se guarda el token de servicio MAPAS_API_TOKEN en el llavero
del sistema; no se escribe en el código ni se registra en los logs.

La geocodificación intenta primero Photon. Si Photon no valida la dirección y
la API informa que LocationIQ está configurado, se hace un reintento con
LocationIQ. Si la matriz no puede consultarse y no hay respuesta de la API,
se usan distancias Haversine marcadas como estimación local.

La rama histórica de Google Maps queda disponible únicamente si se configura
FLOTA_MAPAS_MOTOR=google. El valor por defecto es "heigit".
"""
from __future__ import annotations

import hashlib
import json
import math
import os
import re
import threading
import time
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
CLAVE_LLAVERO = "MAPAS_API_TOKEN"
MOTOR_MAPAS = os.environ.get("FLOTA_MAPAS_MOTOR", "heigit").strip().lower() or "heigit"
URL_API_MAPAS = os.environ.get(
    "FLOTA_MAPAS_API_URL", "https://api-flota-blackcube.onrender.com").rstrip("/")
URL_GEOCODING = "https://maps.googleapis.com/maps/api/geocode/json"
TIMEOUT_GEOCODING = 15
URL_RUTAS_MATRIZ = "https://routes.googleapis.com/distanceMatrix/v2:computeRouteMatrix"
TIMEOUT_RUTAS = 45
HAVERSINE_RADIO_TIERRA_M = 6371008.8
HAVERSINE_FACTOR_CALLE = 1.30
HAVERSINE_VELOCIDAD_KMH = 24.0
MATRIZ_LADO_MAX = 20
# Google permite 3,000 elementos (orígenes × destinos) por minuto para
# Compute Route Matrix. Se reserva un margen para no rozar el límite.
LIMITE_ELEMENTOS_MATRIZ_MINUTO = 2900
VENTANA_CUOTA_MATRIZ_SEG = 60.0
RENDIMIENTO_MATRIZ_POR_MINUTO = 2800
_ENVIOS_MATRIZ = []
_CANDADO_MATRIZ = threading.Lock()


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
    """Devuelve (token de la API de mapas, origen) o ('', '').

    El token no se guarda en config_local.json: solo se lee del entorno o del
    llavero protegido del sistema operativo.
    """
    clave = str(os.environ.get("MAPAS_API_TOKEN", "") or "").strip()
    if clave:
        return clave, "variable de entorno MAPAS_API_TOKEN"
    if keyring is not None:
        try:
            valor = keyring.get_password(SERVICIO_LLAVERO, CLAVE_LLAVERO)
            if valor and str(valor).strip():
                return str(valor).strip(), "llavero del sistema"
        except Exception:
            pass
    return "", ""


def guardar_clave(clave):
    clave = str(clave or "").strip()
    if not clave:
        raise ErrorMaps("El token de la API de mapas está vacío.")
    if keyring is None:
        raise ErrorMaps(
            "No está disponible el llavero del sistema (keyring). "
            "No se guardará el token en texto plano.")
    try:
        keyring.set_password(SERVICIO_LLAVERO, CLAVE_LLAVERO, clave)
    except Exception as e:
        raise ErrorMaps(
            "No se pudo guardar el token en el llavero del sistema: %s" % e)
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


_MARCAS_FIN_DIRECCION = re.compile(
    r"\b(?:A\s+LA\s+ESPALDA|URBANIZACI[OÓ]N|URB|DEPARTAMENTO|DEPARTMENT|"
    r"DEPT|DEPTO|DPTO|DEPA|APARTAMENTO|APTO|INTERIOR|INT|PISO|OFICINA|REFERENCIA|REF|FRENTE|"
    r"ALTURA|ESQUINA|ESQ|CRUCE|CUADRA|CDRA)\b",
    flags=re.IGNORECASE,
)
_MARCAS_UNIDAD = re.compile(
    r"\b(?:TORRE|EDIFICIO|EDIF|CONDOMINIO|BLOCK|BLOQUE|MZ|MANZANA|LOTE|"
    r"CHALET|CASA)\b",
    flags=re.IGNORECASE,
)


def direccion_para_reintento(direccion):
    """Dirección más simple para un segundo intento cuando el primero falla.

    Quita urbanización, departamento, torre/interior y referencias que suelen
    confundir al geocodificador, y expande abreviaturas comunes. No se usa
    para reemplazar el primer resultado: solo se prueba si el primero no
    resultó confiable.
    """
    s = str(direccion or "").strip()
    if not s:
        return ""
    s = re.sub(r"(?i)\bAVDA\.?\b", "Avenida", s)
    s = re.sub(r"(?i)\bAV\.?\b", "Avenida", s)
    s = re.sub(r"(?i)\bJR\.?\b", "Jirón", s)
    s = re.sub(r"(?i)\bPJE\.?\b", "Pasaje", s)
    # El número de puerta se conserva, pero sin prefijos como «Nro. 214»,
    # que algunos proveedores interpretan como nombre de lugar y devuelven
    # un candidato equivocado.
    s = re.sub(
        r"(?i)\b(?:NRO\.?|N°|Nº|N\.°|N\.º|NUMERO|NÚMERO|NUM\.?|NÚM\.?|NO\.?)"
        r"\s*(?=\d)", "", s)
    s = re.sub(r"#\s*(?=\d)", "", s)
    s = _MARCAS_FIN_DIRECCION.split(s, maxsplit=1)[0]
    s = s.strip(" ,.;-/")
    return re.sub(r"\s+", " ", s)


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


def _distrito_coincide_estricto(esperado, detectado, direccion_formateada=""):
    """Compara el distrito completo, sin aceptar prefijos o sufijos."""
    a = normalizar_texto(esperado)
    if not a:
        return False
    if normalizar_texto(detectado) == a:
        return True
    return a in {
        normalizar_texto(parte)
        for parte in str(direccion_formateada or "").split(",")
        if normalizar_texto(parte)
    }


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


def _distrito_en_reversa(esperado, lat, lng, clave=None):
    """Confirma el distrito del pedido con geocodificación inversa.

    En Lima, la búsqueda directa a veces devuelve solo la localidad «Lima» y
    omite el distrito. Se consulta la coordenada encontrada: primero la
    geocodificación inversa normal y, si no basta, el área administrativa
    de nivel 3 (el distrito político).
    """
    if lat is None or lng is None:
        return None
    clave = str(clave or "").strip() or obtener_clave()[0]
    if not clave:
        return None
    for result_type in (None, "administrative_area_level_3"):
        params = {
            "latlng": "%s,%s" % (lat, lng),
            "language": "es",
            "region": "pe",
            "key": clave,
        }
        if result_type:
            params["result_type"] = result_type
        try:
            datos = _get_json(URL_GEOCODING, params)
        except Exception:
            continue
        if str(datos.get("status") or "") != "OK":
            continue
        for r in (datos.get("results") or [])[:5]:
            # Primero los nombres de componentes (distrito/localidad), luego
            # la dirección formateada como respaldo.
            textos = []
            for comp in r.get("address_components") or []:
                tipos = set(comp.get("types") or [])
                if tipos & {
                    "locality", "sublocality_level_1",
                    "administrative_area_level_3",
                    "administrative_area_level_2",
                }:
                    nombre = comp.get("long_name") or ""
                    if nombre:
                        textos.append(nombre)
            formateada = r.get("formatted_address") or ""
            if formateada:
                textos.append(formateada)
            for texto in textos:
                if _distrito_coincide(esperado, "", texto):
                    return texto
    return None


_PALABRAS_NO_CALLE = set("""
    a al de del el la las los y en con por para e o un una
    av avenida avda calle ca c jr jiron pasaje pje alle
    urbanizacion urb res residencial edificio edif condominio condiminio
    cond torre dpto depto departamento department depa int interior piso
    oficina of mz manzana lote lt cuadra cdra esq esquina altura alt ref
    referencia frente espalda cruce parque plaza alameda via prolongacion pro
""".split())


def _tokens_calle(texto):
    return {
        t for t in normalizar_texto(texto).split()
        if t not in _PALABRAS_NO_CALLE and not t.isdigit() and len(t) >= 3
    }


def _numeros_calle(texto):
    return set(re.findall(r"\d+", normalizar_texto(texto)))


def _verificar_direccion_por_reversa(esperado, direccion, lat, lng, clave=None):
    """Confirma distrito y, si hace falta, calle/número usando el punto inverso.

    Algunos resultados de Geocoding traen ``partial_match=True`` o una
    dirección formateada con la avenida cercana en vez de la calle del
    condominio. La geocodificación inversa de la coordenada suele devolver la
    calle real. Se exige que el distrito del pedido aparezca en la respuesta
    inversa y que, para coincidencias parciales, también coincidan una palabra
    de la calle y el número de puerta.
    """
    if lat is None or lng is None:
        return {"distrito": False, "calle": False}
    clave = str(clave or "").strip() or obtener_clave()[0]
    if not clave:
        return {"distrito": False, "calle": False}
    base = {"latlng": "%s,%s" % (lat, lng), "language": "es",
            "region": "pe", "key": clave}
    try:
        datos = _get_json(URL_GEOCODING, base)
    except Exception:
        return {"distrito": False, "calle": False}
    resultados = list(datos.get("results") or [])
    distrito_ok = False
    distrito_nombre = ""
    for r in resultados:
        textos = []
        for c in r.get("address_components") or []:
            tipos = set(c.get("types") or [])
            if tipos & {
                "locality", "sublocality_level_1",
                "administrative_area_level_3",
                "administrative_area_level_2",
            }:
                textos.append(c.get("long_name") or "")
        # El nombre del componente es el distrito limpio que se guarda;
        # la dirección formateada queda como respaldo.
        textos.append(r.get("formatted_address") or "")
        for texto in textos:
            if texto and _distrito_coincide(esperado, "", texto):
                distrito_ok = True
                distrito_nombre = texto
                break
        if distrito_ok:
            break
    if not distrito_ok:
        # En Lima el distrito político puede estar solo como área administrativa
        # de nivel 3 en una consulta inversa con result_type.
        try:
            datos3 = _get_json(URL_GEOCODING, dict(
                base, result_type="administrative_area_level_3"))
            for r in (datos3.get("results") or [])[:3]:
                for c in r.get("address_components") or []:
                    if "administrative_area_level_3" in (c.get("types") or []):
                        nombre = c.get("long_name") or ""
                        if nombre and _distrito_coincide(esperado, "", nombre):
                            distrito_ok = True
                            distrito_nombre = nombre
                            break
                if distrito_ok:
                    break
        except Exception:
            pass
    tokens_input = _tokens_calle(direccion)
    numeros_input = _numeros_calle(direccion)
    calle_ok = False
    for r in resultados:
        comp = _componentes(r)
        texto_resultado = " ".join(
            [r.get("formatted_address") or ""] +
            list(comp.get("route") or []))
        tokens_resultado = _tokens_calle(texto_resultado)
        numeros_resultado = set()
        for n in comp.get("street_number") or []:
            numeros_resultado |= _numeros_calle(n)
        if (tokens_input & tokens_resultado) and (
                numeros_input & numeros_resultado):
            calle_ok = True
            break
    return {
        "distrito": distrito_ok,
        "distrito_nombre": distrito_nombre,
        "calle": calle_ok,
    }


_INICIO_LUGAR = re.compile(
    r"^(?:edificio|edif|residencial|res|condominio|cond|centro comercial|cc|"
    r"hospital|colegio|universidad|club)\b", re.IGNORECASE)


def _es_nombre_de_lugar(direccion):
    return bool(_INICIO_LUGAR.match(normalizar_texto(direccion)))


def _lugar_coincide_resultado(resultado, direccion_limpia):
    """Para edificios con nombre: exige que el nombre esencial esté en Google."""
    elegido = (resultado or {}).get("elegido") or {}
    comp = elegido.get("componentes") or {}
    if not isinstance(comp, dict):
        return False
    texto = " ".join(
        [elegido.get("direccion_normalizada") or ""] +
        list(comp.get("route") or []))
    tokens_limpios = _tokens_calle(direccion_limpia)
    return bool(tokens_limpios and tokens_limpios <= _tokens_calle(texto))


_TORRE = re.compile(r"\btorre\b", re.IGNORECASE)
_FIN_IDENTIFICADOR_TORRE = {
    "int", "interior", "dpto", "depto", "departamento", "department",
    "dept", "piso", "oficina", "ref", "referencia", "frente", "alt",
    "altura", "cdra", "cuadra", "urb", "urbanizacion",
}


def _identificador_torre(texto):
    m = _TORRE.search(normalizar_texto(texto))
    if not m:
        return ""
    tokens = re.findall(r"[a-z0-9]+", normalizar_texto(texto)[m.end():])
    partes = []
    for token in tokens:
        if token in _FIN_IDENTIFICADOR_TORRE or len(partes) == 2:
            break
        partes.append(token)
    return "".join(partes)


def _torre_coincide(direccion, direccion_formateada):
    """Devuelve True si la torre pedida aparece en el resultado de Google."""
    torre = _identificador_torre(direccion)
    return bool(torre and torre == _identificador_torre(direccion_formateada))


def geocodificar(direccion, distrito, clave=None, _permitir_fallback=True,
                 permitir_aproximada=True):
    """Geocodifica una dirección y valida el distrito.

    Devuelve un dict con estado 'validada', 'validada_aproximada', 'revisar'
    o 'sin_resultado'. Exige distrito coincidente. Con
    ``permitir_aproximada=True``, LocationIQ se acepta como ``validada`` si
    coinciden distrito y calle y la dirección original trae número, aunque
    el proveedor no devuelva ``house_number``; el candidato conserva la marca
    ``numero_original_no_confirmado``. ``validada_aproximada`` queda para
    casos sin número o correcciones aprendidas sin precisión de edificio.
    """
    if MOTOR_MAPAS != "google":
        return _geocodificar_heigit(
            direccion, distrito, clave=clave,
            permitir_aproximada=permitir_aproximada)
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
        torre_ok = _torre_coincide(direccion, formateada)
        confiable = (
            (
                not parcial
                and precision in ("ROOFTOP", "RANGE_INTERPOLATED")
                and coincide
            )
            or (
                # Un edificio con nombre/torre puede devolver el centro de su
                # propio huella como GEOMETRIC_CENTER. Solo se acepta si
                # Google conserva el mismo identificador de torre pedido.
                precision == "GEOMETRIC_CENTER"
                and coincide
                and torre_ok
            )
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
            "torre_verificada": torre_ok,
            "componentes": comp,
        }
        if candidato["lat"] is None or candidato["lng"] is None:
            continue
        candidatos.append(candidato)

    elegido = next((c for c in candidatos if c["confiable"]), None)
    # Si Google no devolvió el distrito o marcó coincidencia parcial, se
    # confirma con la coordenada. El distrito ya viene en la tabla y la
    # geocodificación inversa también permite comprobar la calle real.
    if not elegido:
        for candidato in candidatos:
            if candidato.get("precision") not in (
                    "ROOFTOP", "RANGE_INTERPOLATED"):
                continue
            revisada = _verificar_direccion_por_reversa(
                distrito, direccion, candidato.get("lat"),
                candidato.get("lng"), clave)
            if not revisada.get("distrito"):
                continue
            if candidato.get("partial_match") and not revisada.get("calle"):
                continue
            if revisada.get("distrito_nombre"):
                candidato["distrito_detectado"] = revisada["distrito_nombre"]
            if revisada.get("calle"):
                candidato["calle_verificada_inversa"] = True
            candidato["distrito_coincide"] = True
            candidato["distrito_verificado"] = "geocodificacion_inversa"
            candidato["confiable"] = True
            elegido = candidato
            break
    # Si la dirección con departamento/referencia/urbanización no se pudo
    # validar, se prueba una versión limpia. Esto evita, por ejemplo, que
    # «JR EL BOSQUE 124 URB LAS CASUARINAS» desvíe el pin a otra calle.
    if not elegido and _permitir_fallback:
        direccion_limpia = direccion_para_reintento(direccion)
        if (direccion_limpia
                and normalizar_texto(direccion_limpia)
                != normalizar_texto(direccion)):
            por_reintento = geocodificar(
                direccion_limpia, distrito, clave,
                _permitir_fallback=False)
            if por_reintento.get("estado") == "validada":
                punto = por_reintento.get("elegido") or {}
                confirmada = _verificar_direccion_por_reversa(
                    distrito, direccion, punto.get("lat"), punto.get("lng"), clave)
                es_lugar = (
                    _es_nombre_de_lugar(direccion_limpia)
                    and not punto.get("partial_match")
                    and punto.get("precision") in ("ROOFTOP", "RANGE_INTERPOLATED")
                    and _lugar_coincide_resultado(por_reintento, direccion_limpia)
                )
                if confirmada.get("distrito") and (
                        confirmada.get("calle") or es_lugar):
                    if confirmada.get("calle"):
                        punto["calle_verificada_inversa"] = True
                    if es_lugar:
                        punto["lugar_verificado"] = True
                    if confirmada.get("distrito_nombre"):
                        punto["distrito_detectado"] = confirmada["distrito_nombre"]
                    por_reintento["consulta_principal"] = consulta
                    por_reintento["consulta_reintento"] = por_reintento.get("consulta")
                    return por_reintento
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


# =========================================================
# ROUTES API — MATRIZ DE TIEMPOS CON TRÁFICO
# =========================================================
def estimar_demora_matriz_minutos(num_puntos):
    """Estimación aproximada de la espera por la cuota de Route Matrix."""
    try:
        n = int(num_puntos)
    except Exception:
        return 0
    if n <= 0:
        return 0
    if MOTOR_MAPAS != "google":
        # ORS permite 40 solicitudes de matriz por minuto. Cada bloque tiene
        # como máximo 59x59 puntos. Para los volúmenes normales (<= 200
        # pedidos) son 16 solicitudes: no hay espera por límite de tasa.
        llamadas = int(math.ceil(n / 59.0)) ** 2
        return max(0, int(math.ceil(llamadas / 40.0)) - 1)
    elementos = n * n
    if elementos <= LIMITE_ELEMENTOS_MATRIZ_MINUTO:
        return 0
    return max(0, (elementos + RENDIMIENTO_MATRIZ_POR_MINUTO - 1)
               // RENDIMIENTO_MATRIZ_POR_MINUTO - 1)


def _reservar_cuota_matriz(elementos):
    """Espera antes de un bloque para no pasar la cuota por minuto."""
    try:
        elementos = int(elementos)
    except Exception:
        raise ErrorMaps("Tamaño de bloque de Routes API no válido.")
    if elementos <= 0 or elementos > LIMITE_ELEMENTOS_MATRIZ_MINUTO:
        raise ErrorMaps("Bloque de Routes API fuera del límite permitido.")
    while True:
        with _CANDADO_MATRIZ:
            ahora = time.monotonic()
            while (_ENVIOS_MATRIZ
                   and ahora - _ENVIOS_MATRIZ[0][0]
                   >= VENTANA_CUOTA_MATRIZ_SEG):
                _ENVIOS_MATRIZ.pop(0)
            usado = sum(cantidad for _t, cantidad in _ENVIOS_MATRIZ)
            if usado + elementos <= LIMITE_ELEMENTOS_MATRIZ_MINUTO:
                _ENVIOS_MATRIZ.append((ahora, elementos))
                return
            if not _ENVIOS_MATRIZ:
                espera = 1.0
            else:
                espera = (VENTANA_CUOTA_MATRIZ_SEG
                          - (ahora - _ENVIOS_MATRIZ[0][0]))
        time.sleep(max(0.5, min(float(espera) + 0.15, 10.0)))


def _es_error_cuota(error):
    texto = str(error or "").lower()
    return ("429" in texto or "resource_exhausted" in texto
            or "quota exceeded" in texto or "cuota de uso" in texto)


def _post_json(url, payload, headers, timeout=TIMEOUT_RUTAS):
    """Envía JSON a Google y devuelve la respuesta decodificada.

    La clave va en el encabezado X-Goog-Api-Key, nunca en la URL ni en los
    mensajes de error.
    """
    req = urllib.request.Request(
        url, data=json.dumps(payload).encode("utf-8"),
        headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=timeout) as respuesta:
            cuerpo = respuesta.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        detalle = ""
        try:
            detalle = e.read().decode("utf-8", "replace")[:1200]
        except Exception:
            pass
        mensaje = detalle
        try:
            datos_error = json.loads(detalle)
            if isinstance(datos_error, list):
                datos_error = datos_error[0] if datos_error else {}
            error = (datos_error or {}).get("error") or {}
            mensaje = error.get("message") or detalle
            estado = error.get("status") or str(e.code)
            if e.code == 429 or estado == "RESOURCE_EXHAUSTED":
                raise ErrorMaps(
                    "Google Routes API alcanzó su cuota de uso (HTTP 429). "
                    + str(mensaje))
            if e.code == 403 or estado == "PERMISSION_DENIED":
                raise ErrorMaps(
                    "Google Routes API rechazó el acceso (PERMISSION_DENIED). "
                    "Revisa en Google Cloud que la cuenta de facturación del "
                    "proyecto esté activa y que Routes API esté habilitada y "
                    "permitida para la clave. Para geocodificar también debe "
                    "estar habilitada Geocoding API. Detalle: "
                    + str(mensaje))
            raise ErrorMaps("Google Routes API: %s. %s" % (estado, mensaje))
        except ErrorMaps:
            raise
        except Exception:
            if e.code == 429:
                raise ErrorMaps(
                    "Google Routes API alcanzó su cuota de uso (HTTP 429).")
            raise ErrorMaps("Google Routes API respondió HTTP %s. %s" % (e.code, mensaje))
    except Exception as e:
        raise ErrorMaps("No se pudo conectar con Google Routes API: %s" % e)
    try:
        return json.loads(cuerpo)
    except Exception:
        raise ErrorMaps("Respuesta no válida de Google Routes API.")


def _distancia_haversine_m(lat1, lng1, lat2, lng2):
    """Distancia en línea recta (metros) entre dos coordenadas."""
    rad = math.radians
    p1, p2 = rad(float(lat1)), rad(float(lat2))
    dp = rad(float(lat2) - float(lat1))
    dl = rad(float(lng2) - float(lng1))
    a = (math.sin(dp / 2.0) ** 2
         + math.cos(p1) * math.cos(p2) * math.sin(dl / 2.0) ** 2)
    return 2.0 * HAVERSINE_RADIO_TIERRA_M * math.asin(
        min(1.0, math.sqrt(max(0.0, a))))


def _matriz_rutas_haversine_local(origenes, destinos, motivo=""):
    """Matriz de emergencia: distancia Haversine convertida a valores viales.

    No es una ruta real ni usa tráfico: es una estimación local para poder
    seguir trabajando si la API de mapas no responde. Cada celda queda marcada
    con ``estimado_local`` para que la interfaz avise al usuario.
    """
    origenes = [_punto_lista(p) for p in origenes]
    destinos = [_punto_lista(p) for p in destinos]
    motivo = str(motivo or "No se pudo consultar la API de mapas.").strip()[:300]
    filas = []
    for lat1, lng1 in origenes:
        fila = []
        for lat2, lng2 in destinos:
            recta = _distancia_haversine_m(lat1, lng1, lat2, lng2)
            distancia = int(round(recta * HAVERSINE_FACTOR_CALLE))
            if distancia <= 0:
                duracion = 0
                distancia = 0
            else:
                metros_por_segundo = HAVERSINE_VELOCIDAD_KMH * 1000.0 / 3600.0
                duracion = max(1, int(round(distancia / metros_por_segundo)))
            fila.append({
                "duration_sec": duracion,
                "distance_m": distancia,
                "estimado_local": True,
                "motivo_estimacion": motivo,
            })
        filas.append(fila)
    return filas


def matriz_rutas(origenes, destinos, clave=None, departure_time=None,
                 permitir_estimacion_local=True):
    """Devuelve la matriz de tiempo/distancia.

    Primero consulta la API configurada (ORS+Photon por Render u Google Maps
    según la rama histórica). Si falla y ``permitir_estimacion_local`` es
    verdadero, devuelve una estimación Haversine marcada como local; no es
    equivalente a tiempos reales de ruta.
    """
    if not origenes or not destinos:
        return []
    try:
        return _matriz_rutas_remota(
            origenes, destinos, clave=clave, departure_time=departure_time)
    except ErrorMaps as e:
        if not permitir_estimacion_local:
            raise
        return _matriz_rutas_haversine_local(
            origenes, destinos, motivo=str(e))


def _matriz_rutas_remota(origenes, destinos, clave=None,
                         departure_time=None):
    """Devuelve la matriz de tiempo/distancia de la API configurada.

    ``origenes`` y ``destinos`` son listas de (latitud, longitud). El
    resultado es una matriz [origen][destino] con:
        {"duration_sec": 1234, "distance_m": 5678}
    o None si Google no devolvió una ruta para ese par.

    Se divide en bloques de 20 x 20 para respetar el límite de la API.
    ``departure_time`` es un RFC3339 con zona horaria (por ejemplo
    ``2026-12-23T08:00:00-05:00``); si no se envía, Google usa el tráfico
    actual. Una fecha pasada no debe enviarse.
    """
    if MOTOR_MAPAS != "google":
        return _matriz_rutas_heigit(origenes, destinos, clave=clave)
    clave = str(clave or "").strip() or obtener_clave()[0]
    if not clave:
        raise ErrorMaps(
            "No hay clave de Google Maps configurada. "
            "Use «🗺 Google Maps» para cargarla.")
    if not origenes or not destinos:
        return []
    origenes = list(origenes)
    destinos = list(destinos)
    matriz = [[None for _ in destinos] for _ in origenes]

    def _waypoint(coord):
        lat, lng = coord
        return {"waypoint": {"location": {"latLng": {
            "latitude": float(lat), "longitude": float(lng)}}}}

    for i0 in range(0, len(origenes), MATRIZ_LADO_MAX):
        for j0 in range(0, len(destinos), MATRIZ_LADO_MAX):
            bloque_o = origenes[i0:i0 + MATRIZ_LADO_MAX]
            bloque_d = destinos[j0:j0 + MATRIZ_LADO_MAX]
            payload = {
                "origins": [_waypoint(c) for c in bloque_o],
                "destinations": [_waypoint(c) for c in bloque_d],
                "travelMode": "DRIVE",
                "routingPreference": "TRAFFIC_AWARE",
                "languageCode": "es",
                "units": "METRIC",
            }
            if departure_time:
                payload["departureTime"] = str(departure_time)
            elementos_bloque = len(bloque_o) * len(bloque_d)
            datos = None
            for intento in range(3):
                _reservar_cuota_matriz(elementos_bloque)
                try:
                    datos = _post_json(
                        URL_RUTAS_MATRIZ, payload,
                        {
                            "Content-Type": "application/json",
                            "X-Goog-Api-Key": clave,
                            "X-Goog-FieldMask":
                                "originIndex,destinationIndex,duration,"
                                "distanceMeters,status,condition",
                        })
                    break
                except ErrorMaps as e:
                    if intento < 2 and _es_error_cuota(e):
                        time.sleep(VENTANA_CUOTA_MATRIZ_SEG + 0.5)
                        continue
                    if _es_error_cuota(e):
                        raise ErrorMaps(
                            "Google Routes API alcanzó su cuota de uso (HTTP 429). "
                            "La matriz de %d puntos requiere %d elementos y "
                            "Google permite hasta 3,000 elementos por minuto. "
                            "El programa ya esperó automáticamente; vuelve a "
                            "intentar en unos minutos. Detalle: %s"
                            % (len(origenes), len(origenes) * len(destinos),
                               str(e)[:250]))
                    raise
            if datos is None:
                raise ErrorMaps("Google Routes API no devolvió una matriz.")
            if not isinstance(datos, list):
                detalle = ""
                try:
                    detalle = ((datos or {}).get("error") or {}).get("message") or ""
                except Exception:
                    detalle = str(datos)[:300]
                raise ErrorMaps("Google Routes API no devolvió una matriz. " + detalle)
            for e in datos:
                try:
                    oi = int(e.get("originIndex"))
                    di = int(e.get("destinationIndex"))
                    dur = str(e.get("duration") or "")
                    cond = str(e.get("condition") or "")
                    if dur.endswith("s"):
                        dur = dur[:-1]
                    segundos = int(round(float(dur)))
                    if cond and cond != "ROUTE_EXISTS":
                        continue
                    if segundos < 0:
                        continue
                    matriz[i0 + oi][j0 + di] = {
                        "duration_sec": segundos,
                        "distance_m": int(e.get("distanceMeters") or 0),
                    }
                except Exception:
                    continue
    return matriz


# =========================================================
# API PROPIA EN RENDER — OPENROUTESERVICE + PHOTON
# =========================================================
def _api_mapas_url():
    base = os.environ.get("FLOTA_MAPAS_API_URL", "").strip() or URL_API_MAPAS
    return base.rstrip("/")


def _detalle_error_api_mapas(texto):
    try:
        datos = json.loads(texto or "")
    except Exception:
        return str(texto or "")[:300]
    detalle = datos.get("detail") if isinstance(datos, dict) else datos
    if isinstance(detalle, list):
        return "; ".join(str(x) for x in detalle[:4])[:400]
    return str(detalle or texto or "")[:400]


def _api_mapas_post(ruta, payload, clave=None, timeout=120):
    """Llama al proxy de mapas de Render con el token de servicio."""
    token = str(clave or "").strip() or obtener_clave()[0]
    if not token:
        raise ErrorMaps(
            "No hay token de la API de mapas configurado. Vuelva a guardarlo "
            "en Configuración General → Motor de mapas.")
    url = _api_mapas_url() + ruta
    req = urllib.request.Request(
        url, data=json.dumps(payload, ensure_ascii=False).encode("utf-8"),
        method="POST",
        headers={
            "Content-Type": "application/json",
            "Accept": "application/json",
            "X-Mapas-Token": token,
            "User-Agent": "ControlFlota-Despacho/2.0",
        })
    try:
        with urllib.request.urlopen(req, timeout=timeout) as respuesta:
            cuerpo = respuesta.read().decode("utf-8", "replace")
    except urllib.error.HTTPError as e:
        detalle = ""
        try:
            detalle = e.read().decode("utf-8", "replace")
        except Exception:
            pass
        mensaje = _detalle_error_api_mapas(detalle)
        if e.code == 401:
            raise ErrorMaps(
                "La API de mapas rechazó el token. Vuelva a guardarlo en "
                "Configuración General → Motor de mapas.")
        if e.code in (429, 503):
            raise ErrorMaps(
                "El servicio de mapas no tiene cuota disponible ahora. "
                "Puede esperar unos minutos o usar la estimación local. " +
                mensaje)
        raise ErrorMaps(
            "La API de mapas respondió HTTP %s: %s"
            % (e.code, mensaje or "sin detalle"))
    except Exception as e:
        raise ErrorMaps(
            "No se pudo conectar con la API de mapas (%s): %s"
            % (_api_mapas_url(), e))
    try:
        datos = json.loads(cuerpo)
    except Exception:
        raise ErrorMaps("La API de mapas devolvió una respuesta no válida.")
    if not isinstance(datos, dict) or not datos.get("ok"):
        raise ErrorMaps("La API de mapas no confirmó la operación.")
    return datos


def _zona_lima_callao_valida(componentes):
    """Evita aceptar calles de una provincia homónima fuera de Lima/Callao."""
    comp = componentes if isinstance(componentes, dict) else {}

    def _valor(tipo):
        valor = comp.get(tipo) or []
        if isinstance(valor, str):
            valor = [valor]
        return normalizar_texto(" ".join(str(x or "") for x in valor))

    pais = _valor("country")
    region = _valor("administrative_area_level_1")
    provincia = _valor("administrative_area_level_2")
    if "peru" not in pais:
        return False
    if region != "callao" and "lima" not in region:
        return False
    if provincia and "lima" not in provincia and "callao" not in provincia:
        return False
    return True


def _partes_direccion_numero(direccion):
    """Devuelve (calle, sufijo con número y todo lo que sigue)."""
    texto = str(direccion or "").strip()
    if not texto:
        return "", ""
    base = _MARCAS_FIN_DIRECCION.split(texto, maxsplit=1)[0]
    unidad = _MARCAS_UNIDAD.search(base)
    if unidad and re.search(r"\d", base[:unidad.start()]):
        base = base[:unidad.start()]
    base = base.strip(" ,.;-/")
    coincide = re.search(
        r"(\d+[A-Za-z]?(?:-[A-Za-z0-9]+)?)\s*$", base)
    if not coincide:
        return "", ""
    calle = base[:coincide.start()].strip(" ,.;-/")
    sufijo = texto[coincide.start():].strip(" ,.;-/")
    return calle, sufijo


def _sufijo_con_numero(direccion):
    """Devuelve el número y todo lo que sigue (dpto., interior, etc.)."""
    return _partes_direccion_numero(direccion)[1]


def _calle_sin_numero(direccion):
    """Devuelve el nombre de la vía antes del número de puerta."""
    return _partes_direccion_numero(direccion)[0]


def _componer_direccion_completada(direccion, candidato):
    """Calle oficial del geocodificador + número/dpto. de la dirección original."""
    calle = str((candidato or {}).get("calle") or "").strip(" ,.;-/")
    sufijo = _sufijo_con_numero(direccion)
    if not calle or not sufijo:
        return ""
    return re.sub(r"\s+", " ", "%s %s" % (calle, sufijo)).strip(" ,.;-/")


def _es_direccion_complementada(direccion, completada):
    return bool(
        completada
        and normalizar_texto(completada) != normalizar_texto(direccion))


def _aplicar_direccion_completada(direccion, resultado):
    """Recalcula la dirección completada usando el texto original completo."""
    elegido = (resultado or {}).get("elegido") or None
    completada = (
        _componer_direccion_completada(direccion, elegido)
        if elegido else "")
    if elegido is not None:
        elegido["direccion_completada"] = completada
        elegido["complementada"] = _es_direccion_complementada(
            direccion, completada)
    resultado["direccion_completada"] = completada
    resultado["complementada"] = bool(
        elegido and elegido.get("complementada"))
    return resultado


def _evaluar_resultados_geocodificacion(direccion, distrito, resultados,
                                         proveedor="photon",
                                         permitir_aproximada=True):
    """Evalúa candidatos de Photon o LocationIQ con las mismas reglas."""
    direccion = str(direccion or "").strip()
    distrito = str(distrito or "").strip()
    candidatos = []
    for r in (resultados or [])[:5]:
        try:
            lat = float(r.get("lat"))
            lng = float(r.get("lng"))
        except Exception:
            continue
        formateada = str(r.get("direccion_normalizada") or "").strip()
        distrito_det = str(r.get("distrito_detectado") or "").strip()
        coincide = _distrito_coincide_estricto(
            distrito, distrito_det, formateada)
        tokens_in = _tokens_calle(direccion)
        tokens_out = _tokens_calle(" ".join(
            [formateada, str(r.get("calle") or ""),
             str(r.get("nombre") or "")]))
        calle_ok = (not tokens_in) or bool(tokens_in & tokens_out)
        nums_in = _numeros_calle(direccion)
        nums_out = _numeros_calle(" ".join(
            [str(r.get("numero") or ""), formateada]))
        numero_ok = (not nums_in) or bool(nums_in & nums_out)
        confiable = bool(coincide and calle_ok and numero_ok)
        aceptada_por_numero_original = bool(
            permitir_aproximada
            and proveedor == "locationiq"
            and coincide and calle_ok
            and bool(nums_in)
            and not str(r.get("numero") or "").strip()
            and _zona_lima_callao_valida(r.get("componentes") or {}))
        if aceptada_por_numero_original and not confiable:
            confiable = True
        # Con la regla del usuario, si coincide calle y distrito y la
        # dirección original trae número, se acepta como validada aunque
        # LocationIQ no devuelva house_number. Se conserva la marca para
        # no presentarla como número confirmado por el proveedor.
        aproximada = False
        candidato = {
            "lat": lat,
            "lng": lng,
            "place_id": r.get("place_id") or "",
            "direccion_normalizada": formateada,
            "distrito_detectado": distrito_det,
            "numero": str(r.get("numero") or ""),
            "calle": str(r.get("calle") or ""),
            "nombre": str(r.get("nombre") or ""),
            "precision": r.get("precision") or "APPROXIMATE",
            "partial_match": not (calle_ok and numero_ok),
            "distrito_coincide": coincide,
            "confiable": bool(confiable or aproximada),
            "aproximada": aproximada,
            "numero_original_no_confirmado": bool(
                aceptada_por_numero_original and not numero_ok),
            "torre_verificada": False,
            "componentes": r.get("componentes") or {},
            "proveedor": str(r.get("proveedor") or proveedor or "photon"),
        }
        candidatos.append(candidato)
    elegido = next((
        c for c in candidatos
        if c["confiable"] and not c.get("aproximada")
    ), None)
    if elegido is None:
        elegido = next((
            c for c in candidatos if c.get("aproximada")
        ), None)
    if elegido is not None:
        estado = "validada" if not elegido.get("aproximada") else "validada_aproximada"
    else:
        estado = "revisar" if candidatos else "sin_resultado"
    nombre_proveedor = (
        "LocationIQ" if proveedor == "locationiq" else
        ("Photon" if proveedor == "photon" else str(proveedor)))
    if estado == "validada":
        if ((elegido or {}).get("numero_original_no_confirmado")):
            mensaje = (
                "Dirección validada con %s: coinciden calle, distrito y "
                "número de la dirección original; el proveedor no devolvió "
                "el número de puerta." % nombre_proveedor)
        else:
            mensaje = "Dirección validada con %s." % nombre_proveedor
    elif estado == "validada_aproximada":
        mensaje = (
            "Dirección validada de forma aproximada con %s: coinciden "
            "distrito y calle, pero el proveedor no devolvió número de "
            "puerta." % nombre_proveedor)
    elif estado == "revisar":
        mensaje = ("%s devolvió una coincidencia que requiere revisión "
                   "manual." % nombre_proveedor)
    else:
        mensaje = "%s no encontró la dirección." % nombre_proveedor
    resultado = {
        "estado": estado,
        "elegido": elegido,
        "candidatos": candidatos,
        "mensaje": mensaje,
        "proveedor": proveedor,
        "aproximada": estado == "validada_aproximada",
        "numero_original_no_confirmado": bool(
            (elegido or {}).get("numero_original_no_confirmado")),
    }
    return _aplicar_direccion_completada(direccion, resultado)


def _geocodificar_locationiq(direccion, distrito, clave=None,
                              permitir_aproximada=True):
    datos = _api_mapas_post(
        "/despacho/mapas/geocodificar-locationiq",
        {"direccion": direccion, "distrito": distrito, "limite": 5},
        clave=clave, timeout=90)
    resultado = _evaluar_resultados_geocodificacion(
        direccion, distrito, datos.get("resultados") or [], "locationiq",
        permitir_aproximada=permitir_aproximada)
    resultado["consulta"] = str(
        datos.get("consulta") or construir_consulta(direccion, distrito))
    resultado["cache"] = bool(datos.get("cache"))
    return resultado


def _prioridad_geocodificacion(resultado):
    rango = {
        "validada": 3, "validada_aproximada": 2, "revisar": 1,
    }.get(str((resultado or {}).get("estado") or ""), 0)
    return (rango, len((resultado or {}).get("candidatos") or []))


def _geocodificar_locationiq_flexible(direccion, distrito, clave=None,
                                      permitir_aproximada=True):
    """Prueba LocationIQ con la dirección original y luego simplificada."""
    original = _geocodificar_locationiq(
        direccion, distrito, clave=clave,
        permitir_aproximada=permitir_aproximada)
    if original.get("estado") == "validada":
        return original
    limpia = direccion_para_reintento(direccion)
    if (not limpia
            or normalizar_texto(limpia) == normalizar_texto(direccion)):
        return original
    try:
        reintento = _geocodificar_locationiq(
            limpia, distrito, clave=clave,
            permitir_aproximada=permitir_aproximada)
    except ErrorMaps:
        return original
    if _prioridad_geocodificacion(reintento) > _prioridad_geocodificacion(original):
        reintento = _aplicar_direccion_completada(direccion, reintento)
        reintento["consulta_principal"] = original.get("consulta") or ""
        reintento["direccion_reintento"] = limpia
        reintento["estado_con_direccion_original"] = original.get("estado") or ""
        return reintento
    return original


def _geocodificar_heigit(direccion, distrito, clave=None,
                         permitir_aproximada=True):
    direccion = str(direccion or "").strip()
    distrito = str(distrito or "").strip()
    if not direccion:
        raise ErrorMaps("La dirección está vacía.")
    if not distrito:
        raise ErrorMaps("El distrito está vacío.")
    consulta = construir_consulta(direccion, distrito)
    try:
        datos = _api_mapas_post(
            "/despacho/mapas/geocodificar",
            {"direccion": direccion, "distrito": distrito, "limite": 5},
            clave=clave, timeout=45)
    except ErrorMaps as error_photon:
        # Si la API no puede consultar Photon, se intenta LocationIQ como
        # geocodificador alternativo. Si tampoco está disponible, se conserva
        # el error original de Photon.
        try:
            alternativo = _geocodificar_locationiq_flexible(
                direccion, distrito, clave=clave,
                permitir_aproximada=permitir_aproximada)
        except ErrorMaps:
            raise error_photon
        alternativo["consulta_principal"] = consulta
        alternativo["proveedor_principal"] = "photon"
        alternativo["error_photon"] = str(error_photon)[:300]
        return alternativo

    resultado = _evaluar_resultados_geocodificacion(
        direccion, distrito, datos.get("resultados") or [], "photon")
    resultado["consulta"] = consulta
    resultado["cache"] = bool(datos.get("cache"))
    if resultado["estado"] != "validada" and datos.get("locationiq_configurada"):
        try:
            alternativo = _geocodificar_locationiq_flexible(
                direccion, distrito, clave=clave,
                permitir_aproximada=permitir_aproximada)
        except ErrorMaps as error_alt:
            resultado["locationiq_consultado"] = True
            resultado["locationiq_error"] = str(error_alt)[:300]
            return resultado
        alternativo["consulta_principal"] = consulta
        alternativo["proveedor_principal"] = "photon"
        alternativo["estado_principal"] = resultado["estado"]
        if alternativo["estado"] in ("validada", "validada_aproximada"):
            return alternativo
        # Si Photon no aportó candidatos, se muestran los de LocationIQ aunque
        # estén pendientes de revisión.
        if (alternativo["estado"] == "revisar"
                and resultado["estado"] != "revisar"):
            return alternativo
        resultado["locationiq_consultado"] = True
        resultado["locationiq_estado"] = alternativo["estado"]
    return resultado


def _punto_lista(punto):
    if not punto or len(punto) != 2:
        raise ErrorMaps("Coordenada inválida para el cálculo de matriz.")
    try:
        lat, lng = float(punto[0]), float(punto[1])
    except Exception:
        raise ErrorMaps("Coordenada no numérica para el cálculo de matriz.")
    if not (math.isfinite(lat) and math.isfinite(lng)):
        raise ErrorMaps("Coordenada no finita para el cálculo de matriz.")
    if not (-90 <= lat <= 90 and -180 <= lng <= 180):
        raise ErrorMaps("Coordenada fuera de rango para el cálculo de matriz.")
    return [round(lat, 6), round(lng, 6)]


def _matriz_rutas_heigit(origenes, destinos, clave=None):
    """Matriz por OpenRouteService mediante la API de Render.

    ORS calcula tiempos sin tráfico en vivo. La API divide automáticamente
    los cálculos en bloques de hasta 3,500 pares.
    """
    if not origenes or not destinos:
        return []
    orig = [_punto_lista(p) for p in origenes]
    dest = [_punto_lista(p) for p in destinos]
    datos = _api_mapas_post(
        "/despacho/mapas/matriz",
        {"origenes": orig, "destinos": dest},
        clave=clave, timeout=600)
    matriz = datos.get("matriz")
    if not isinstance(matriz, list) or len(matriz) != len(origenes):
        raise ErrorMaps("La API de mapas devolvió una matriz incompleta.")
    for fila in matriz:
        if not isinstance(fila, list) or len(fila) != len(destinos):
            raise ErrorMaps("La API de mapas devolvió una fila incompleta.")
    return matriz
