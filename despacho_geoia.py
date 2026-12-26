# -*- coding: utf-8 -*-
"""Geocodificación de despacho con corrección automática y aprendizaje.

En el motor actual (Photon a través de la API de Render) se hace una sola
consulta por dirección y lo dudoso queda para revisión manual. La rama
histórica de Google conserva los reintentos de variantes de tipo de vía y las
sugerencias de Gemini, que solo se usan si se activa explícitamente
FLOTA_MAPAS_MOTOR=google.
"""
from __future__ import annotations

import re

import despacho_db as db
import despacho_maps as gm
import ia_gemini


_TIPOS_VIA = ("Jirón", "Avenida", "Calle", "Pasaje", "Alameda")
_TIPO_INICIAL = re.compile(
    r"^(?:jiron|jr|avenida|av|avda|calle|ca|pasaje|pje|alameda|"
    r"prolongacion|via)\b", re.IGNORECASE)
_NO_CALLE = re.compile(
    r"^(?:residencial|edificio|condominio|condiminio|urbanizacion|urb|"
    r"parque|plaza|colegio|hospital|centro comercial|cc)\b", re.IGNORECASE)

# Se incrementa cuando cambia el criterio de corrección; los resultados
# revisados guardados con una versión anterior se vuelven a intentar.
VERSION_CORRECCION = 10


def _variantes_tipo_via(direccion):
    """Prueba agregar un tipo de vía cuando la dirección no lo trae."""
    base = (gm.direccion_para_reintento(direccion) or str(direccion or "")).strip()
    if not base:
        return []
    normal = gm.normalizar_texto(base)
    if _TIPO_INICIAL.search(normal) or _NO_CALLE.search(normal):
        return []
    return ["%s %s" % (tipo, base) for tipo in _TIPOS_VIA]


def _variantes_nombre_edificio(direccion):
    """Cuando «Torre X 2893» es un edificio con nombre y no una calle.

    Quita el número final y prueba «Edificio Torre X». Google validará el
    nombre del edificio y el distrito; el número de puerta no se inventa.
    """
    base = (gm.direccion_para_reintento(direccion) or str(direccion or "")).strip(" ,")
    if not re.match(r"^(?:torre|edificio|edif|condominio|condiminio)\b",
                    gm.normalizar_texto(base)):
        return []
    partes = base.split()
    while partes and re.search(r"\d", partes[-1]):
        partes.pop()
    if len(partes) < 2:
        return []
    nombre = " ".join(partes)
    if not gm.normalizar_texto(nombre).startswith(("edificio", "edif")):
        nombre = "Edificio " + nombre
    return [nombre]


def _limpiar_direccion_google(resultado, nombre_edificio):
    """Corrige algunos resultados de Google que traen una URL interna pegada."""
    elegido = (resultado or {}).get("elegido") or {}
    texto = str(elegido.get("direccion_normalizada") or "")
    if "google.com/local/place/rap/edit" not in texto:
        return
    texto = re.sub(r"https?://[^,]+,\s*", "", texto)
    texto = texto.replace("location?rg=true", "").strip(" ,")
    elegido["direccion_normalizada"] = ("%s, %s" % (nombre_edificio, texto)).strip(" ,")


def _contexto_para_ia(resultado):
    candidato = None
    if resultado.get("candidatos"):
        candidato = resultado["candidatos"][0]
    if not candidato:
        return "sin coordenadas (%s)" % (resultado.get("estado") or "revisar")
    return "%s | precisión=%s | coincidencia parcial=%s" % (
        candidato.get("direccion_normalizada") or "sin dirección formateada",
        candidato.get("precision") or "sin precisión",
        "sí" if candidato.get("partial_match") else "no",
    )


def _marcar_correccion(resultado, direccion_original, corregida, origen,
                       sugerencia=None):
    resultado["correccion_aplicada"] = True
    resultado["origen_correccion"] = origen
    resultado["correccion"] = {
        "original": direccion_original,
        "corregida": corregida,
        "origen": origen,
        "motivo": (sugerencia or {}).get("motivo") or "",
    }
    resultado["correccion_automatica_intentada"] = True
    resultado["version_correccion"] = VERSION_CORRECCION
    return resultado


def _calle_confirmada_por_inversa(resultado, distrito, original, corregida=None):
    """Evita aprender una variante que Google llevó a una calle distinta."""
    elegido = (resultado or {}).get("elegido") or {}
    if not elegido:
        return False
    try:
        v = gm._verificar_direccion_por_reversa(
            distrito, original, elegido.get("lat"), elegido.get("lng"))
    except Exception:
        return False
    # Se valida contra la dirección ORIGINAL: una sugerencia de IA que cambie
    # la calle por otra no puede quedar validada ni aprendida.
    return bool(v.get("distrito") and v.get("calle"))


def _calle_coincide_en_resultado(resultado, direccion_original):
    """Comprueba calle y número en la dirección formateada de Google.

    Algunos números de puerta se interpolan por rango y el inverso devuelve
    un número vecino. Si el resultado directo tiene la misma calle y el mismo
    número, no se pierde una dirección válida como Avenida Paso de los Andes
    1936; una calle distinta (José Santiago Wagner) sigue rechazándose.
    """
    elegido = (resultado or {}).get("elegido") or {}
    comp = elegido.get("componentes") or {}
    if not isinstance(comp, dict):
        return False
    texto = " ".join(
        [elegido.get("direccion_normalizada") or ""] +
        list(comp.get("route") or []))
    tokens_original = gm._tokens_calle(direccion_original)
    numeros_original = gm._numeros_calle(direccion_original)
    if not (tokens_original & gm._tokens_calle(texto)):
        return False
    numeros_resultado = set()
    for n in comp.get("street_number") or []:
        numeros_resultado |= gm._numeros_calle(n)
    return bool(numeros_original & numeros_resultado)


def _resultado_correccion_aprendida(direccion, distrito, aprendida):
    """Convierte una corrección manual ya validada en resultado utilizable."""
    if not isinstance(aprendida, dict):
        return None
    corregida = str(aprendida.get("direccion_corregida") or "").strip()
    lat = aprendida.get("latitud")
    lng = aprendida.get("longitud")
    if not corregida or lat is None or lng is None:
        return None
    try:
        lat = float(lat)
        lng = float(lng)
    except Exception:
        return None
    primera = corregida.split(",", 1)[0].strip()
    calle = gm._calle_sin_numero(primera)
    completada = ""
    if calle:
        completada = gm._componer_direccion_completada(
            direccion, {"calle": calle})
    if not completada:
        completada = corregida
    precision = str(aprendida.get("precision") or "").strip()
    precision_exacta = precision in ("ROOFTOP", "RANGE_INTERPOLATED", "MANUAL")
    aceptada_por_numero_original = bool(
        not precision_exacta and calle and gm._numeros_calle(direccion))
    aproximada = not precision_exacta and not aceptada_por_numero_original
    estado = "validada_aproximada" if aproximada else "validada"
    elegido = {
        "lat": lat, "lng": lng, "place_id": "",
        "direccion_normalizada": (
            str(aprendida.get("direccion_normalizada") or "").strip()
            or corregida),
        "distrito_detectado": distrito,
        "numero": "", "calle": calle, "nombre": "",
        "precision": precision or "APROXIMADA",
        "partial_match": aproximada,
        "numero_original_no_confirmado": aceptada_por_numero_original,
        "distrito_coincide": True,
        "confiable": True, "aproximada": aproximada,
        "torre_verificada": True, "componentes": {},
        "proveedor": "aprendida",
        "direccion_completada": completada,
        "complementada": gm._es_direccion_complementada(
            direccion, completada),
    }
    resultado = {
        "estado": estado, "elegido": elegido, "candidatos": [elegido],
        "mensaje": (
            "Dirección validada mediante una corrección aprendida: "
            "coinciden calle, distrito y número de la dirección original; "
            "el proveedor no confirmó el número de puerta."
            if aceptada_por_numero_original else
            ("Dirección validada mediante una corrección aprendida."
             if estado == "validada" else
            "Dirección validada de forma aproximada mediante una "
            "corrección aprendida.")),
        "proveedor": "aprendida", "aproximada": aproximada,
        "numero_original_no_confirmado": aceptada_por_numero_original,
        "direccion_completada": completada,
        "complementada": elegido["complementada"],
        "consulta": "%s, %s" % (direccion, distrito),
        "correccion_aprendida": aprendida, "cache": False,
    }
    resultado = _marcar_correccion(
        resultado, direccion, corregida, "aprendida")
    resultado["version_correccion"] = VERSION_CORRECCION
    return resultado


def geocodificar_con_correccion(direccion, distrito, clave=None, usar_ia=True,
                                 permitir_aproximada=True):
    """Devuelve el resultado de Google, corrigiendo la dirección si hace falta.

    Orden:
    1. Una corrección aprendida antes (si existe).
    2. La dirección original.
    3. Variantes automáticas de tipo de vía.
    4. Sugerencias de Gemini.
    Las correcciones nuevas se guardan solo si Google da un resultado validado.
    """
    direccion = str(direccion or "").strip()
    distrito = str(distrito or "").strip()
    if getattr(gm, "MOTOR_MAPAS", "google") != "google":
        aprendida = None
        try:
            aprendida = db.obtener_correccion_direccion(direccion, distrito)
        except Exception:
            aprendida = None
        if aprendida:
            resultado_aprendido = _resultado_correccion_aprendida(
                direccion, distrito, aprendida)
            if resultado_aprendido is not None:
                return resultado_aprendido
        # Con OpenRouteService/Photon no se hacen reintentos masivos ni
        # validaciones inversas de Google. LocationIQ puede probar una vez
        # más con la dirección simplificada; si aun así no hay confianza
        # suficiente, el pedido queda para revisión manual.
        resultado = gm.geocodificar(
            direccion, distrito, clave,
            permitir_aproximada=permitir_aproximada)
        resultado["version_correccion"] = VERSION_CORRECCION
        resultado["correccion_automatica_intentada"] = False
        return resultado
    if not direccion or not distrito:
        return gm.geocodificar(direccion, distrito, clave)

    aprendida = None
    try:
        aprendida = db.obtener_correccion_direccion(direccion, distrito)
    except Exception:
        aprendida = None
    if aprendida:
        r = gm.geocodificar(
            aprendida.get("direccion_corregida"), distrito, clave)
        if r.get("estado") == "validada":
            _limpiar_direccion_google(
                r, aprendida.get("direccion_corregida") or "")
            r["correccion_aprendida"] = aprendida
            return _marcar_correccion(
                r, direccion, aprendida.get("direccion_corregida"),
                "aprendida")

    resultado = gm.geocodificar(direccion, distrito, clave)
    resultado["version_correccion"] = VERSION_CORRECCION
    if resultado.get("estado") == "validada":
        if resultado.get("consulta_reintento"):
            corregida = gm.direccion_para_reintento(direccion) or str(
                resultado.get("consulta") or "")
            if corregida:
                try:
                    db.guardar_correccion_direccion(
                        direccion, distrito, corregida, resultado,
                        origen="reintento")
                except Exception:
                    pass
                return _marcar_correccion(
                    resultado, direccion, corregida, "reintento")
        resultado["correccion_automatica_intentada"] = True
        return resultado

    vistas = {gm.normalizar_texto(
        gm.construir_consulta(direccion, distrito))}
    for variante in _variantes_tipo_via(direccion):
        clave_consulta = gm.normalizar_texto(
            gm.construir_consulta(variante, distrito))
        if clave_consulta in vistas:
            continue
        vistas.add(clave_consulta)
        try:
            r = gm.geocodificar(variante, distrito, clave)
        except Exception:
            continue
        if r.get("estado") != "validada":
            continue
        if not (_calle_confirmada_por_inversa(
                    r, distrito, direccion, variante)
                or _calle_coincide_en_resultado(r, direccion)):
            continue
        try:
            db.guardar_correccion_direccion(
                direccion, distrito, variante, r, origen="tipo_via")
        except Exception:
            pass
        return _marcar_correccion(r, direccion, variante, "tipo_via")

    for variante in _variantes_nombre_edificio(direccion):
        clave_consulta = gm.normalizar_texto(
            gm.construir_consulta(variante, distrito))
        if clave_consulta in vistas:
            continue
        vistas.add(clave_consulta)
        try:
            r = gm.geocodificar(variante, distrito, clave)
        except Exception:
            continue
        if r.get("estado") != "validada":
            continue
        _limpiar_direccion_google(r, variante)
        if not gm._lugar_coincide_resultado(r, variante):
            continue
        try:
            db.guardar_correccion_direccion(
                direccion, distrito, variante, r, origen="nombre_edificio")
        except Exception:
            pass
        return _marcar_correccion(
            r, direccion, variante, "nombre_edificio")

    if usar_ia:
        try:
            ia = ia_gemini.corregir_direccion_geocodificacion(
                direccion, distrito, _contexto_para_ia(resultado))
        except Exception as e:
            ia = {"ok": False, "sugerencias": [], "error": str(e)}
        if ia.get("ok"):
            for sugerencia in ia.get("sugerencias") or []:
                variante = str(sugerencia.get("direccion") or "").strip()
                if not variante:
                    continue
                clave_consulta = gm.normalizar_texto(
                    gm.construir_consulta(variante, distrito))
                if clave_consulta in vistas:
                    continue
                vistas.add(clave_consulta)
                try:
                    r = gm.geocodificar(variante, distrito, clave)
                except Exception:
                    continue
                if r.get("estado") != "validada":
                    continue
                if not (_calle_confirmada_por_inversa(
                            r, distrito, direccion, variante)
                        or _calle_coincide_en_resultado(r, direccion)):
                    continue
                try:
                    db.guardar_correccion_direccion(
                        direccion, distrito, variante, r, origen="IA")
                except Exception:
                    pass
                return _marcar_correccion(
                    r, direccion, variante, "IA", sugerencia)
            resultado["correccion_automatica_intentada"] = True
            resultado["ia_modelo"] = ia.get("modelo") or ""
            resultado["ia_sugerencias_probadas"] = len(ia.get("sugerencias") or [])
        else:
            resultado["ia_error"] = str(ia.get("error") or "")[:500]
    return resultado
