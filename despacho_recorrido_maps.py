# -*- coding: utf-8 -*-
"""Enlaces de rutas de despacho para abrir el recorrido planificado en Google Maps.

Google Maps acepta como máximo 9 puntos intermedios en un enlace de
direcciones. Si el viaje tiene más paradas, se divide en tramos consecutivos
que respetan el orden real de salida, paradas y regreso a la tienda.
"""
from __future__ import annotations

from urllib.parse import quote, urlencode


MAX_PUNTOS_INTERMEDIOS = 9


def _numero(valor):
    if valor is None:
        return None
    try:
        return float(str(valor).strip().replace(",", "."))
    except Exception:
        return None


def _coordenada(punto):
    """Valida y devuelve solo lat/lng; admite lat/latitud y lng/longitud."""
    lat = _numero(punto.get("latitud", punto.get("lat")))
    lng = _numero(punto.get("longitud", punto.get("lng")))
    if lat is None or lng is None or not (-90 <= lat <= 90) or not (-180 <= lng <= 180):
        numero = punto.get("numero_pedido") or punto.get("nombre") or "un punto"
        raise ValueError("Coordenada inválida para %s." % numero)
    return {"lat": lat, "lng": lng}


def _texto_coordenada(punto):
    return "%.6f,%.6f" % (punto["lat"], punto["lng"])


def dividir_tramos(inicio, paradas, regreso):
    """Divide la secuencia inicio→paradas→regreso en tramos de <=9 intermedios.

    Devuelve diccionarios con origen, destino, waypoints (solo coordenadas),
    número/total de tramo, paradas nuevas que cubre y un resumen para la UI.
    """
    paradas = list(paradas or [])
    if not paradas:
        raise ValueError("El viaje no tiene paradas.")
    secuencia = [inicio] + paradas + [regreso]
    for punto in secuencia:
        _coordenada(punto)
    total_puntos = len(secuencia)
    ultimo = total_puntos - 1
    total_paradas = len(paradas)
    nombre_tienda = str(inicio.get("nombre") or "Tienda")
    tramos = []
    i = 0
    while i < ultimo:
        j = min(i + 1 + MAX_PUNTOS_INTERMEDIOS, ultimo)
        # Paradas de entrega que se visitan al avanzar de i a j, sin contar
        # la tienda (índice 0 y último) y sin volver a contar el origen.
        desde = max(i + 1, 1)
        hasta = min(j, total_paradas)
        nuevas = max(0, hasta - desde + 1)
        if i == 0 and j == ultimo:
            resumen = "%s → %d parada(s) → %s" % (
                nombre_tienda, total_paradas, nombre_tienda)
        elif i == 0:
            resumen = "%s → paradas 1–%d" % (nombre_tienda, j)
        elif j == ultimo:
            resumen = "Parada %d → %s" % (i, nombre_tienda)
        else:
            resumen = "Parada %d → paradas %d–%d" % (i, i + 1, j)
        tramos.append({
            "origen": _coordenada(secuencia[i]),
            "destino": _coordenada(secuencia[j]),
            "waypoints": [_coordenada(secuencia[k])
                          for k in range(i + 1, j)],
            "paradas_nuevas": nuevas,
            "resumen": resumen,
        })
        i = j
    total_tramos = len(tramos)
    for numero, tramo in enumerate(tramos, start=1):
        tramo["numero"] = numero
        tramo["total"] = total_tramos
    return tramos


def url_google_maps(tramo):
    """Devuelve el enlace de indicaciones de Google Maps para un tramo."""
    origen = _coordenada(tramo["origen"])
    destino = _coordenada(tramo["destino"])
    waypoints = [_coordenada(p) for p in (tramo.get("waypoints") or [])]
    if len(waypoints) > MAX_PUNTOS_INTERMEDIOS:
        raise ValueError(
            "Google Maps admite hasta %d puntos intermedios."
            % MAX_PUNTOS_INTERMEDIOS)
    parametros = {
        "api": "1",
        "origin": _texto_coordenada(origen),
        "destination": _texto_coordenada(destino),
        "travelmode": "driving",
    }
    if waypoints:
        parametros["waypoints"] = "|".join(
            _texto_coordenada(p) for p in waypoints)
    return "https://www.google.com/maps/dir/?" + urlencode(
        parametros, quote_via=quote, safe="|,")
