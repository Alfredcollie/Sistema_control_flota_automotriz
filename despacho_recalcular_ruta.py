# -*- coding: utf-8 -*-
"""Recalcular una ruta activa con el tráfico del momento."""
from __future__ import annotations

import despacho_autoasignacion as autoasig
import despacho_db as db
import despacho_rutas as rutas


class ErrorRecalculoRuta(Exception):
    pass


def _base_principal():
    base = None
    try:
        for punto in db.listar_puntos_partida():
            if punto.get("latitud") is None or punto.get("longitud") is None:
                continue
            if base is None or punto.get("es_principal"):
                base = punto
    except Exception:
        return None
    return base


def _resumen(ruta):
    duracion = int(ruta.get("duracion_min") or 0)
    if duracion <= 0:
        try:
            duracion = int(round(
                (rutas._segundos_hora(ruta.get("regreso")) -
                 rutas._segundos_hora(ruta.get("salida"))) / 60.0))
        except Exception:
            duracion = 0
    return {
        "id": ruta.get("id"),
        "placa": ruta.get("placa") or "",
        "bloque": ruta.get("bloque") or "",
        "viaje_num": ruta.get("viaje_num") or 1,
        "salida": str(ruta.get("salida") or ""),
        "regreso": str(ruta.get("regreso") or ""),
        "duracion_min": max(0, duracion),
        "carga_min": int(ruta.get("carga_min") or 0),
        "distancia_km": float(ruta.get("distancia_km") or 0),
        "orden": [
            str(p.get("numero_pedido") or "")
            for p in (ruta.get("paradas") or [])
        ],
        "paradas": len(ruta.get("paradas") or []),
    }


def recalcular_ruta_por_trafico(id_ruta, usuario=None):
    """Prepara una ruta recalculada con el tráfico actual, sin guardarla.

    Mantiene la unidad, la fecha y la hora de salida programadas. Reoptimiza
    el orden de las mismas paradas usando la matriz de Google Routes API con
    el tráfico de este momento (sin departure_time).
    """
    try:
        ruta_id = int(id_ruta)
    except Exception:
        raise ErrorRecalculoRuta("La ruta seleccionada no es válida.")
    try:
        actividades = db.listar_rutas_activas_para_recorrido()
    except Exception as e:
        raise ErrorRecalculoRuta(str(e))
    ruta = next((r for r in actividades if int(r.get("id") or 0) == ruta_id),
                None)
    if ruta is None:
        raise ErrorRecalculoRuta(
            "La ruta ya no está activa. Actualiza la ventana e intenta de nuevo.")
    paradas = ruta.get("paradas") or []
    if not paradas:
        raise ErrorRecalculoRuta("La ruta no tiene paradas.")
    ids = [int(p["id_pedido"]) for p in paradas]
    datos = db.listar_pedidos_para_ruta(ids_pedido=ids)
    if len(datos) != len(ids):
        raise ErrorRecalculoRuta(
            "No se pudieron leer todos los pedidos de la ruta.")
    base = _base_principal()
    if base is None:
        raise ErrorRecalculoRuta(
            "No hay punto de partida con coordenadas configurado.")
    salida = str(ruta.get("salida") or "").strip()
    try:
        salida_seg = rutas._segundos_hora(salida)
    except Exception:
        raise ErrorRecalculoRuta("La ruta no tiene una hora de salida válida.")
    modo = str(ruta.get("modo_horario") or "flexible").strip().lower()
    jornada_inicio = autoasig.JORNADA_INICIO
    jornada_fin = autoasig.JORNADA_FIN
    try:
        if ruta.get("jornada_inicio"):
            jornada_inicio = rutas._segundos_hora(ruta.get("jornada_inicio"))
        if ruta.get("jornada_fin"):
            jornada_fin = rutas._segundos_hora(ruta.get("jornada_fin"))
    except Exception:
        jornada_inicio = autoasig.JORNADA_INICIO
        jornada_fin = autoasig.JORNADA_FIN
    ventana = None if modo == "exacto" else (jornada_inicio, jornada_fin)
    try:
        # departure_time=None: Google Routes usa el tráfico de este momento.
        plan = rutas.planificar_ruta(
            base, datos, fecha=ruta.get("fecha_entrega"),
            tolerancia_antes_min=rutas.TOLERANCIA_ANTES_MIN, servicio_min=5,
            departure_time=None, max_carga_min=None,
            ventana_dia=ventana, salida_forzada=salida_seg,
        )
    except Exception as e:
        raise ErrorRecalculoRuta(
            "No se pudo recalcular la ruta con el tráfico actual: %s" % e)
    plan["id_vehiculo"] = ruta.get("id_vehiculo")
    plan["placa"] = ruta.get("placa") or ""
    plan["bloque"] = ruta.get("bloque")
    plan["viaje_num"] = ruta.get("viaje_num")
    plan["id"] = ruta_id
    despues = _resumen(plan)
    return {
        "id_ruta": ruta_id,
        "antes": _resumen(ruta),
        "despues": despues,
        "plan": plan,
    }


def aplicar_recalculo(id_ruta, plan, usuario=None):
    """Guarda en la base la ruta recalculada para que la APP la reciba."""
    return db.actualizar_ruta_con_plan(id_ruta, plan, usuario=usuario)
