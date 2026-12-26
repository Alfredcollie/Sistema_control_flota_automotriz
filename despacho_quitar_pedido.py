# -*- coding: utf-8 -*-
"""Quitar un pedido de una salida activa y recalcular la ruta restante."""
from __future__ import annotations

import despacho_autoasignacion as autoasig
import despacho_db as db
import despacho_rutas as rutas


class ErrorQuitarPedido(Exception):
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


def quitar_pedido_de_ruta(id_pedido, usuario=None):
    """Saca un pedido de su ruta activa, recalcula la ruta y actualiza la APP.

    No cancela el pedido: lo deja sin móvil asignado. Los demás pedidos de la
    ruta conservan su unidad, bloque y número de viaje. La ruta restante se
    optimiza de nuevo con la misma hora de salida y tráfico previsto.
    """
    try:
        id_pedido = int(id_pedido)
    except Exception:
        raise ErrorQuitarPedido("El pedido seleccionado no es válido.")
    rutas_activas = db.listar_rutas_activas_para_recorrido()
    ruta = None
    quitado = None
    for r in rutas_activas:
        for p in r.get("paradas") or []:
            if int(p.get("id_pedido") or 0) == id_pedido:
                ruta, quitado = r, p
                break
        if ruta is not None:
            break
    if ruta is None or quitado is None:
        raise ErrorQuitarPedido(
            "El pedido no está en una ruta activa. Actualiza la tabla e intenta de nuevo.")

    restantes = [
        p for p in (ruta.get("paradas") or [])
        if int(p.get("id_pedido") or 0) != id_pedido
    ]
    ids_restantes = [int(p["id_pedido"]) for p in restantes]
    numero = str(quitado.get("numero_pedido") or id_pedido)
    descripcion_ruta = " · ".join(
        x for x in (
            str(ruta.get("placa") or "").strip(),
            str(ruta.get("bloque") or "").strip(),
            ("V%s" % ruta.get("viaje_num")) if ruta.get("viaje_num") else "",
        ) if x)
    if not restantes:
        db.reemplazar_ruta_por_pedido_quitado(
            id_pedido, [], ruta.get("id_vehiculo"), {}, None, usuario=usuario)
        return {
            "ok": True, "numero_pedido": numero, "ruta": descripcion_ruta,
            "ruta_eliminada": True, "paradas_restantes": 0,
            "placa": ruta.get("placa") or "",
            "matriz_estimada": False, "motivo_estimacion": "",
        }

    datos = db.listar_pedidos_para_ruta(ids_pedido=ids_restantes)
    if len(datos) != len(ids_restantes):
        raise ErrorQuitarPedido(
            "No se pudieron leer todos los pedidos restantes de la ruta.")
    base = _base_principal()
    if base is None:
        raise ErrorQuitarPedido(
            "No hay punto de partida con coordenadas configurado.")
    salida_original = str(ruta.get("salida") or "").strip()
    try:
        salida_seg = rutas._segundos_hora(salida_original)
    except Exception:
        raise ErrorQuitarPedido(
            "La ruta no tiene una hora de salida válida.")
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
        nueva = rutas.planificar_ruta(
            base, datos, fecha=ruta.get("fecha_entrega"),
            tolerancia_antes_min=rutas.TOLERANCIA_ANTES_MIN, servicio_min=5,
            departure_time=rutas.hora_para_trafico(
                ruta.get("fecha_entrega"), datos),
            max_carga_min=autoasig.MAX_PERMITIDO_MIN,
            ventana_dia=ventana, salida_forzada=salida_seg,
        )
    except Exception as e:
        raise ErrorQuitarPedido(
            "No se pudo recalcular la ruta con la misma hora de salida: %s" % e)
    nueva["id_vehiculo"] = ruta.get("id_vehiculo")
    nueva["placa"] = ruta.get("placa") or ""
    nueva["bloque"] = ruta.get("bloque")
    nueva["viaje_num"] = ruta.get("viaje_num")
    bultos = {
        int(p["id"]): int(p.get("bultos") or 0) for p in datos
    }
    db.reemplazar_ruta_por_pedido_quitado(
        id_pedido, ids_restantes, ruta.get("id_vehiculo"), bultos, nueva,
        usuario=usuario)
    return {
        "ok": True, "numero_pedido": numero, "ruta": descripcion_ruta,
        "ruta_eliminada": False, "paradas_restantes": len(ids_restantes),
        "salida": nueva.get("salida") or "",
        "regreso": nueva.get("regreso") or "",
        "carga_min": nueva.get("carga_min") or 0,
        "distancia_km": nueva.get("distancia_km") or 0,
        "id_ruta": nueva.get("id_ruta"),
        "matriz_estimada": bool(nueva.get("matriz_estimada")),
        "motivo_estimacion": str(nueva.get("motivo_estimacion") or ""),
    }
