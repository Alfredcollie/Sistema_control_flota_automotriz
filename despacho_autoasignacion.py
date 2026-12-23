# -*- coding: utf-8 -*-
"""Asignación automática de despacho.

Reglas confirmadas:
- AM = pedidos con hora de referencia antes de 12:00; PM = desde 12:00.
  El corte es una clasificación: no es un plazo rígido de entrega.
- Se reasigna todo lo pendiente de la fecha entre las unidades habilitadas.
- Se parte de los pedidos más lejanos y se agrupa por distrito (zona).
- Cada viaje sale y vuelve a la tienda. El tiempo con carga (salida hasta
  terminar la última entrega) apunta a 120 minutos y nunca supera 150.
- Una unidad puede hacer varios viajes: al regresar queda libre otra vez.
- Los días y unidades son flexibles; no se usan horas exactas de cita.

El módulo no guarda por sí mismo: devuelve la propuesta. El escritorio la
muestra y solo la guarda si el usuario la acepta.
"""
from __future__ import annotations

from datetime import datetime, date as _date

import despacho_rutas as rutas


MAX_OPTIMO_MIN = 120
MAX_PERMITIDO_MIN = 150
SEPARACION_SALIDAS_MIN = 30
JORNADA_INICIO = 8 * 3600
JORNADA_FIN = 20 * 3600
CORTE_AM = 12 * 3600


class ErrorAuto(Exception):
    pass


def _fecha_iso(fecha):
    if isinstance(fecha, datetime):
        return fecha.date().isoformat()
    if hasattr(fecha, "isoformat"):
        return fecha.isoformat()[:10]
    return str(fecha or "")[:10]


def _inicio_jornada(fecha, ahora=None):
    """Hoy: ahora redondeado a 5 min; otra fecha: 08:00."""
    if ahora is None:
        ahora = datetime.now()
    if isinstance(fecha, datetime):
        fdia = fecha.date()
    elif isinstance(fecha, _date):
        fdia = fecha
    else:
        try:
            fdia = datetime.strptime(_fecha_iso(fecha), "%Y-%m-%d").date()
        except Exception:
            fdia = None
    if fdia == ahora.date():
        seg = ahora.hour * 3600 + ahora.minute * 60 + ahora.second
        return max(JORNADA_INICIO, ((seg + 299) // 300) * 300)
    return JORNADA_INICIO


def _hora_pedido(p):
    try:
        return rutas._segundos_hora(p.get("hora_comprometida"))
    except Exception:
        return 0


def _submatriz(matriz, indices):
    nodos = [0] + [j + 1 for j in indices]
    return [[matriz[a][b] for b in nodos] for a in nodos]


def planificar_autoasignacion(inicio, pedidos, unidades, *, fecha=None,
                              ahora=None, clave=None, departure_time=None,
                              servicio_min=5, max_optimo_min=MAX_OPTIMO_MIN,
                              max_permitido_min=MAX_PERMITIDO_MIN,
                              separacion_salidas_min=SEPARACION_SALIDAS_MIN):
    """Devuelve una propuesta de rutas para todos los pedidos de una fecha."""
    if not pedidos:
        raise ErrorAuto("No hay pedidos pendientes para asignar.")
    if not unidades:
        raise ErrorAuto("No hay unidades habilitadas para despacho.")
    if not inicio:
        raise ErrorAuto("No hay punto de partida configurado.")
    fecha_real = pedidos[0].get("fecha_entrega")
    if any(_fecha_iso(p.get("fecha_entrega")) != _fecha_iso(fecha_real)
           for p in pedidos):
        raise ErrorAuto("Los pedidos seleccionados no son todos de la misma fecha.")

    # La ventana flexible es de jornada completa: AM/PM solo clasifica.
    ventana = (JORNADA_INICIO, JORNADA_FIN)
    paradas_norm = rutas._paradas_base(
        pedidos, rutas.TOLERANCIA_ANTES_MIN, servicio_min,
        ventana_dia=ventana)
    matriz = rutas._matriz_de_tiempo(
        inicio, paradas_norm, clave=clave, departure_time=departure_time)
    if not matriz or len(matriz) < len(pedidos) + 1:
        raise ErrorAuto("Routes API no devolvió la matriz de tiempos.")
    viaje = [[None if x is None else int(x["duration_sec"]) for x in fila]
             for fila in matriz]

    max_optimo_seg = int(max_optimo_min) * 60
    max_permitido_seg = int(max_permitido_min) * 60
    inicio_seg = _inicio_jornada(fecha_real, ahora=ahora)
    estados = []
    for i, u in enumerate(unidades):
        uid = u.get("id")
        if uid is None:
            continue
        estados.append({
            "id": int(uid), "placa": str(u.get("placa") or ""),
            "disponible": inicio_seg, "viajes": 0, "indice": i,
            "max_pedidos": int(u.get("max_pedidos_viaje") or 0),
        })
    if not estados:
        raise ErrorAuto("Las unidades no tienen identificador válido.")

    bloques = {"AM": [], "PM": []}
    for j, p in enumerate(pedidos):
        bloques["AM" if _hora_pedido(p) < CORTE_AM else "PM"].append(j)

    def plan_sub(indices, salida):
        return rutas._planificar_con_matriz(
            _submatriz(matriz, indices),
            [pedidos[j] for j in indices], inicio,
            tolerancia_antes_min=rutas.TOLERANCIA_ANTES_MIN,
            servicio_min=servicio_min, salida_forzada=int(salida),
            ventana_dia=ventana)

    def armar_viaje(restantes, salida, max_pedidos=0):
        if salida >= JORNADA_FIN:
            return None
        # Semilla: el pedido más lejano que al menos quepa solo en ≤150.
        orden_lejania = sorted(
            restantes,
            key=lambda j: (viaje[0][j + 1] if viaje[0][j + 1] is not None else -1),
            reverse=True)
        semilla = None
        plan = None
        for j in orden_lejania:
            if j not in restantes:
                continue
            try:
                r = plan_sub([j], salida)
            except rutas.ErrorRuta:
                continue
            if (r.get("carga_seg") or 0) <= max_permitido_seg:
                semilla, plan = j, r
                break
        if semilla is None:
            return None
        actual = [semilla]
        zona = str(pedidos[semilla].get("distrito") or "").strip()
        if max_pedidos and len(actual) >= max_pedidos:
            return actual, plan
        # Si la propia semilla ya pasa de 120, no se le agrega más carga.
        if (plan.get("carga_seg") or 0) > max_optimo_seg:
            return actual, plan

        while True:
            if max_pedidos and len(actual) >= max_pedidos:
                break
            restantes_sin = [j for j in restantes if j not in actual]
            if not restantes_sin:
                break
            misma = [j for j in restantes_sin
                     if str(pedidos[j].get("distrito") or "").strip() == zona]
            otras = [j for j in restantes_sin if j not in misma]
            elegido = None
            for pool in (misma, otras):
                mejor = None
                for j in pool:
                    try:
                        r = plan_sub(actual + [j], salida)
                    except rutas.ErrorRuta:
                        continue
                    if (r.get("carga_seg") or 0) > max_optimo_seg:
                        continue
                    # Preferir la menor duración total del viaje (menos tiempo).
                    clave_r = (float(r.get("duracion_min") or 0),
                               float(r.get("distancia_km") or 0))
                    if mejor is None or clave_r < mejor[0]:
                        mejor = (clave_r, j, r)
                if mejor is not None:
                    elegido = mejor
                    break
            if elegido is None:
                break
            _clave, j, plan = elegido
            actual.append(j)
        return actual, plan

    rutas_res = []
    sin_asignar = []
    separacion_seg = max(0, int(separacion_salidas_min) * 60)
    prox_salida = inicio_seg
    for bloque in ("AM", "PM"):
        restantes = list(bloques[bloque])
        if bloque == "PM":
            # PM se despacha después del mediodía, pero sin plazo rígido.
            for e in estados:
                e["disponible"] = max(e["disponible"], CORTE_AM)
        while restantes:
            u = min(estados, key=lambda e: (e["disponible"], e["viajes"], e["id"]))
            if u["disponible"] >= JORNADA_FIN:
                break
            salida_objetivo = max(u["disponible"], prox_salida)
            if salida_objetivo >= JORNADA_FIN:
                break
            armado = armar_viaje(
                restantes, salida_objetivo, u.get("max_pedidos") or 0)
            if not armado:
                break
            indices, r = armado
            u["viajes"] += 1
            r["id_vehiculo"] = u["id"]
            r["placa"] = u["placa"]
            r["bloque"] = bloque
            r["viaje_num"] = u["viajes"]
            r["inicio_jornada"] = rutas._hhmm(inicio_seg)
            r["max_permitido_min"] = int(max_permitido_min)
            rutas_res.append(r)
            restantes = [j for j in restantes if j not in indices]
            u["disponible"] = int(r.get("regreso_seg") or u["disponible"])
            prox_salida = max(
                prox_salida,
                int(r.get("salida_seg") or salida_objetivo) + separacion_seg)
        for j in restantes:
            sin_asignar.append({
                "id": pedidos[j].get("id"),
                "numero_pedido": pedidos[j].get("numero_pedido"),
                "cliente_nombre": pedidos[j].get("cliente_nombre") or "",
                "distrito": pedidos[j].get("distrito") or "",
                "motivo": ("No cabe en un viaje de hasta %d min o ya no hay "
                           "una unidad disponible dentro de la jornada."
                           % int(max_permitido_min)),
            })

    return {
        "ok": True,
        "fecha": fecha if fecha is not None else fecha_real,
        "bloques": {"AM": len(bloques["AM"]), "PM": len(bloques["PM"])},
        "rutas": rutas_res,
        "sin_asignar": sin_asignar,
        "total_pedidos": len(pedidos),
        "asignados": len(pedidos) - len(sin_asignar),
        "max_optimo_min": int(max_optimo_min),
        "max_permitido_min": int(max_permitido_min),
        "separacion_salidas_min": int(separacion_salidas_min),
        "inicio": rutas._hhmm(inicio_seg),
        "unidades": [{"id": e["id"], "placa": e["placa"],
                      "viajes": e["viajes"]} for e in estados],
    }
