# -*- coding: utf-8 -*-
"""Asignación automática de despacho.

Reglas confirmadas:
- AM = pedidos con hora de referencia antes de 12:00; PM = desde 12:00.
  El corte es una clasificación: no es un plazo rígido de entrega.
- Se reasigna todo lo pendiente de la fecha entre las unidades habilitadas.
- Se agrupa por distrito. Para respetar la hora, el siguiente viaje se elige
  por la hora más temprana (desempate por cercanía a la central); dentro de
  cada viaje la primera parada es la más cercana a la central.
- Los pedidos con la misma dirección y distrito son un grupo indivisible y
  salen juntos. Si el grupo tiene horas distintas, todos usan como hora
  efectiva la hora más tardía de sus pedidos.
- Cada viaje sale y vuelve a la tienda. El tiempo con carga (salida hasta
  terminar la última entrega) apunta a 120 minutos y nunca supera 150.
- Una unidad puede hacer varios viajes: al regresar queda libre otra vez.
- Las salidas se agrupan en tandas cada 30 minutos: en cada tanda pueden
  salir a la vez todas las unidades disponibles y la que regresa puede
  salir en otra tanda.
- Cada pedido se intenta servir entre 30 minutos antes de su hora
  comprometida y esa hora exacta. Si no se puede asignar a todos con esa
  ventana, se hace un segundo intento que permite llegar más tarde (nunca
  antes de los 30 minutos) para asignarlos y se avisa que la hora no se
  pudo respetar.

El módulo no guarda por sí mismo: devuelve la propuesta. El escritorio la
muestra y solo la guarda si el usuario la acepta.
"""
from __future__ import annotations

import re
import unicodedata
from datetime import datetime, date as _date

import despacho_rutas as rutas


MAX_OPTIMO_MIN = 120
MAX_PERMITIDO_MIN = 150
SEPARACION_SALIDAS_MIN = 30
TOLERANCIA_ANTES_ESTRICTA_MIN = 30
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


def _normalizar_texto(valor):
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    texto = re.sub(r"[^0-9a-z]+", " ", texto.casefold())
    return " ".join(texto.split())


def _clave_direccion(pedido):
    """Clave para agrupar una misma dirección dentro de su distrito."""
    direccion = _normalizar_texto(pedido.get("direccion"))
    distrito = _normalizar_texto(pedido.get("distrito"))
    if not direccion:
        return ("sin_direccion", distrito, str(pedido.get("id")))
    return (distrito, direccion)


def _submatriz(matriz, indices):
    nodos = [0] + [j + 1 for j in indices]
    return [[matriz[a][b] for b in nodos] for a in nodos]



def _minutos_fuera_de_ventana(resultado, tolerancia_antes_min):
    """Devuelve los pedidos cuya entrega quedó fuera de [hora-30, hora]."""
    salida = []
    tolerancia = max(0, int(tolerancia_antes_min)) * 60
    for ruta in resultado.get("rutas") or []:
        for parada in ruta.get("paradas") or []:
            try:
                cita = rutas._segundos_hora(parada.get("hora_cita"))
                inicio = rutas._segundos_hora(parada.get("inicio_entrega"))
            except Exception:
                continue
            diferencia = inicio - cita
            if diferencia > 0:
                salida.append({
                    "numero_pedido": parada.get("numero_pedido"),
                    "tipo": "tarde",
                    "minutos": int(round(diferencia / 60.0)),
                })
            elif diferencia < -tolerancia:
                salida.append({
                    "numero_pedido": parada.get("numero_pedido"),
                    "tipo": "temprano",
                    "minutos": int(round((-diferencia) / 60.0)),
                })
    return salida


def planificar_autoasignacion(inicio, pedidos, unidades, *, fecha=None,
                              ahora=None, clave=None, departure_time=None,
                              servicio_min=5, max_optimo_min=MAX_OPTIMO_MIN,
                              max_permitido_min=MAX_PERMITIDO_MIN,
                              separacion_salidas_min=SEPARACION_SALIDAS_MIN,
                              tolerancia_antes_min=TOLERANCIA_ANTES_ESTRICTA_MIN):
    """Respeta las horas y, si no alcanza, vuelve al plan flexible.

    Primer intento: cada pedido se sirve entre ``hora_comprometida`` menos
    30 minutos y su hora exacta, conservando todas las reglas de viaje.
    Si queda alguno sin ruta, se hace un segundo intento que permite llegar
    después de la hora (nunca antes de los 30 minutos); el resultado indica
    que la hora no se pudo respetar.
    """
    kwargs = dict(fecha=fecha, ahora=ahora, clave=clave,
                  departure_time=departure_time, servicio_min=servicio_min,
                  max_optimo_min=max_optimo_min,
                  max_permitido_min=max_permitido_min,
                  separacion_salidas_min=separacion_salidas_min,
                  tolerancia_antes_min=tolerancia_antes_min)
    estricto = _planificar_autoasignacion_intento(
        inicio, pedidos, unidades, ventana_dia=None, **kwargs)
    estricto["modo_asignacion"] = "horario_estricto"
    estricto["ventana_respetada"] = (
        not estricto.get("sin_asignar")
        and not _minutos_fuera_de_ventana(estricto, tolerancia_antes_min))
    estricto["tolerancia_antes_min"] = int(tolerancia_antes_min)
    estricto["fuera_de_hora"] = _minutos_fuera_de_ventana(
        estricto, tolerancia_antes_min)
    if estricto["ventana_respetada"]:
        return estricto

    faltaron = [p.get("numero_pedido") for p in estricto.get("sin_asignar") or []]
    flexible = _planificar_autoasignacion_intento(
        inicio, pedidos, unidades, ventana_dia=None,
        tarde_hasta_seg=JORNADA_FIN, **kwargs)
    flexible["modo_asignacion"] = "tardio_por_hora"
    flexible["ventana_respetada"] = (
        not flexible.get("sin_asignar")
        and not _minutos_fuera_de_ventana(flexible, tolerancia_antes_min))
    flexible["tolerancia_antes_min"] = int(tolerancia_antes_min)
    flexible["faltaron_en_estricto"] = faltaron
    flexible["fuera_de_hora"] = _minutos_fuera_de_ventana(
        flexible, tolerancia_antes_min)
    return flexible


def _planificar_autoasignacion_intento(
        inicio, pedidos, unidades, *, fecha=None,
        ahora=None, clave=None, departure_time=None,
        servicio_min=5, max_optimo_min=MAX_OPTIMO_MIN,
        max_permitido_min=MAX_PERMITIDO_MIN,
        separacion_salidas_min=SEPARACION_SALIDAS_MIN,
        ventana_dia=None,
        tolerancia_antes_min=TOLERANCIA_ANTES_ESTRICTA_MIN,
        tarde_hasta_seg=None):
    """Devuelve una propuesta de rutas para todos los pedidos de una fecha.

    Los pedidos con la misma dirección y distrito forman un grupo indivisible.
    Si el grupo tiene horas distintas, todos usan la hora más tardía como hora
    efectiva. Cada viaje comienza por su parada más cercana a la central
    (menor tiempo de viaje) y el resto de paradas se optimiza por duración.
    """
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

    # En el intento estricto, cada pedido debe servirse entre 30 minutos
    # antes y la hora comprometida. El respaldo conserva ese mínimo y solo
    # amplía la hora máxima permitida.
    ventana = ventana_dia
    paradas_norm = rutas._paradas_base(
        pedidos, tolerancia_antes_min, servicio_min,
        ventana_dia=ventana, tarde_hasta_seg=tarde_hasta_seg)
    matriz = rutas._matriz_de_tiempo(
        inicio, paradas_norm, clave=clave, departure_time=departure_time)
    if not matriz or len(matriz) < len(pedidos) + 1:
        raise ErrorAuto("El motor de mapas no devolvió la matriz de tiempos.")
    viaje = [[None if x is None else int(x["duration_sec"]) for x in fila]
             for fila in matriz]
    distancias = [[0 if x is None else int(x.get("distance_m") or 0)
                   for x in fila] for fila in matriz]

    max_optimo_seg = int(max_optimo_min) * 60
    max_permitido_seg = int(max_permitido_min) * 60
    inicio_seg = _inicio_jornada(fecha_real, ahora=ahora)
    separacion_seg = max(0, int(separacion_salidas_min) * 60)
    plantillas_unidades = []
    for i, u in enumerate(unidades):
        uid = u.get("id")
        if uid is None:
            continue
        plantillas_unidades.append({
            "id": int(uid), "placa": str(u.get("placa") or ""),
            "disponible": inicio_seg, "viajes": 0, "indice": i,
            "max_pedidos": int(u.get("max_pedidos_viaje") or 0),
        })
    if not plantillas_unidades:
        raise ErrorAuto("Las unidades no tienen identificador válido.")

    # Grupos indivisibles: misma dirección normalizada dentro del distrito.
    grupos = []
    clave_grupo = {}
    for j, p in enumerate(pedidos):
        clave_dir = _clave_direccion(p)
        if clave_dir not in clave_grupo:
            clave_grupo[clave_dir] = len(grupos)
            grupos.append([])
        grupos[clave_grupo[clave_dir]].append(j)
    distrito_g = []
    for g, indices in enumerate(grupos):
        distrito = _normalizar_texto(pedidos[indices[0]].get("distrito"))
        distrito_g.append(distrito or "__sin_distrito_%d__" % g)
    # Para un grupo con horas distintas se usa la hora más tardía como hora
    # efectiva de todos sus pedidos.
    hora_g = [
        max(_hora_pedido(pedidos[j]) for j in indices)
        for indices in grupos
    ]
    bloques_g = [
        {"AM" if hora_g[g] < CORTE_AM else "PM"}
        for g in range(len(grupos))
    ]
    mixtos = []
    pedidos_plan = [dict(p) for p in pedidos]
    for g, indices in enumerate(grupos):
        hora_txt = rutas._hhmm(hora_g[g])
        for j in indices:
            pedidos_plan[j]["hora_comprometida"] = hora_txt

    def _prioridad_central(indice):
        tiempo = viaje[0][indice + 1]
        distancia = distancias[0][indice + 1]
        if tiempo is None:
            return (1, 0, 0)
        return (0, int(tiempo), int(distancia or 0))

    proximidad_g = [
        min(_prioridad_central(j) for j in indices)
        for indices in grupos
    ]
    def plan_sub(indices, salida):
        inds = list(indices)
        # El optimizador recibe la primera parada fijada: la más cercana a
        # la central por tiempo de viaje. Las demás se optimizan por tiempo.
        pos_primera = min(
            range(len(inds)),
            key=lambda k: (_prioridad_central(inds[k]), inds[k]))
        return rutas._planificar_con_matriz(
            _submatriz(matriz, inds),
            [pedidos_plan[j] for j in inds], inicio,
            tolerancia_antes_min=tolerancia_antes_min,
            servicio_min=servicio_min, salida_forzada=int(salida),
            ventana_dia=ventana, primera_parada=pos_primera,
            tarde_hasta_seg=tarde_hasta_seg)

    def armar_viaje(restantes, salida, max_pedidos=0,
                    zona_obligatoria=None):
        if not restantes or salida >= JORNADA_FIN:
            return None
        candidatos = list(restantes)
        if zona_obligatoria is not None:
            propios = [g for g in restantes
                       if distrito_g[g] == zona_obligatoria]
            if propios:
                candidatos = propios
        if ventana is None:
            # En horario estricto, atender primero la hora más temprana.
            candidatos.sort(key=lambda g: (hora_g[g], proximidad_g[g], g))
        else:
            # En la jornada flexible se conserva el criterio por cercanía.
            candidatos.sort(key=lambda g: (proximidad_g[g], g))

        # Semilla: el primer grupo que quepa según el orden vigente. En
        # horario estricto primero manda la hora más temprana.
        semilla = None
        for g in candidatos:
            miembros = grupos[g]
            if max_pedidos and len(miembros) > max_pedidos:
                continue
            try:
                r = plan_sub(miembros, salida)
            except rutas.ErrorRuta:
                continue
            if (r.get("carga_seg") or 0) <= max_permitido_seg:
                semilla = g
                actual = list(miembros)
                plan = r
                grupos_actuales = [g]
                zona_actual = distrito_g[g]
                break
        if semilla is None:
            return None
        if max_pedidos and len(actual) >= max_pedidos:
            return grupos_actuales, plan, zona_actual
        if (plan.get("carga_seg") or 0) > max_optimo_seg:
            return grupos_actuales, plan, zona_actual

        while True:
            if max_pedidos and len(actual) >= max_pedidos:
                break
            restantes_sin = [g for g in restantes
                             if g not in grupos_actuales]
            if not restantes_sin:
                break
            mismas = [g for g in restantes_sin
                      if distrito_g[g] == zona_actual]
            # Mientras haya pedidos del distrito activo, no se mezcla otro
            # distrito. Solo cuando ya no queda ninguno se completa el viaje.
            pool = mismas if mismas else restantes_sin
            mejor = None
            for g in pool:
                miembros = grupos[g]
                if (max_pedidos
                        and len(actual) + len(miembros) > max_pedidos):
                    continue
                try:
                    r = plan_sub(actual + miembros, salida)
                except rutas.ErrorRuta:
                    continue
                if (r.get("carga_seg") or 0) > max_optimo_seg:
                    continue
                clave_r = (float(r.get("duracion_min") or 0),
                           float(r.get("distancia_km") or 0), g)
                if mejor is None or clave_r < mejor[0]:
                    mejor = (clave_r, g, r, miembros)
            if mejor is None:
                break
            _clave, g, plan, miembros = mejor
            actual.extend(miembros)
            grupos_actuales.append(g)
            if not mismas:
                # Al agotar el distrito anterior, el nuevo distrito pasa a
                # ser el activo para seguir agrupándolo.
                zona_actual = distrito_g[g]
        return grupos_actuales, plan, zona_actual

    def ejecutar_plan(grupos_por_bloque):
        estados = [dict(e) for e in plantillas_unidades]
        rutas_res = []
        sin_asignar = []
        # Tandas de salida: cada 30 minutos pueden salir a la vez todas las
        # unidades disponibles. La que ya regresó puede salir en otra tanda.
        hora_tanda = inicio_seg
        paso_tanda = separacion_seg if separacion_seg > 0 else 60
        for bloque in ("AM", "PM"):
            restantes = list(grupos_por_bloque[bloque])
            if bloque == "PM":
                for e in estados:
                    e["disponible"] = max(e["disponible"], CORTE_AM)
                hora_tanda = max(hora_tanda, CORTE_AM)
            zona_activa = None
            while restantes and hora_tanda < JORNADA_FIN:
                # Cada unidad disponible en esta hora puede hacer un viaje
                # en la misma tanda; no se espera a que vuelva la anterior.
                disponibles = sorted(
                    [e for e in estados
                     if e["disponible"] <= hora_tanda],
                    key=lambda e: (e["viajes"], e["id"]))
                if not disponibles:
                    hora_tanda += paso_tanda
                    continue
                for u in disponibles:
                    if not restantes:
                        break
                    armado = armar_viaje(
                        restantes, hora_tanda,
                        u.get("max_pedidos") or 0, zona_activa)
                    if not armado and zona_activa is not None:
                        # Si la zona pendiente no cabe en esta unidad, se
                        # intenta aprovechar la unidad con otros grupos sin
                        # perder la prioridad para los siguientes viajes.
                        armado = armar_viaje(
                            restantes, hora_tanda,
                            u.get("max_pedidos") or 0, None)
                    if not armado:
                        continue
                    grupos_e, r, zona_final = armado
                    u["viajes"] += 1
                    r["id_vehiculo"] = u["id"]
                    r["placa"] = u["placa"]
                    r["bloque"] = bloque
                    r["viaje_num"] = u["viajes"]
                    r["inicio_jornada"] = rutas._hhmm(inicio_seg)
                    r["max_permitido_min"] = int(max_permitido_min)
                    rutas_res.append(r)
                    restantes = [g for g in restantes
                                 if g not in grupos_e]
                    u["disponible"] = int(
                        r.get("regreso_seg") or u["disponible"])
                    if (zona_activa is not None
                            and any(distrito_g[g] == zona_activa
                                    for g in restantes)):
                        pass
                    elif any(distrito_g[g] == zona_final
                             for g in restantes):
                        zona_activa = zona_final
                    else:
                        zona_activa = None
                hora_tanda += paso_tanda
            for g in restantes:
                for j in grupos[g]:
                    sin_asignar.append({
                        "id": pedidos[j].get("id"),
                        "numero_pedido": pedidos[j].get("numero_pedido"),
                        "cliente_nombre": pedidos[j].get("cliente_nombre") or "",
                        "distrito": pedidos[j].get("distrito") or "",
                        "motivo": ("No cabe en un viaje de hasta %d min o ya "
                                   "no hay una unidad disponible dentro de la "
                                   "jornada." % int(max_permitido_min)),
                    })
        return {
            "rutas": rutas_res,
            "sin_asignar": sin_asignar,
            "estados": estados,
        }

    def _bloques_para(asignacion_mixta):
        bloques = {"AM": [], "PM": []}
        for g in range(len(grupos)):
            if g in asignacion_mixta:
                bloque = asignacion_mixta[g]
            else:
                bloque = next(iter(bloques_g[g]))
            bloques[bloque].append(g)
        return bloques

    def _puntaje(asignacion, resultado):
        return (
            len(resultado["sin_asignar"]),
            round(sum(float(r.get("duracion_min") or 0)
                      for r in resultado["rutas"]), 6),
            round(sum(float(r.get("distancia_km") or 0)
                      for r in resultado["rutas"]), 6),
            len(resultado["rutas"]),
            sum(1 for bloque in asignacion.values() if bloque == "PM"),
        )

    # La hora forma parte de la clave de dirección, así que normalmente no
    # hay grupos mixtos. Se conserva la rama para compatibilidad.
    if not mixtos:
        asignacion_mixta = {}
        grupos_por_bloque = _bloques_para(asignacion_mixta)
        resultado = ejecutar_plan(grupos_por_bloque)
    elif len(mixtos) <= 4:
        from itertools import product
        mejor = None
        for combo in product(("AM", "PM"), repeat=len(mixtos)):
            asignacion = {g: b for g, b in zip(mixtos, combo)}
            grupos_prueba = _bloques_para(asignacion)
            res_prueba = ejecutar_plan(grupos_prueba)
            puntaje = _puntaje(asignacion, res_prueba)
            if mejor is None or puntaje < mejor[0]:
                mejor = (puntaje, asignacion, grupos_prueba, res_prueba)
        _puntaje_mejor, asignacion_mixta, grupos_por_bloque, resultado = mejor
    else:
        asignacion_mixta = {g: "AM" for g in mixtos}
        grupos_por_bloque = _bloques_para(asignacion_mixta)
        resultado = ejecutar_plan(grupos_por_bloque)
        puntaje_actual = _puntaje(asignacion_mixta, resultado)
        for _pasada in range(2):
            cambiado = False
            for g in mixtos:
                alterna = dict(asignacion_mixta)
                alterna[g] = "PM" if alterna[g] == "AM" else "AM"
                grupos_prueba = _bloques_para(alterna)
                res_prueba = ejecutar_plan(grupos_prueba)
                puntaje = _puntaje(alterna, res_prueba)
                if puntaje < puntaje_actual:
                    asignacion_mixta = alterna
                    grupos_por_bloque = grupos_prueba
                    resultado = res_prueba
                    puntaje_actual = puntaje
                    cambiado = True
            if not cambiado:
                break

    sin_asignar = resultado["sin_asignar"]
    matriz_estimada = any(
        bool(r.get("matriz_estimada")) for r in resultado["rutas"])
    motivo_estimacion = next((
        str(r.get("motivo_estimacion") or "")
        for r in resultado["rutas"] if r.get("matriz_estimada")
    ), "")
    return {
        "ok": True,
        "fecha": fecha if fecha is not None else fecha_real,
        "bloques": {
            "AM": sum(len(grupos[g]) for g in grupos_por_bloque["AM"]),
            "PM": sum(len(grupos[g]) for g in grupos_por_bloque["PM"]),
        },
        "rutas": resultado["rutas"],
        "sin_asignar": sin_asignar,
        "total_pedidos": len(pedidos),
        "asignados": len(pedidos) - len(sin_asignar),
        "max_optimo_min": int(max_optimo_min),
        "max_permitido_min": int(max_permitido_min),
        "separacion_salidas_min": int(separacion_salidas_min),
        "matriz_estimada": matriz_estimada,
        "motivo_estimacion": motivo_estimacion,
        "inicio": rutas._hhmm(inicio_seg),
        "unidades": [
            {"id": e["id"], "placa": e["placa"], "viajes": e["viajes"]}
            for e in resultado["estados"]
        ],
        "grupos_direccion": len(grupos),
        "grupos_mixtos": [
            {
                "pedidos": [str(pedidos[j].get("numero_pedido") or "")
                            for j in grupos[g]],
                "bloque": asignacion_mixta.get(g, ""),
            }
            for g in mixtos
        ],
    }
