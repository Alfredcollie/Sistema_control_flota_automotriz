# -*- coding: utf-8 -*-
"""Planificador de rutas de despacho con ventanas de tiempo.

Usa la matriz de tiempos con tráfico de Google Routes API y un optimizador
propio (sin OR-Tools). Para cada móvil y fecha:

1. Calcula la matriz base -> paradas -> base.
2. Ordena las paradas respetando las horas pactadas.
3. Calcula la salida desde la tienda para ubicar las entregas en la jornada.

La ventana de rutas usa la jornada flexible (por ejemplo 08:00 a 20:00):
la hora del archivo es solo una referencia, no un plazo estricto. El motor
también admite ventanas exactas si se llama sin ``jornada_inicio``/``jornada_fin``.

La hora pactada es el límite de llegada. Nunca se planifica llegar después.
La tolerancia por defecto es 15 minutos antes y el servicio por parada 5
minutos. Ambos valores se pueden cambiar desde la ventana de rutas.

Regla de cadena de frío: cada viaje puede durar como máximo 120 minutos
desde que sale de la tienda hasta terminar la última entrega (incluye
traslados, esperas y descarga). El regreso posterior a la tienda no cuenta.
Si un móvil tiene más paradas, se divide el trabajo en varios viajes que
salen y regresan a la tienda. La ventana de rutas muestra cada viaje.
"""
from __future__ import annotations

from datetime import date as _date, datetime, time as _time, timedelta

import despacho_maps as google_maps


TOLERANCIA_ANTES_MIN = 15
SERVICIO_MIN = 5
MAX_PARADAS_EXACTO = 12
MAX_CARGA_MIN = 120
MAX_PARADAS_PARTICION = 11


class ErrorRuta(Exception):
    pass


def _segundos_hora(valor):
    """Convierte datetime.time / string HH:MM a segundos desde medianoche."""
    if valor is None:
        raise ErrorRuta("Un pedido no tiene hora comprometida.")
    if isinstance(valor, datetime):
        return valor.hour * 3600 + valor.minute * 60 + valor.second
    if isinstance(valor, _time):
        return valor.hour * 3600 + valor.minute * 60 + valor.second
    texto = str(valor).strip()
    for formato in ("%H:%M:%S", "%H:%M"):
        try:
            h = datetime.strptime(texto[:8] if formato == "%H:%M:%S" else texto[:5],
                                  formato)
            return h.hour * 3600 + h.minute * 60 + h.second
        except Exception:
            continue
    raise ErrorRuta("Hora comprometida no válida: %r" % (valor,))


def _hhmm(segundos):
    segundos = int(round(segundos))
    dias, resto = divmod(segundos, 86400)
    hh, resto = divmod(resto, 3600)
    mm = resto // 60
    texto = "%02d:%02d" % (hh, mm)
    if dias:
        texto += " (+%d día%s)" % (dias, "s" if dias != 1 else "")
    return texto


def _minutos(segundos):
    return int(round((segundos or 0) / 60.0))


def _coordenada(valor):
    if valor is None:
        return None
    try:
        return float(valor)
    except Exception:
        return None


def _paradas_base(paradas, tolerancia_antes_min, servicio_min,
                  ventana_dia=None, tarde_hasta_seg=None):
    """Normaliza las paradas y sus ventanas de tiempo."""
    salida = []
    tolerancia = max(0, int(tolerancia_antes_min)) * 60
    servicio = max(0, int(servicio_min)) * 60
    for i, p in enumerate(paradas):
        lat = _coordenada(p.get("latitud", p.get("lat")))
        lng = _coordenada(p.get("longitud", p.get("lng")))
        if lat is None or lng is None:
            raise ErrorRuta(
                "El pedido %s no tiene coordenadas. Geodifíquelo o corríjalo "
                "antes de planificar." % (p.get("numero_pedido") or i))
        objetivo_original = _segundos_hora(
            p.get("hora_comprometida", p.get("hora_cita")))
        if ventana_dia is not None:
            try:
                temprano = int(ventana_dia[0])
                objetivo = int(ventana_dia[1])
            except Exception:
                raise ErrorRuta("La jornada flexible indicada no es válida.")
            if temprano < 0 or objetivo <= temprano or objetivo > 86400:
                raise ErrorRuta("La jornada flexible debe tener hora de inicio y fin válidas.")
        else:
            objetivo = objetivo_original
            temprano = max(0, objetivo - tolerancia)
        if tarde_hasta_seg is not None:
            # Respaldo de AutoAsignar: conserva la hora mínima de llegada,
            # pero permite entregar más tarde si no alcanzó la hora exacta.
            objetivo = max(objetivo, int(tarde_hasta_seg))
        salida.append({
            "indice": i,
            "lat": lat,
            "lng": lng,
            "objetivo": objetivo,
            "objetivo_original": objetivo_original,
            "temprano": temprano,
            "servicio": servicio,
            "datos": p,
        })
    return salida


def _matriz_de_tiempo(inicio, paradas, clave=None, departure_time=None):
    puntos = [(inicio.get("latitud", inicio.get("lat")),
               inicio.get("longitud", inicio.get("lng")))]
    puntos += [(p["lat"], p["lng"]) for p in paradas]
    if any(_coordenada(a) is None or _coordenada(b) is None for a, b in puntos):
        raise ErrorRuta("Falta la coordenada del punto de partida.")
    return google_maps.matriz_rutas(puntos, puntos, clave=clave,
                                    departure_time=departure_time)


def _agregar_pareto(frente, tiempo, costo, camino):
    """Agrega un estado y elimina los dominados (tiempo y costo mayores)."""
    for t, c, _p in frente:
        if t <= tiempo and c <= costo:
            return
    nuevos = [e for e in frente if not (tiempo <= e[0] and costo <= e[1])]
    nuevos.append((tiempo, costo, camino))
    frente[:] = nuevos


def _resolver_exacto(matriz, paradas, base=0, primera_parada=None):
    """DP de etiquetas para pocas paradas (objetivo: minimizar tiempo de viaje).

    El estado (máscara, última) guarda frentes Pareto (hora tras servir,
    tiempo de viaje acumulado, secuencia). Se permite esperar en una parada
    para no llegar antes del inicio de su ventana.
    """
    n = len(paradas)
    viaje = [[None if x is None else x["duration_sec"] for x in fila]
             for fila in matriz]
    estados = {}
    for j, p in enumerate(paradas):
        if primera_parada is not None and j != primera_parada:
            continue
        viaje_b = viaje[base][j + 1]
        if viaje_b is None:
            continue
        inicio_servicio = max(viaje_b, p["temprano"])
        if inicio_servicio > p["objetivo"]:
            continue
        estados[(1 << j, j)] = [
            (inicio_servicio + p["servicio"], viaje_b, (j,))
        ]

    for mascara in range(1, 1 << n):
        for ultima in range(n):
            if not (mascara >> ultima) & 1:
                continue
            frente = estados.get((mascara, ultima))
            if not frente:
                continue
            for j in range(n):
                if (mascara >> j) & 1:
                    continue
                tramo = viaje[ultima + 1][j + 1]
                if tramo is None:
                    continue
                p = paradas[j]
                nueva_mascara = mascara | (1 << j)
                clave_estado = (nueva_mascara, j)
                destino = estados.setdefault(clave_estado, [])
                for t, costo, camino in frente:
                    llegada = t + tramo
                    inicio_servicio = max(llegada, p["temprano"])
                    if inicio_servicio > p["objetivo"]:
                        continue
                    _agregar_pareto(
                        destino, inicio_servicio + p["servicio"],
                        costo + tramo, camino + (j,))

    completa = (1 << n) - 1
    mejor = None
    for ultima in range(n):
        for t, costo, camino in estados.get((completa, ultima), []):
            regreso = viaje[ultima + 1][base]
            if regreso is None:
                continue
            total = costo + regreso
            if mejor is None or total < mejor[0]:
                mejor = (total, camino)
    return None if mejor is None else list(mejor[1])


def _costo_orden(orden, viaje, paradas, base=0, devolver_tiempos=False):
    """Verifica una secuencia desde la medianoche y devuelve su costo."""
    t = 0
    previo = base
    costo = 0
    tiempos = []
    for j in orden:
        tramo = viaje[previo][j + 1]
        if tramo is None:
            return None
        p = paradas[j]
        llegada = t + tramo
        inicio_servicio = max(llegada, p["temprano"])
        if inicio_servicio > p["objetivo"]:
            return None
        t = inicio_servicio + p["servicio"]
        costo += tramo
        if devolver_tiempos:
            tiempos.append((j, llegada, inicio_servicio, t, tramo))
        previo = j + 1
    regreso = viaje[previo][base]
    if regreso is None:
        return None
    costo += regreso
    if devolver_tiempos:
        return costo, tiempos, t + regreso
    return costo


def _resolver_heuristico(matriz, paradas, base=0, primera_parada=None):
    """Inserción por menor costo + mejoras locales para muchas paradas.

    No garantiza el óptimo matemático, pero sí una secuencia factible con
    ventanas de tiempo. En las rutas normales (hasta 12 paradas) se usa el
    optimizador exacto.
    """
    n = len(paradas)
    viaje = [[None if x is None else x["duration_sec"] for x in fila]
             for fila in matriz]
    if primera_parada is not None:
        if _costo_orden([primera_parada], viaje, paradas, base) is None:
            return None
        orden = [primera_parada]
        pendientes = sorted(
            (j for j in range(n) if j != primera_parada),
            key=lambda k: (paradas[k]["objetivo"], paradas[k]["temprano"]))
    else:
        orden = []
        pendientes = sorted(
            range(n),
            key=lambda k: (paradas[k]["objetivo"], paradas[k]["temprano"]))

    def respeta_primera(candidato):
        return (primera_parada is None
                or (candidato and candidato[0] == primera_parada))

    for j in pendientes:
        mejor = None
        for pos in range(1 if primera_parada is not None else 0,
                         len(orden) + 1):
            candidato = orden[:pos] + [j] + orden[pos:]
            if not respeta_primera(candidato):
                continue
            costo = _costo_orden(candidato, viaje, paradas, base)
            if costo is not None and (mejor is None or costo < mejor[0]):
                mejor = (costo, candidato)
        if mejor is None:
            return None
        orden = mejor[1]

    def costo(o):
        return _costo_orden(o, viaje, paradas, base)

    actual = costo(orden)
    for _ in range(50):
        mejor_cambio = None
        # Mover una parada a otra posición.
        for i in range(n):
            for j in range(n):
                if i == j:
                    continue
                cand = orden[:]
                x = cand.pop(i)
                cand.insert(j, x)
                if not respeta_primera(cand):
                    continue
                c = costo(cand)
                if c is not None and c < actual and (
                        mejor_cambio is None or c < mejor_cambio[0]):
                    mejor_cambio = (c, cand)
        # Intercambiar dos paradas.
        for i in range(n - 1):
            for j in range(i + 1, n):
                cand = orden[:]
                cand[i], cand[j] = cand[j], cand[i]
                if not respeta_primera(cand):
                    continue
                c = costo(cand)
                if c is not None and c < actual and (
                        mejor_cambio is None or c < mejor_cambio[0]):
                    mejor_cambio = (c, cand)
        # Invertir un tramo (2-opt).
        for i in range(n - 1):
            for j in range(i + 1, n):
                cand = orden[:i] + list(reversed(orden[i:j + 1])) + orden[j + 1:]
                if not respeta_primera(cand):
                    continue
                c = costo(cand)
                if c is not None and c < actual and (
                        mejor_cambio is None or c < mejor_cambio[0]):
                    mejor_cambio = (c, cand)
        if mejor_cambio is None:
            break
        actual, orden = mejor_cambio
    return orden


def _factible_con_salida(orden, viaje, paradas, salida):
    t = salida
    previo = 0
    for j in orden:
        tramo = viaje[previo][j + 1]
        if tramo is None:
            return False
        p = paradas[j]
        inicio_servicio = max(t + tramo, p["temprano"])
        if inicio_servicio > p["objetivo"]:
            return False
        t = inicio_servicio + p["servicio"]
        previo = j + 1
    return viaje[previo][0] is not None


def _ultima_salida(orden, viaje, paradas):
    """Mayor hora de salida que aún permite llegar a todas las citas."""
    if not _factible_con_salida(orden, viaje, paradas, 0):
        return None
    lo = 0
    hi = max(p["objetivo"] for p in paradas) + 1
    while lo < hi:
        medio = (lo + hi + 1) // 2
        if _factible_con_salida(orden, viaje, paradas, medio):
            lo = medio
        else:
            hi = medio - 1
    return lo


def _simular_orden_global(orden, viaje, paradas, salida):
    """Simula una secuencia y devuelve tiempos absolutos (segundos)."""
    t = int(salida)
    previo = 0
    for j in orden:
        tramo = viaje[previo][j + 1]
        if tramo is None:
            return None
        p = paradas[j]
        inicio_servicio = max(t + tramo, p["temprano"])
        if inicio_servicio > p["objetivo"]:
            return None
        t = inicio_servicio + p["servicio"]
        previo = j + 1
    regreso = viaje[previo][0]
    if regreso is None:
        return None
    return {
        "salida_seg": int(salida),
        "ultima_entrega_seg": t,
        "regreso_seg": t + regreso,
        "carga_seg": t - int(salida),
    }


def _candidato_viaje(indices, matriz, viaje, paradas_originales, paradas,
                     inicio, tol, serv, max_carga_min, numero_a_indice,
                     ventana_dia=None):
    """Prueba un subconjunto de paradas como un solo viaje de hasta N minutos.

    Devuelve el orden, la salida más tardía y la salida más temprana que
    todavía permite que la última entrega ocurra dentro de las 2 horas.
    """
    indices = list(indices)
    if not indices:
        return None
    nodos = [0] + [j + 1 for j in indices]
    submatriz = [[matriz[a][b] for b in nodos] for a in nodos]
    subparadas = [paradas_originales[j] for j in indices]
    try:
        r = _planificar_con_matriz(
            submatriz, subparadas, inicio, tolerancia_antes_min=tol,
            servicio_min=serv, ventana_dia=ventana_dia)
    except ErrorRuta:
        return None
    orden = []
    for x in r.get("paradas") or []:
        clave = str(x.get("numero_pedido"))
        if clave not in numero_a_indice:
            return None
        orden.append(numero_a_indice[clave])
    orden = tuple(orden)
    latest = int(r.get("salida_seg") or 0)
    ultima = _simular_orden_global(orden, viaje, paradas, latest)
    if not ultima or ultima["carga_seg"] > int(max_carga_min) * 60:
        return None
    if _simular_orden_global(orden, viaje, paradas, 0) is None:
        return None
    # food(s) = fin_ultima_entrega(s) - s es no creciente: al salir más
    # tarde, el alimento pasa menos tiempo en el carro. Buscamos la salida
    # más temprana que todavía cumple el tope de 2 horas.
    lo, hi = 0, latest
    while lo < hi:
        medio = (lo + hi) // 2
        s = _simular_orden_global(orden, viaje, paradas, medio)
        if s is not None and s["carga_seg"] <= int(max_carga_min) * 60:
            hi = medio
        else:
            lo = medio + 1
    if lo > latest:
        return None
    return {
        "indices": tuple(indices),
        "orden": orden,
        "latest": latest,
        "min_food": lo,
    }


def _particion_exacta(paradas_originales, paradas, inicio, matriz, viaje,
                      tol, serv, max_carga_min, numero_a_indice,
                      ventana_dia=None):
    """Prueba todas las combinaciones (n <= 11) y busca la partición viable."""
    n = len(paradas)
    candidatos = {}
    for mascara in range(1, 1 << n):
        indices = [j for j in range(n) if (mascara >> j) & 1]
        c = _candidato_viaje(indices, matriz, viaje, paradas_originales,
                             paradas, inicio, tol, serv, max_carga_min,
                             numero_a_indice, ventana_dia=ventana_dia)
        if c:
            candidatos[mascara] = c
    if not candidatos:
        return None

    INF = 10 ** 15
    dp = [INF] * (1 << n)
    eleccion = [None] * (1 << n)
    dp[0] = 0
    for mascara in range(1 << n):
        previo = dp[mascara]
        if previo >= INF:
            continue
        for S, c in candidatos.items():
            if S & mascara:
                continue
            if previo > c["latest"]:
                continue
            salida = max(previo, c["min_food"])
            if salida > c["latest"]:
                continue
            sim = _simular_orden_global(c["orden"], viaje, paradas, salida)
            if not sim or sim["carga_seg"] > int(max_carga_min) * 60:
                continue
            nueva = mascara | S
            if sim["regreso_seg"] < dp[nueva]:
                dp[nueva] = sim["regreso_seg"]
                eleccion[nueva] = (mascara, S, salida)
    completa = (1 << n) - 1
    if dp[completa] >= INF:
        return None
    viajes = []
    m = completa
    while m:
        previo, S, salida = eleccion[m]
        viajes.append((candidatos[S]["indices"], salida))
        m = previo
    viajes.reverse()
    return viajes


def _particion_por_tiempo(paradas_originales, paradas, inicio, matriz, viaje,
                          tol, serv, max_carga_min, numero_a_indice,
                          ventana_dia=None):
    """Respaldo para muchas paradas: viajes de bloques consecutivos por hora.

    Se usa solo cuando hay más de 11 paradas. No garantiza el óptimo, pero
    prueba todas las divisiones por orden de hora y valida cada viaje.
    """
    n = len(paradas)
    orden_tiempo = sorted(
        range(n),
        key=lambda j: (paradas[j].get("objetivo_original", paradas[j]["objetivo"]),
                       paradas[j]["temprano"]))
    INF = 10 ** 15
    dp = [INF] * (n + 1)
    eleccion = [None] * (n + 1)
    dp[0] = 0
    for p in range(n):
        previo = dp[p]
        if previo >= INF:
            continue
        for fin in range(p + 1, n + 1):
            indices = orden_tiempo[p:fin]
            c = _candidato_viaje(indices, matriz, viaje, paradas_originales,
                                 paradas, inicio, tol, serv, max_carga_min,
                                 numero_a_indice, ventana_dia=ventana_dia)
            if not c or previo > c["latest"]:
                continue
            salida = max(previo, c["min_food"])
            if salida > c["latest"]:
                continue
            sim = _simular_orden_global(c["orden"], viaje, paradas, salida)
            if not sim or sim["carga_seg"] > int(max_carga_min) * 60:
                continue
            if sim["regreso_seg"] < dp[fin]:
                dp[fin] = sim["regreso_seg"]
                eleccion[fin] = (p, indices, salida)
    if dp[n] >= INF:
        return None
    viajes = []
    fin = n
    while fin:
        p, indices, salida = eleccion[fin]
        viajes.append((tuple(indices), salida))
        fin = p
    viajes.reverse()
    return viajes


def _planificar_con_matriz(matriz, paradas_originales, inicio, *,
                           tolerancia_antes_min=TOLERANCIA_ANTES_MIN,
                           servicio_min=SERVICIO_MIN,
                           salida_forzada=None, ventana_dia=None,
                           primera_parada=None, tarde_hasta_seg=None):
    """Parte pura del planificador (la usa también para pruebas)."""
    if not paradas_originales:
        raise ErrorRuta("No hay paradas pendientes para planificar.")
    paradas = _paradas_base(paradas_originales, tolerancia_antes_min,
                            servicio_min, ventana_dia=ventana_dia,
                            tarde_hasta_seg=tarde_hasta_seg)
    n = len(paradas)
    if primera_parada is not None:
        try:
            primera_parada = int(primera_parada)
        except Exception:
            raise ErrorRuta("La primera parada indicada no es válida.")
        if primera_parada < 0 or primera_parada >= n:
            raise ErrorRuta("La primera parada indicada no es válida.")
    if len(matriz) < n + 1:
        raise ErrorRuta("La matriz de viaje no corresponde a las paradas.")
    celdas_matriz = [
        celda for fila in matriz for celda in fila
        if isinstance(celda, dict)
    ]
    matriz_estimada = any(
        bool(celda.get("estimado_local")) for celda in celdas_matriz)
    motivo_estimacion = next((
        str(celda.get("motivo_estimacion") or "")
        for celda in celdas_matriz
        if celda.get("estimado_local")
    ), "")
    viaje = [[None if x is None else int(x["duration_sec"]) for x in fila]
             for fila in matriz]
    distancias = [[0 if x is None else int(x.get("distance_m") or 0)
                   for x in fila] for fila in matriz]
    if n <= MAX_PARADAS_EXACTO:
        orden = _resolver_exacto(
            matriz, paradas, primera_parada=primera_parada)
    else:
        orden = _resolver_heuristico(
            matriz, paradas, primera_parada=primera_parada)
    if orden is None:
        raise ErrorRuta(
            "No hay una secuencia que cumpla las ventanas de tiempo "
            "(hasta %d min antes y %d min de servicio por parada). "
            "Aumente la tolerancia, reduzca el servicio o revise las horas."
            % (tolerancia_antes_min, servicio_min))
    if salida_forzada is None:
        salida = _ultima_salida(orden, viaje, paradas)
        if salida is None:
            raise ErrorRuta("La secuencia encontrada no tiene una salida viable.")
    else:
        salida = int(salida_forzada)
        if not _factible_con_salida(orden, viaje, paradas, salida):
            raise ErrorRuta("La salida indicada no cumple las ventanas de tiempo.")

    t = salida
    previo = 0
    total_dist = 0
    detalle = []
    for numero, j in enumerate(orden, start=1):
        p = paradas[j]
        tramo = viaje[previo][j + 1]
        llegada = t + tramo
        inicio_servicio = max(llegada, p["temprano"])
        fin_servicio = inicio_servicio + p["servicio"]
        total_dist += distancias[previo][j + 1]
        d = p["datos"]
        detalle.append({
            "orden": numero,
            "numero_pedido": d.get("numero_pedido"),
            "cliente_nombre": d.get("cliente_nombre") or "",
            "distrito": d.get("distrito") or "",
            "direccion": (
                d.get("direccion_completada") or d.get("direccion") or ""),
            "direccion_original": d.get("direccion") or "",
            "direccion_completada": d.get("direccion_completada") or "",
            "hora_cita": _hhmm(p["objetivo_original"]),
            "llegada": _hhmm(llegada),
            "inicio_entrega": _hhmm(inicio_servicio),
            "fin_entrega": _hhmm(fin_servicio),
            "viaje_min": _minutos(tramo),
            "espera_min": _minutos(max(0, inicio_servicio - llegada)),
            "distancia_km": round(distancias[previo][j + 1] / 1000.0, 2),
            "ubicacion_estado": d.get("ubicacion_estado") or "pendiente",
            "revisar": str(d.get("ubicacion_estado") or "") not in (
                "validada", "validada_aproximada"),
            "aproximada": str(
                d.get("ubicacion_estado") or "") == "validada_aproximada",
            "lat": p["lat"], "lng": p["lng"],
        })
        t = fin_servicio
        previo = j + 1
    regreso = t + viaje[previo][0]
    total_dist += distancias[previo][0]
    revisar = sum(1 for x in detalle if x["revisar"])
    aproximadas = sum(1 for x in detalle if x.get("aproximada"))
    return {
        "ok": True,
        "fecha": paradas_originales[0].get("fecha_entrega"),
        "salida": _hhmm(salida),
        "salida_seg": salida,
        "regreso": _hhmm(regreso),
        "regreso_seg": regreso,
        "duracion_min": _minutos(regreso - salida),
        "distancia_km": round(total_dist / 1000.0, 2),
        "carga_min": _minutos(t - salida),
        "carga_seg": t - salida,
        "ultima_entrega_seg": t,
        "paradas": detalle,
        "revisar": revisar,
        "aproximadas": aproximadas,
        "metodo": "exacto" if n <= MAX_PARADAS_EXACTO else "heuristico",
        "matriz_estimada": matriz_estimada,
        "motivo_estimacion": motivo_estimacion,
        "modo_horario": (
            "flexible" if ventana_dia else
            ("tardio" if tarde_hasta_seg is not None else "exacto")),
        "jornada_inicio": _hhmm(ventana_dia[0]) if ventana_dia else "",
        "jornada_fin": (
            _hhmm(ventana_dia[1]) if ventana_dia else
            (_hhmm(tarde_hasta_seg) if tarde_hasta_seg is not None else "")),
    }


def planificar_ruta(inicio, paradas, *, fecha=None, tolerancia_antes_min=15,
                    servicio_min=5, clave=None, departure_time=None,
                    max_carga_min=MAX_CARGA_MIN, ventana_dia=None,
                    salida_forzada=None):
    """Calcula la secuencia, la salida y los ETA de un móvil.

    ``inicio`` debe tener latitud/longitud; ``paradas`` son los pedidos de
    una misma fecha. Si no se pasa ``departure_time``, Routes API usa el
    tráfico actual; en pruebas con fechas pasadas es lo recomendado.
    """
    if not paradas:
        raise ErrorRuta("No hay paradas pendientes para planificar.")
    if not inicio:
        raise ErrorRuta("No hay punto de partida configurado.")
    paradas_norm = _paradas_base(paradas, tolerancia_antes_min, servicio_min,
                                 ventana_dia=ventana_dia)
    matriz = _matriz_de_tiempo(inicio, paradas_norm, clave=clave,
                               departure_time=departure_time)
    if not matriz or len(matriz) < len(paradas) + 1:
        raise ErrorRuta("Routes API no devolvió la matriz de tiempos.")
    resultado = _planificar_con_matriz(
        matriz, paradas, inicio,
        tolerancia_antes_min=tolerancia_antes_min,
        servicio_min=servicio_min, ventana_dia=ventana_dia,
        salida_forzada=salida_forzada)
    if fecha is not None:
        try:
            resultado["fecha"] = fecha
        except Exception:
            pass
    if (max_carga_min is not None
            and (resultado.get("carga_seg") or 0) > int(max_carga_min) * 60):
        raise ErrorRuta(
            "El viaje requiere %d min desde la salida hasta la última entrega; "
            "supera el máximo de %d min. Divida la ruta en varios viajes."
            % (int(resultado.get("carga_min") or 0), int(max_carga_min)))
    return resultado


def planificar_jornada(inicio, paradas, *, fecha=None,
                      tolerancia_antes_min=15, servicio_min=5, clave=None,
                      departure_time=None, max_carga_min=MAX_CARGA_MIN,
                      jornada_inicio=None, jornada_fin=None):
    """Planifica uno o varios viajes del móvil, cada uno de hasta 2 horas.

    Cada viaje sale y regresa a la tienda. La carga de alimentos se mide
    desde la salida hasta terminar la última entrega. Entre viajes se puede
    esperar en la tienda y volver a cargar.
    """
    if not paradas:
        raise ErrorRuta("No hay paradas pendientes para planificar.")
    if not inicio:
        raise ErrorRuta("No hay punto de partida configurado.")
    ventana_dia = None
    if jornada_inicio is not None or jornada_fin is not None:
        if jornada_inicio is None or jornada_fin is None:
            raise ErrorRuta("Indique inicio y fin de la jornada flexible.")
        ini = _segundos_hora(jornada_inicio)
        fin = _segundos_hora(jornada_fin)
        if fin <= ini:
            raise ErrorRuta("El fin de la jornada debe ser posterior al inicio.")
        ventana_dia = (ini, fin)
    paradas_norm = _paradas_base(paradas, tolerancia_antes_min, servicio_min,
                                 ventana_dia=ventana_dia)
    n = len(paradas_norm)
    matriz = _matriz_de_tiempo(inicio, paradas_norm, clave=clave,
                               departure_time=departure_time)
    if not matriz or len(matriz) < n + 1:
        raise ErrorRuta("Routes API no devolvió la matriz de tiempos.")
    viaje = [[None if x is None else int(x["duration_sec"]) for x in fila]
             for fila in matriz]
    numero_a_indice = {}
    for j, p in enumerate(paradas):
        numero_a_indice[str(p.get("numero_pedido"))] = j
    if n <= MAX_PARADAS_PARTICION:
        segmentos = _particion_exacta(
            paradas, paradas_norm, inicio, matriz, viaje,
            tolerancia_antes_min, servicio_min, max_carga_min,
            numero_a_indice, ventana_dia=ventana_dia)
    else:
        segmentos = _particion_por_tiempo(
            paradas, paradas_norm, inicio, matriz, viaje,
            tolerancia_antes_min, servicio_min, max_carga_min,
            numero_a_indice, ventana_dia=ventana_dia)
    if not segmentos:
        if ventana_dia:
            raise ErrorRuta(
                "No se pudo organizar las %d paradas en viajes de hasta %d minutos "
                "(salida hasta última entrega) dentro de la jornada flexible "
                "%s a %s. Amplíe la jornada, reasigne paradas a otros móviles "
                "o reduzca el servicio por parada."
                % (n, int(max_carga_min), _hhmm(ventana_dia[0]),
                   _hhmm(ventana_dia[1])))
        raise ErrorRuta(
            "No se pudo organizar las %d paradas en viajes de hasta %d minutos "
            "(salida hasta última entrega) sin llegar después de la hora pactada. "
            "Reasigne paradas a otros móviles, aumente la tolerancia antes de "
            "la cita o reduzca el servicio por parada."
            % (n, int(max_carga_min)))
    viajes = []
    for i, (indices, salida) in enumerate(segmentos, start=1):
        nodos = [0] + [j + 1 for j in indices]
        submatriz = [[matriz[a][b] for b in nodos] for a in nodos]
        subparadas = [paradas[j] for j in indices]
        r = _planificar_con_matriz(
            submatriz, subparadas, inicio,
            tolerancia_antes_min=tolerancia_antes_min,
            servicio_min=servicio_min, salida_forzada=salida,
            ventana_dia=ventana_dia)
        r["viaje_num"] = i
        r["total_viajes"] = len(segmentos)
        r["limite_carga_min"] = int(max_carga_min)
        viajes.append(r)
    matriz_estimada = any(bool(v.get("matriz_estimada")) for v in viajes)
    motivo_estimacion = next((
        str(v.get("motivo_estimacion") or "")
        for v in viajes if v.get("matriz_estimada")
    ), "")
    return {
        "ok": True,
        "fecha": fecha,
        "viajes": viajes,
        "total_paradas": n,
        "total_km": round(sum(float(v.get("distancia_km") or 0)
                              for v in viajes), 2),
        "total_viajes": len(viajes),
        "revisar": sum(int(v.get("revisar") or 0) for v in viajes),
        "aproximadas": sum(int(v.get("aproximadas") or 0) for v in viajes),
        "max_carga_min": int(max_carga_min),
        "modo_horario": "flexible" if ventana_dia else "exacto",
        "jornada_inicio": _hhmm(ventana_dia[0]) if ventana_dia else "",
        "jornada_fin": _hhmm(ventana_dia[1]) if ventana_dia else "",
        "metodo": ("exacto" if n <= MAX_PARADAS_PARTICION
                   else "por_hora"),
        "matriz_estimada": matriz_estimada,
        "motivo_estimacion": motivo_estimacion,
    }


def hora_para_trafico(fecha, paradas, ahora=None):
    """Devuelve un RFC3339 para pedir tráfico previsto, o None.

    Solo se envía una hora futura (hasta 7 días); en fechas pasadas o muy
    lejanas se deja que Routes API use el tráfico actual como referencia.
    """
    if fecha is None or not paradas:
        return None
    try:
        if isinstance(fecha, str):
            fecha = datetime.strptime(fecha[:10], "%Y-%m-%d").date()
        if not isinstance(fecha, _date):
            return None
        if ahora is None:
            ahora = datetime.now().astimezone()
        try:
            from zoneinfo import ZoneInfo
            zona = ZoneInfo("America/Lima")
        except Exception:
            zona = ahora.tzinfo
        objetivo_min = min(_segundos_hora(
            p.get("hora_comprometida", p.get("hora_cita"))) for p in paradas)
        aprox = datetime.combine(fecha, datetime.min.time()).replace(
            tzinfo=zona) + timedelta(seconds=objetivo_min) - timedelta(hours=1)
        if aprox <= ahora + timedelta(minutes=2):
            return None
        if aprox > ahora + timedelta(days=7):
            return None
        return aprox.isoformat(timespec="seconds")
    except Exception:
        return None
