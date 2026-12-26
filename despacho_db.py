# -*- coding: utf-8 -*-
"""Persistencia del módulo Planificación de Despacho.

Toda la información vive en Supabase, en tablas nuevas que no duplican flota,
conductores, clientes ni usuarios. Las tablas se crean de forma aditiva e
idempotente; el módulo nunca borra datos existentes de otros módulos.

La conexión se recibe desde quien llama para poder reutilizar el pool de
conexion.py y para permitir pruebas dentro de una transacción con rollback.
"""
from __future__ import annotations

import hashlib
import json
from datetime import date, datetime, time, timedelta

import despacho_excel


TABLAS_NUEVAS = (
    "despacho_puntos_partida",
    "despacho_configuracion",
    "despacho_vehiculo_perfil",
    "despacho_importaciones",
    "despacho_pedidos",
    "despacho_pedido_detalle",
    "despacho_ubicaciones",
    "despacho_geocache",
    "despacho_cambios",
    "despacho_rutas",
    "despacho_ruta_paradas",
    "despacho_correcciones_direccion",
    "despacho_exclusiones_autoasignacion",
)


DDL = (
    """
    CREATE TABLE IF NOT EXISTS despacho_puntos_partida (
        id BIGSERIAL PRIMARY KEY,
        nombre TEXT NOT NULL,
        direccion TEXT,
        distrito TEXT,
        latitud NUMERIC(12, 8),
        longitud NUMERIC(12, 8),
        es_principal BOOLEAN NOT NULL DEFAULT FALSE,
        activo BOOLEAN NOT NULL DEFAULT TRUE,
        creado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_configuracion (
        id SMALLINT PRIMARY KEY DEFAULT 1 CHECK (id = 1),
        datos JSONB NOT NULL DEFAULT '{}'::jsonb,
        actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        actualizado_por TEXT
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_vehiculo_perfil (
        id_vehiculo INTEGER PRIMARY KEY
            REFERENCES flota_vehiculos(id) ON DELETE CASCADE,
        tipo_unidad TEXT,
        capacidad_kg NUMERIC(12, 3),
        capacidad_m3 NUMERIC(12, 4),
        id_punto_partida BIGINT REFERENCES despacho_puntos_partida(id)
            ON DELETE SET NULL,
        hora_inicio TIME,
        hora_fin TIME,
        disponible_despacho BOOLEAN NOT NULL DEFAULT TRUE,
        max_pedidos_viaje INTEGER NOT NULL DEFAULT 0,
        consumo_combustible NUMERIC(12, 4),
        unidad_consumo TEXT,
        costo_por_km NUMERIC(12, 4),
        notas TEXT,
        actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_importaciones (
        id BIGSERIAL PRIMARY KEY,
        archivo_nombre TEXT NOT NULL,
        archivo_hash TEXT,
        hoja TEXT,
        fila_encabezado INTEGER,
        usuario TEXT NOT NULL,
        fecha_carga TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        filas_detectadas INTEGER NOT NULL DEFAULT 0,
        pedidos_detectados INTEGER NOT NULL DEFAULT 0,
        productos_detectados INTEGER NOT NULL DEFAULT 0,
        pedidos_nuevos INTEGER NOT NULL DEFAULT 0,
        pedidos_actualizados INTEGER NOT NULL DEFAULT 0,
        pedidos_omitidos INTEGER NOT NULL DEFAULT 0,
        pedidos_sin_cambios INTEGER NOT NULL DEFAULT 0,
        estado TEXT NOT NULL DEFAULT 'Procesando',
        resumen JSONB NOT NULL DEFAULT '{}'::jsonb
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_pedidos (
        id BIGSERIAL PRIMARY KEY,
        numero_pedido TEXT NOT NULL UNIQUE,
        fecha_entrega DATE,
        hora_comprometida TIME,
        modalidad_horario TEXT NOT NULL DEFAULT 'exacta',
        fecha_pedido TIMESTAMP,
        cliente_nombre TEXT,
        cliente_ruc TEXT,
        cliente_codigo TEXT,
        contacto_nombre TEXT,
        contacto_telefono TEXT,
        direccion TEXT,
        distrito TEXT,
        referencia TEXT,
        id_importacion BIGINT REFERENCES despacho_importaciones(id)
            ON DELETE SET NULL,
        estado TEXT NOT NULL DEFAULT 'Importado',
        id_vehiculo INTEGER REFERENCES flota_vehiculos(id)
            ON DELETE SET NULL,
        bultos INTEGER NOT NULL DEFAULT 0,
        bloqueado BOOLEAN NOT NULL DEFAULT FALSE,
        prioridad INTEGER NOT NULL DEFAULT 0,
        observaciones TEXT,
        datos_origen JSONB NOT NULL DEFAULT '{}'::jsonb,
        creado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        actualizado_por TEXT
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_pedido_detalle (
        id BIGSERIAL PRIMARY KEY,
        id_pedido BIGINT NOT NULL REFERENCES despacho_pedidos(id)
            ON DELETE CASCADE,
        linea_origen INTEGER,
        item_docu TEXT,
        serie_numero TEXT,
        descripcion_producto TEXT NOT NULL,
        categoria TEXT,
        cantidad NUMERIC(14, 3) NOT NULL DEFAULT 0,
        datos_origen JSONB NOT NULL DEFAULT '{}'::jsonb,
        hash_linea TEXT NOT NULL,
        creado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        UNIQUE (id_pedido, hash_linea)
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_ubicaciones (
        id_pedido BIGINT PRIMARY KEY REFERENCES despacho_pedidos(id)
            ON DELETE CASCADE,
        direccion_normalizada TEXT,
        direccion_completada TEXT,
        latitud NUMERIC(12, 8),
        longitud NUMERIC(12, 8),
        place_id TEXT,
        distrito_detectado TEXT,
        precision TEXT,
        estado TEXT NOT NULL DEFAULT 'pendiente',
        componentes JSONB NOT NULL DEFAULT '{}'::jsonb,
        pin_manual BOOLEAN NOT NULL DEFAULT FALSE,
        validado_por TEXT,
        validado_en TIMESTAMPTZ,
        actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_geocache (
        hash_consulta TEXT PRIMARY KEY,
        consulta TEXT NOT NULL,
        place_id TEXT,
        direccion_normalizada TEXT,
        latitud NUMERIC(12, 8),
        longitud NUMERIC(12, 8),
        componentes JSONB NOT NULL DEFAULT '{}'::jsonb,
        creado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        expira_en TIMESTAMPTZ
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_cambios (
        id BIGSERIAL PRIMARY KEY,
        entidad TEXT NOT NULL,
        id_entidad TEXT,
        accion TEXT NOT NULL,
        antes JSONB NOT NULL DEFAULT '{}'::jsonb,
        despues JSONB NOT NULL DEFAULT '{}'::jsonb,
        usuario TEXT,
        fecha TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
    """,
    "ALTER TABLE despacho_pedidos ADD COLUMN IF NOT EXISTS bultos INTEGER NOT NULL DEFAULT 0",
    """
    CREATE TABLE IF NOT EXISTS despacho_rutas (
        id BIGSERIAL PRIMARY KEY,
        id_vehiculo INTEGER NOT NULL REFERENCES flota_vehiculos(id)
            ON DELETE CASCADE,
        fecha_entrega DATE,
        salida TEXT,
        regreso TEXT,
        duracion_min INTEGER,
        distancia_km NUMERIC(12, 2),
        carga_min INTEGER,
        excede_2h BOOLEAN NOT NULL DEFAULT FALSE,
        bloque TEXT,
        viaje_num INTEGER,
        modo_horario TEXT,
        jornada_inicio TEXT,
        jornada_fin TEXT,
        estado TEXT NOT NULL DEFAULT 'Activa',
        creado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        creado_por TEXT
    )
    """,
    "ALTER TABLE despacho_rutas ADD COLUMN IF NOT EXISTS bloque TEXT",
    "ALTER TABLE despacho_rutas ADD COLUMN IF NOT EXISTS viaje_num INTEGER",
    "ALTER TABLE despacho_vehiculo_perfil ADD COLUMN IF NOT EXISTS "
    "max_pedidos_viaje INTEGER NOT NULL DEFAULT 0",
    "ALTER TABLE despacho_ubicaciones ADD COLUMN IF NOT EXISTS "
    "direccion_completada TEXT",
    """
    CREATE TABLE IF NOT EXISTS despacho_ruta_paradas (
        id BIGSERIAL PRIMARY KEY,
        id_ruta BIGINT NOT NULL REFERENCES despacho_rutas(id)
            ON DELETE CASCADE,
        id_pedido BIGINT NOT NULL REFERENCES despacho_pedidos(id)
            ON DELETE CASCADE,
        orden INTEGER NOT NULL,
        hora_cita TEXT,
        llegada TEXT,
        inicio_entrega TEXT,
        fin_entrega TEXT,
        viaje_min INTEGER,
        espera_min INTEGER,
        distancia_km NUMERIC(12, 2),
        UNIQUE (id_ruta, id_pedido),
        UNIQUE (id_ruta, orden)
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_correcciones_direccion (
        id BIGSERIAL PRIMARY KEY,
        clave_original TEXT NOT NULL UNIQUE,
        direccion_original TEXT NOT NULL,
        distrito TEXT NOT NULL,
        direccion_corregida TEXT NOT NULL,
        origen TEXT NOT NULL DEFAULT 'IA',
        latitud NUMERIC(12, 8),
        longitud NUMERIC(12, 8),
        place_id TEXT,
        precision TEXT,
        direccion_normalizada TEXT,
        usos INTEGER NOT NULL DEFAULT 1,
        creado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW()
    )
    """,
    """
    CREATE TABLE IF NOT EXISTS despacho_exclusiones_autoasignacion (
        fecha_entrega DATE NOT NULL,
        id_vehiculo INTEGER NOT NULL
            REFERENCES flota_vehiculos(id) ON DELETE CASCADE,
        creado_por TEXT,
        creado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        actualizado_en TIMESTAMPTZ NOT NULL DEFAULT NOW(),
        PRIMARY KEY (fecha_entrega, id_vehiculo)
    )
    """,
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_fecha ON despacho_pedidos (fecha_entrega, hora_comprometida)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_estado ON despacho_pedidos (estado)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_vehiculo ON despacho_pedidos (id_vehiculo)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_distrito ON despacho_pedidos (distrito)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_cliente ON despacho_pedidos (cliente_nombre)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_detalle_pedido ON despacho_pedido_detalle (id_pedido)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_importaciones_fecha ON despacho_importaciones (fecha_carga DESC)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_cambios_fecha ON despacho_cambios (fecha DESC)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_geocache_expira ON despacho_geocache (expira_en)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_rutas_vehiculo ON despacho_rutas (id_vehiculo, creado_en DESC)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_rutas_estado ON despacho_rutas (estado)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_ruta_paradas_ruta ON despacho_ruta_paradas (id_ruta, orden)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_ruta_paradas_pedido ON despacho_ruta_paradas (id_pedido)",
)


def _json(valor):
    return json.dumps(valor, ensure_ascii=False, default=str)


def _texto(valor):
    return despacho_excel.texto(valor)


def _fecha_iso(valor):
    if isinstance(valor, datetime):
        return valor.date().isoformat()
    if isinstance(valor, date):
        return valor.isoformat()
    return str(valor or "")[:10]


def _hora_iso(valor):
    if isinstance(valor, time):
        return valor.strftime("%H:%M:%S")
    s = str(valor or "")
    return (s[:8] if len(s) >= 8 else s)


def _detalle_tupla(detalle):
    return (
        _texto(detalle.get("descripcion_producto")).upper(),
        _texto(detalle.get("categoria")).upper(),
        round(float(detalle.get("cantidad") or 0), 3),
    )


def _etiqueta_campo(campo):
    return {
        "fecha_entrega": "Fecha de entrega",
        "hora_comprometida": "Hora de entrega",
        "cliente_nombre": "Cliente",
        "cliente_ruc": "RUC",
        "cliente_codigo": "Código de cliente",
        "contacto_nombre": "Nombre de contacto",
        "contacto_telefono": "Teléfono de contacto",
        "direccion": "Dirección",
        "distrito": "Distrito",
        "referencia": "Referencia",
    }.get(campo, campo)


def _asignar_hashes(detalles):
    """Hash estable por contenido; admite líneas repetidas usando la ocurrencia."""
    vistos = {}
    for detalle in detalles:
        base = _detalle_tupla(detalle)
        n = vistos.get(base, 0)
        vistos[base] = n + 1
        payload = json.dumps(
            {"descripcion": base[0], "categoria": base[1],
             "cantidad": base[2], "ocurrencia": n},
            ensure_ascii=False, sort_keys=True,
        )
        detalle["hash_linea"] = hashlib.sha256(
            payload.encode("utf-8")).hexdigest()


def asegurar_esquema(conn=None):
    """Crea las tablas nuevas. Devuelve (ok, detalle). No modifica tablas ajenas."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return False, "No hay conexión con Supabase."
    try:
        cur = conn.cursor()
        for sql in DDL:
            cur.execute(sql)

        # RLS para que estas tablas no queden expuestas por la API REST de
        # Supabase. La aplicación de escritorio y la API usan la conexión
        # directa (postgres), que no resulta afectada.
        for tabla in TABLAS_NUEVAS:
            cur.execute("ALTER TABLE %s ENABLE ROW LEVEL SECURITY" % tabla)

        cur.execute("SELECT COUNT(*) FROM despacho_puntos_partida")
        if (cur.fetchone() or [0])[0] == 0:
            # Dato confirmado por el usuario; las coordenadas se geocodifican
            # más adelante. No se inventan.
            cur.execute(
                "INSERT INTO despacho_puntos_partida "
                "(nombre, direccion, distrito, es_principal, activo) "
                "VALUES (%s, %s, %s, TRUE, TRUE)",
                ("Tienda central", "Av. Del Ejército 1324", "MAGDALENA DEL MAR"),
            )
        if propia:
            conn.commit()
        return True, ""
    except Exception as e:
        try:
            conn.rollback()
        except Exception:
            pass
        return False, str(e)
    finally:
        if propia:
            liberar_conexion(conn)


def _pedido_actual_db(conn, numero_pedido):
    cur = conn.cursor()
    cur.execute(
        """
        SELECT id, fecha_entrega, hora_comprometida, cliente_nombre,
               cliente_ruc, cliente_codigo, contacto_nombre,
               contacto_telefono, direccion, distrito, referencia,
               modalidad_horario
        FROM despacho_pedidos
        WHERE numero_pedido = %s
        """,
        (numero_pedido,),
    )
    fila = cur.fetchone()
    if not fila:
        return None
    claves = ("id", "fecha_entrega", "hora_comprometida", "cliente_nombre",
              "cliente_ruc", "cliente_codigo", "contacto_nombre",
              "contacto_telefono", "direccion", "distrito", "referencia",
              "modalidad_horario")
    return dict(zip(claves, fila))


def _detalles_actuales_db(conn, id_pedido):
    cur = conn.cursor()
    cur.execute(
        """
        SELECT linea_origen, descripcion_producto, categoria, cantidad
        FROM despacho_pedido_detalle
        WHERE id_pedido = %s
        ORDER BY linea_origen NULLS LAST, id
        """,
        (id_pedido,),
    )
    return [
        {"linea_origen": r[0], "descripcion_producto": r[1],
         "categoria": r[2], "cantidad": r[3]}
        for r in cur.fetchall()
    ]


def _cambios_entre(actual, detalles_actuales, pedido):
    """Devuelve (cambios, detalles_cambiaron). No compara valores vacíos del
    archivo para no borrar contactos/direcciones completados a mano."""
    campos = {}
    for campo in (
        "fecha_entrega", "hora_comprometida", "cliente_nombre", "cliente_ruc",
        "cliente_codigo", "contacto_nombre", "contacto_telefono", "direccion",
        "distrito", "referencia",
    ):
        nuevo = pedido.get(campo)
        if campo in ("fecha_entrega", "hora_comprometida"):
            nuevo_txt = _fecha_iso(nuevo) if campo == "fecha_entrega" else _hora_iso(nuevo)
            actual_txt = _fecha_iso(actual.get(campo)) if campo == "fecha_entrega" else _hora_iso(actual.get(campo))
        else:
            nuevo_txt = _texto(nuevo)
            actual_txt = _texto(actual.get(campo))
        if not nuevo_txt:
            continue
        if nuevo_txt != actual_txt:
            campos[campo] = {
                "etiqueta": _etiqueta_campo(campo),
                "anterior": actual_txt,
                "nuevo": nuevo_txt,
            }

    actuales = sorted(_detalle_tupla(d) for d in detalles_actuales)
    nuevos = sorted(_detalle_tupla(d) for d in (pedido.get("detalles") or []))
    detalles_cambiaron = actuales != nuevos
    if detalles_cambiaron:
        campos["detalle"] = {
            "etiqueta": "Detalle de productos",
            "anterior": "%d línea(s)" % len(actuales),
            "nuevo": "%d línea(s)" % len(nuevos),
        }
    return campos, detalles_cambiaron


def marcar_existentes(analisis, conn=None):
    """Marca los pedidos ya importados y calcula los cambios contra la base."""
    from conexion import conectar_db, liberar_conexion

    pedidos = analisis.get("pedidos") or []
    if not pedidos:
        return 0
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return 0
    try:
        cur = conn.cursor()
        numeros = [p["numero_pedido"] for p in pedidos]
        cur.execute(
            """
            SELECT id, numero_pedido, fecha_entrega, hora_comprometida,
                   cliente_nombre, cliente_ruc, cliente_codigo,
                   contacto_nombre, contacto_telefono, direccion, distrito,
                   referencia, modalidad_horario
            FROM despacho_pedidos
            WHERE numero_pedido = ANY(%s)
            """,
            (numeros,),
        )
        claves = ("id", "numero_pedido", "fecha_entrega", "hora_comprometida",
                  "cliente_nombre", "cliente_ruc", "cliente_codigo",
                  "contacto_nombre", "contacto_telefono", "direccion",
                  "distrito", "referencia", "modalidad_horario")
        existentes = {}
        ids = []
        for fila in cur.fetchall():
            d = dict(zip(claves, fila))
            existentes[d["numero_pedido"]] = d
            ids.append(d["id"])

        detalles_por_id = {}
        if ids:
            cur.execute(
                """
                SELECT id_pedido, linea_origen, descripcion_producto,
                       categoria, cantidad
                FROM despacho_pedido_detalle
                WHERE id_pedido = ANY(%s)
                ORDER BY linea_origen NULLS LAST, id
                """,
                (ids,),
            )
            for r in cur.fetchall():
                detalles_por_id.setdefault(r[0], []).append({
                    "linea_origen": r[1],
                    "descripcion_producto": r[2],
                    "categoria": r[3],
                    "cantidad": r[4],
                })

        for pedido in pedidos:
            actual = existentes.get(pedido["numero_pedido"])
            if not actual:
                pedido["existente"] = False
                pedido["id_pedido_actual"] = None
                pedido["cambios"] = {}
                pedido["sin_cambios"] = False
                continue
            cambios, detalles_cambiaron = _cambios_entre(
                actual, detalles_por_id.get(actual["id"], []), pedido)
            pedido["existente"] = True
            pedido["id_pedido_actual"] = actual["id"]
            pedido["cambios"] = cambios
            pedido["sin_cambios"] = not cambios and not detalles_cambiaron
        despacho_excel.recalcular_resumen(analisis)
        return sum(1 for p in pedidos if p.get("existente"))
    except Exception:
        for pedido in pedidos:
            pedido.setdefault("existente", False)
        return 0
    finally:
        if propia:
            liberar_conexion(conn)


def _guardar_detalles(conn, id_pedido, detalles):
    _asignar_hashes(detalles)
    cur = conn.cursor()
    cur.execute("DELETE FROM despacho_pedido_detalle WHERE id_pedido = %s",
                (id_pedido,))
    for d in detalles:
        cur.execute(
            """
            INSERT INTO despacho_pedido_detalle
                (id_pedido, linea_origen, item_docu, serie_numero,
                 descripcion_producto, categoria, cantidad, datos_origen,
                 hash_linea)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s::jsonb, %s)
            ON CONFLICT (id_pedido, hash_linea) DO UPDATE SET
                linea_origen = EXCLUDED.linea_origen,
                item_docu = EXCLUDED.item_docu,
                serie_numero = EXCLUDED.serie_numero,
                descripcion_producto = EXCLUDED.descripcion_producto,
                categoria = EXCLUDED.categoria,
                cantidad = EXCLUDED.cantidad,
                datos_origen = EXCLUDED.datos_origen
            """,
            (
                id_pedido,
                d.get("linea_origen"),
                d.get("item_docu"),
                d.get("serie_numero"),
                d.get("descripcion_producto") or "",
                d.get("categoria"),
                d.get("cantidad") or 0,
                _json(d.get("datos_origen") or {}),
                d["hash_linea"],
            ),
        )


def importar_analisis(analisis, usuario, actualizar_existentes=True,
                      conn=None, commit=True, progreso=None):
    """Importa/actualiza los pedidos del análisis de forma transaccional.

    No toca asignaciones de móvil, estados de entrega, bloqueos ni
    planificaciones. Devuelve un resumen de la operación.
    """
    from conexion import conectar_db, liberar_conexion

    pedidos = analisis.get("pedidos") or []
    if not pedidos:
        raise ValueError("No hay pedidos para importar.")
    con_error = [p for p in pedidos if p.get("estado") == "error"]
    if con_error:
        raise ValueError(
            "Hay %d pedido(s) con errores. Corrígelos antes de importar." %
            len(con_error))

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")

    cur = conn.cursor()
    r = analisis.get("resumen") or {}
    try:
        cur.execute(
            """
            INSERT INTO despacho_importaciones
                (archivo_nombre, archivo_hash, hoja, fila_encabezado, usuario,
                 filas_detectadas, pedidos_detectados, productos_detectados,
                 estado, resumen)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s::jsonb)
            RETURNING id
            """,
            (
                r.get("archivo") or "archivo.xlsx",
                r.get("archivo_hash"),
                analisis.get("hoja"),
                r.get("fila_encabezado"),
                usuario or "",
                int(r.get("filas_detectadas") or 0),
                int(r.get("pedidos_unicos") or len(pedidos)),
                int(r.get("productos_lineas") or 0),
                "Procesando",
                _json(r),
            ),
        )
        id_importacion = cur.fetchone()[0]

        nuevos = actualizados = omitidos = sin_cambios = 0
        detalle_cambios = {}

        for i_pedido, pedido in enumerate(pedidos, start=1):
            numero = pedido["numero_pedido"]
            if progreso is not None:
                try:
                    progreso(i_pedido, len(pedidos), numero)
                except Exception:
                    pass
            actual = _pedido_actual_db(conn, numero)

            if actual:
                if not actualizar_existentes:
                    omitidos += 1
                    continue
                detalles_actuales = _detalles_actuales_db(conn, actual["id"])
                cambios, detalles_cambiaron = _cambios_entre(
                    actual, detalles_actuales, pedido)
                if not cambios and not detalles_cambiaron:
                    sin_cambios += 1
                    pedido["existente"] = True
                    pedido["id_pedido_actual"] = actual["id"]
                    continue

                # Los campos que llegan vacíos en el archivo conservan lo que
                # ya existía (por ejemplo un contacto ingresado manualmente).
                def valor(campo, fecha=False, hora=False):
                    nuevo = pedido.get(campo)
                    if fecha:
                        nuevo = _fecha_iso(nuevo) if nuevo else ""
                    elif hora:
                        nuevo = _hora_iso(nuevo) if nuevo else ""
                    else:
                        nuevo = _texto(nuevo)
                    if not nuevo:
                        actual_val = actual.get(campo)
                        if fecha:
                            nuevo = _fecha_iso(actual_val)
                        elif hora:
                            nuevo = _hora_iso(actual_val)
                        else:
                            nuevo = _texto(actual_val)
                    return nuevo

                cur.execute(
                    """
                    UPDATE despacho_pedidos SET
                        fecha_entrega = %s,
                        hora_comprometida = %s,
                        cliente_nombre = %s,
                        cliente_ruc = %s,
                        cliente_codigo = %s,
                        contacto_nombre = %s,
                        contacto_telefono = %s,
                        direccion = %s,
                        distrito = %s,
                        referencia = %s,
                        id_importacion = %s,
                        datos_origen = %s::jsonb,
                        actualizado_en = NOW(),
                        actualizado_por = %s
                    WHERE id = %s
                    """,
                    (
                        valor("fecha_entrega", fecha=True) or None,
                        valor("hora_comprometida", hora=True) or None,
                        valor("cliente_nombre"),
                        valor("cliente_ruc"),
                        valor("cliente_codigo"),
                        valor("contacto_nombre"),
                        valor("contacto_telefono"),
                        valor("direccion"),
                        valor("distrito"),
                        valor("referencia"),
                        id_importacion,
                        _json(pedido.get("datos_origen") or {}),
                        usuario or "",
                        actual["id"],
                    ),
                )
                if detalles_cambiaron:
                    _guardar_detalles(conn, actual["id"], pedido.get("detalles") or [])
                if "direccion" in cambios or "distrito" in cambios:
                    # La ubicación anterior ya no corresponde a la nueva
                    # dirección; se geocodificará de nuevo.
                    cur.execute(
                        "DELETE FROM despacho_ubicaciones WHERE id_pedido = %s",
                        (actual["id"],),
                    )
                actualizados += 1
                detalle_cambios[numero] = cambios
                antes = {k: v.get("anterior") for k, v in cambios.items()}
                despues = {k: v.get("nuevo") for k, v in cambios.items()}
                cur.execute(
                    """
                    INSERT INTO despacho_cambios
                        (entidad, id_entidad, accion, antes, despues, usuario)
                    VALUES ('pedido', %s, 'actualizado', %s::jsonb,
                            %s::jsonb, %s)
                    """,
                    (
                        str(actual["id"]),
                        _json(antes),
                        _json({"numero_pedido": numero, "campos": despues}),
                        usuario or "",
                    ),
                )
                pedido["existente"] = True
                pedido["id_pedido_actual"] = actual["id"]
                pedido["sin_cambios"] = False
            else:
                cur.execute(
                    """
                    INSERT INTO despacho_pedidos
                        (numero_pedido, fecha_entrega, hora_comprometida,
                         modalidad_horario, fecha_pedido, cliente_nombre,
                         cliente_ruc, cliente_codigo, contacto_nombre,
                         contacto_telefono, direccion, distrito, referencia,
                         id_importacion, estado, datos_origen,
                         actualizado_por)
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s,
                            %s, %s, %s, 'Importado', %s::jsonb, %s)
                    RETURNING id
                    """,
                    (
                        numero,
                        _fecha_iso(pedido.get("fecha_entrega")) or None,
                        _hora_iso(pedido.get("hora_comprometida")) or None,
                        pedido.get("modalidad_horario") or "exacta",
                        pedido.get("fecha_pedido") or None,
                        pedido.get("cliente_nombre") or "",
                        pedido.get("cliente_ruc") or "",
                        pedido.get("cliente_codigo") or "",
                        pedido.get("contacto_nombre") or "",
                        pedido.get("contacto_telefono") or "",
                        pedido.get("direccion") or "",
                        pedido.get("distrito") or "",
                        pedido.get("referencia") or "",
                        id_importacion,
                        _json(pedido.get("datos_origen") or {}),
                        usuario or "",
                    ),
                )
                id_pedido = cur.fetchone()[0]
                _guardar_detalles(conn, id_pedido, pedido.get("detalles") or [])
                pedido["existente"] = True
                pedido["id_pedido_actual"] = id_pedido
                nuevos += 1

        resumen_final = {
            "pedidos": len(pedidos),
            "nuevos": nuevos,
            "actualizados": actualizados,
            "omitidos": omitidos,
            "sin_cambios": sin_cambios,
            "cambios": detalle_cambios,
        }
        cur.execute(
            """
            UPDATE despacho_importaciones SET
                pedidos_nuevos = %s,
                pedidos_actualizados = %s,
                pedidos_omitidos = %s,
                pedidos_sin_cambios = %s,
                estado = %s,
                resumen = %s::jsonb
            WHERE id = %s
            """,
            (
                nuevos, actualizados, omitidos, sin_cambios,
                "Completada", _json({**r, **resumen_final}), id_importacion,
            ),
        )
        if commit:
            conn.commit()
        return {
            "id_importacion": id_importacion,
            "nuevos": nuevos,
            "actualizados": actualizados,
            "omitidos": omitidos,
            "sin_cambios": sin_cambios,
            "cambios": detalle_cambios,
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def cancelar_pedido_sin_asignar(id_pedido, usuario=None, conn=None):
    """Cancela un pedido pendiente solo si no tiene móvil ni ruta activa."""
    from conexion import conectar_db, liberar_conexion

    try:
        idp = int(id_pedido)
    except Exception:
        raise ValueError("El pedido seleccionado no es válido.")
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT estado, id_vehiculo, numero_pedido, bloqueado
            FROM despacho_pedidos
            WHERE id = %s
            FOR UPDATE
            """,
            (idp,),
        )
        fila = cur.fetchone()
        if not fila:
            raise ValueError("El pedido ya no existe.")
        estado = str(fila[0] or "").strip()
        if estado == "Cancelado":
            return {
                "id_pedido": idp, "numero_pedido": fila[2],
                "estado": estado, "ya_cancelado": True,
            }
        if estado == "Entregado":
            raise ValueError("El pedido ya está entregado; no se puede cancelar.")
        if fila[1] is not None:
            raise ValueError(
                "El pedido tiene un móvil asignado. Primero quita la asignación "
                "antes de cancelarlo.")
        if bool(fila[3]):
            raise ValueError(
                "El pedido está bloqueado; desbloquéalo antes de cancelarlo.")
        cur.execute(
            """
            SELECT 1
            FROM despacho_ruta_paradas s
            JOIN despacho_rutas r ON r.id = s.id_ruta
            WHERE s.id_pedido = %s AND r.estado = 'Activa'
            LIMIT 1
            """,
            (idp,),
        )
        if cur.fetchone():
            raise ValueError(
                "El pedido está en una ruta activa. Primero quítalo de la ruta.")
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET estado = 'Cancelado', actualizado_en = NOW(),
                actualizado_por = %s
            WHERE id = %s
            """,
            (usuario or "", idp),
        )
        if propia:
            conn.commit()
        return {
            "id_pedido": idp, "numero_pedido": fila[2],
            "estado": "Cancelado", "ya_cancelado": False,
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def listar_fechas_entrega_pedidos(conn=None):
    """Devuelve las fechas de entrega distintas, ordenadas, para filtrar."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT DISTINCT fecha_entrega
            FROM despacho_pedidos
            WHERE fecha_entrega IS NOT NULL
            ORDER BY fecha_entrega
            """
        )
        fechas = []
        for fila in cur.fetchall():
            valor = fila[0]
            texto = (valor.isoformat()[:10] if hasattr(valor, "isoformat")
                     else str(valor or "")[:10])
            if texto and texto not in fechas:
                fechas.append(texto)
        return fechas
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def listar_pedidos(texto_busqueda="", limite=2000, conn=None,
                   id_vehiculo=None, tipo_unidad=None):
    """Lista los pedidos con el número de líneas/unidades y la móvil asignada."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        sql = """
            SELECT p.id, p.numero_pedido, p.fecha_entrega, p.hora_comprometida,
                   p.cliente_nombre, p.contacto_nombre, p.contacto_telefono,
                   p.distrito, p.direccion, p.estado,
                   COALESCE(d.lineas, 0), COALESCE(d.unidades, 0),
                   f.placa, f.marca, f.modelo, p.id_vehiculo,
                   vp.tipo_unidad, COALESCE(p.bultos, 0),
                   u.latitud, u.longitud,
                   rt.ruta_id, rt.ruta_bloque, rt.ruta_viaje, rt.ruta_orden,
                   u.estado, rt.ruta_salida, p.referencia,
                   u.direccion_completada
            FROM despacho_pedidos p
            LEFT JOIN (
                SELECT id_pedido, COUNT(*) AS lineas, SUM(cantidad) AS unidades
                FROM despacho_pedido_detalle
                GROUP BY id_pedido
            ) d ON d.id_pedido = p.id
            LEFT JOIN flota_vehiculos f ON f.id = p.id_vehiculo
            LEFT JOIN despacho_vehiculo_perfil vp ON vp.id_vehiculo = p.id_vehiculo
            LEFT JOIN despacho_ubicaciones u ON u.id_pedido = p.id
            LEFT JOIN LATERAL (
                SELECT r.id AS ruta_id, r.bloque AS ruta_bloque,
                       r.viaje_num AS ruta_viaje, s.orden AS ruta_orden,
                       r.salida AS ruta_salida
                FROM despacho_ruta_paradas s
                JOIN despacho_rutas r ON r.id = s.id_ruta
                WHERE s.id_pedido = p.id AND r.estado = 'Activa'
                ORDER BY r.id DESC
                LIMIT 1
            ) rt ON TRUE
            WHERE 1=1
        """
        params = []
        if texto_busqueda:
            sql += """
                AND (
                    p.numero_pedido ILIKE %s OR
                    COALESCE(p.cliente_nombre, '') ILIKE %s OR
                    COALESCE(p.direccion, '') ILIKE %s OR
                    COALESCE(u.direccion_completada, '') ILIKE %s OR
                    COALESCE(p.distrito, '') ILIKE %s OR
                    COALESCE(p.contacto_nombre, '') ILIKE %s OR
                    COALESCE(p.contacto_telefono, '') ILIKE %s OR
                    COALESCE(p.referencia, '') ILIKE %s
                )
            """
            patron = "%" + texto_busqueda + "%"
            params.extend([patron] * 8)
        if id_vehiculo is not None:
            try:
                filtro = int(id_vehiculo)
            except Exception:
                filtro = 0
            if filtro == 0:
                sql += " AND p.id_vehiculo IS NULL"
            else:
                sql += " AND p.id_vehiculo = %s"
                params.append(filtro)
        if tipo_unidad:
            sql += " AND vp.tipo_unidad = %s"
            params.append(str(tipo_unidad).strip().lower())
        sql += """
            ORDER BY p.fecha_entrega NULLS LAST, p.hora_comprometida NULLS LAST,
                     p.numero_pedido
            LIMIT %s
        """
        params.append(int(limite))
        cur.execute(sql, params)
        filas = cur.fetchall()
        return [
            {
                "id": r[0], "numero_pedido": r[1], "fecha_entrega": r[2],
                "hora_comprometida": r[3], "cliente_nombre": r[4],
                "contacto_nombre": r[5], "contacto_telefono": r[6],
                "distrito": r[7], "direccion": r[8], "estado": r[9],
                "lineas": r[10], "unidades": r[11],
                "placa": r[12], "marca": r[13], "modelo": r[14],
                "id_vehiculo": r[15], "tipo_unidad": r[16],
                "bultos": int(r[17] or 0),
                "latitud": r[18], "longitud": r[19],
                "ruta_id": r[20], "ruta_bloque": r[21] or "",
                "ruta_viaje": r[22], "ruta_orden": r[23],
                "ubicacion_estado": r[24] or "pendiente",
                "ruta_salida": r[25] or "",
                "referencia": r[26] or "",
                "direccion_completada": r[27] or "",
            }
            for r in filas
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def crear_pedido_manual(pedido, usuario=None, conn=None):
    """Crea un pedido desde el formulario manual, sin pasar por Excel."""
    from conexion import conectar_db, liberar_conexion

    datos = dict(pedido or {})
    numero = _texto(datos.get("numero_pedido"))
    if not numero:
        raise ValueError("Ingresa el número de pedido.")
    fecha_entrega = _fecha_iso(datos.get("fecha_entrega"))
    try:
        date.fromisoformat(fecha_entrega)
    except Exception:
        raise ValueError("La fecha de entrega no es válida (dd/mm/aaaa).")
    hora_comprometida = _hora_iso(datos.get("hora_comprometida"))
    try:
        time.fromisoformat(hora_comprometida)
    except Exception:
        raise ValueError("La hora de entrega no es válida (HH:MM).")
    direccion = _texto(datos.get("direccion"))
    distrito = _texto(datos.get("distrito"))
    if not direccion:
        raise ValueError("Ingresa la dirección de entrega.")
    if not distrito:
        raise ValueError("Ingresa el distrito.")
    try:
        bultos = int(str(datos.get("bultos") or 0).strip())
    except Exception:
        raise ValueError("Los bultos deben ser un número entero.")
    if bultos < 0:
        raise ValueError("Los bultos no pueden ser negativos.")
    try:
        prioridad = int(str(datos.get("prioridad") or 0).strip())
    except Exception:
        raise ValueError("La prioridad debe ser un número entero.")
    if prioridad < 0:
        raise ValueError("La prioridad no puede ser negativa.")
    modalidad = ("flexible" if "flex" in str(
        datos.get("modalidad_horario") or "").strip().lower() else "exacta")
    fecha_pedido = datos.get("fecha_pedido") or None
    if isinstance(fecha_pedido, date) and not isinstance(fecha_pedido, datetime):
        fecha_pedido = datetime.combine(fecha_pedido, time.min)
    elif isinstance(fecha_pedido, str):
        texto_fp = fecha_pedido.strip()
        if not texto_fp:
            fecha_pedido = None
        else:
            try:
                fecha_pedido = datetime.fromisoformat(texto_fp)
            except Exception:
                raise ValueError("La fecha del pedido no es válida.")
    detalles_in = list(datos.get("detalles") or [])
    if not detalles_in:
        raise ValueError("Agrega al menos un producto al pedido.")
    serie_general = _texto(datos.get("serie_numero"))
    detalles = []
    for i, item in enumerate(detalles_in, start=1):
        if not isinstance(item, dict):
            raise ValueError("El detalle de productos no es válido.")
        descripcion = _texto(item.get("descripcion_producto"))
        if not descripcion:
            raise ValueError("El producto de la línea %d no tiene descripción." % i)
        try:
            cantidad = float(str(item.get("cantidad") or "").replace(",", "."))
        except Exception:
            raise ValueError("Cantidad inválida en el producto '%s'." % descripcion)
        if cantidad <= 0:
            raise ValueError(
                "La cantidad del producto '%s' debe ser mayor que cero."
                % descripcion)
        detalles.append({
            "linea_origen": i,
            "item_docu": _texto(item.get("item_docu")) or str(i),
            "serie_numero": _texto(item.get("serie_numero")) or serie_general,
            "descripcion_producto": descripcion,
            "categoria": _texto(item.get("categoria")),
            "cantidad": cantidad,
            "datos_origen": {"origen": "manual"},
        })
    _asignar_hashes(detalles)
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT 1 FROM despacho_pedidos WHERE numero_pedido = %s", (numero,))
        if cur.fetchone():
            raise ValueError(
                "Ya existe un pedido con el número %s." % numero)
        datos_origen = {
            "origen": "manual", "serie_numero": serie_general,
            "registrado_por": usuario or "",
        }
        cur.execute(
            """
            INSERT INTO despacho_pedidos
                (numero_pedido, fecha_entrega, hora_comprometida,
                 modalidad_horario, fecha_pedido, cliente_nombre,
                 cliente_ruc, cliente_codigo, contacto_nombre,
                 contacto_telefono, direccion, distrito, referencia,
                 estado, bultos, prioridad, observaciones, datos_origen,
                 actualizado_por)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s,
                    %s, %s, 'Importado', %s, %s, %s, %s::jsonb, %s)
            RETURNING id
            """,
            (
                numero, fecha_entrega, hora_comprometida, modalidad,
                fecha_pedido,
                _texto(datos.get("cliente_nombre")) or None,
                _texto(datos.get("cliente_ruc")) or None,
                _texto(datos.get("cliente_codigo")) or None,
                _texto(datos.get("contacto_nombre")) or None,
                _texto(datos.get("contacto_telefono")) or None,
                direccion, distrito,
                _texto(datos.get("referencia")) or None,
                bultos, prioridad,
                _texto(datos.get("observaciones")) or None,
                _json(datos_origen), usuario or "",
            ),
        )
        id_pedido = cur.fetchone()[0]
        _guardar_detalles(conn, id_pedido, detalles)
        if propia:
            conn.commit()
        return {
            "id": int(id_pedido), "numero_pedido": numero,
            "estado": "Importado", "detalles": len(detalles),
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def cargar_pedido(id_pedido, conn=None):
    """Devuelve cabecera + detalle de un pedido o None."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return None
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id, numero_pedido, fecha_entrega, hora_comprometida,
                   modalidad_horario, fecha_pedido, cliente_nombre,
                   cliente_ruc, cliente_codigo, contacto_nombre,
                   contacto_telefono, direccion, distrito, referencia,
                   estado, id_vehiculo, bloqueado, prioridad, observaciones
            FROM despacho_pedidos WHERE id = %s
            """,
            (int(id_pedido),),
        )
        r = cur.fetchone()
        if not r:
            return None
        claves = ("id", "numero_pedido", "fecha_entrega", "hora_comprometida",
                  "modalidad_horario", "fecha_pedido", "cliente_nombre",
                  "cliente_ruc", "cliente_codigo", "contacto_nombre",
                  "contacto_telefono", "direccion", "distrito", "referencia",
                  "estado", "id_vehiculo", "bloqueado", "prioridad",
                  "observaciones")
        pedido = dict(zip(claves, r))
        cur.execute(
            """
            SELECT linea_origen, item_docu, serie_numero,
                   descripcion_producto, categoria, cantidad
            FROM despacho_pedido_detalle
            WHERE id_pedido = %s
            ORDER BY linea_origen NULLS LAST, id
            """,
            (int(id_pedido),),
        )
        pedido["detalles"] = [
            {
                "linea_origen": x[0], "item_docu": x[1], "serie_numero": x[2],
                "descripcion_producto": x[3], "categoria": x[4],
                "cantidad": x[5],
            }
            for x in cur.fetchall()
        ]
        cur.execute(
            """
            SELECT latitud, longitud, direccion_normalizada, distrito_detectado,
                   precision, estado, COALESCE(pin_manual, FALSE),
                   validado_por, validado_en, direccion_completada
            FROM despacho_ubicaciones
            WHERE id_pedido = %s
            """,
            (int(id_pedido),),
        )
        u = cur.fetchone()
        if u:
            pedido["ubicacion"] = {
                "latitud": u[0], "longitud": u[1],
                "direccion_normalizada": u[2] or "",
                "distrito_detectado": u[3] or "",
                "precision": u[4] or "",
                "estado": u[5] or "pendiente",
                "pin_manual": bool(u[6]),
                "validado_por": u[7] or "",
                "validado_en": u[8],
                "direccion_completada": u[9] or "",
            }
        else:
            pedido["ubicacion"] = {}
        return pedido
    except Exception:
        return None
    finally:
        if propia:
            liberar_conexion(conn)


def listar_pedidos_para_ruta(conn=None, ids_pedido=None):
    """Pedidos pendientes con su coordenada para planificar rutas.

    No modifica datos. Incluye las ubicaciones en estado 'revisar' (con sus
    coordenadas) para que la ventana de rutas pueda advertir que son
    aproximadas. Los pedidos entregados no se incluyen en la planificación.
    Sin ``ids_pedido`` devuelve los asignados; con ids permite planificar la
    selección antes de guardar la asignación (incluidos los sin móvil).
    """
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        sql = """
            SELECT p.id, p.numero_pedido, p.fecha_entrega, p.hora_comprometida,
                   COALESCE(p.modalidad_horario, 'exacta'), p.cliente_nombre,
                   p.distrito, p.direccion, p.estado, p.id_vehiculo,
                   f.placa, u.estado, u.latitud, u.longitud,
                   u.direccion_normalizada, u.precision,
                   COALESCE(u.pin_manual, FALSE), COALESCE(p.bultos, 0),
                   u.direccion_completada
            FROM despacho_pedidos p
            LEFT JOIN flota_vehiculos f ON f.id = p.id_vehiculo
            LEFT JOIN despacho_ubicaciones u ON u.id_pedido = p.id
            WHERE COALESCE(p.estado, '') <> 'Entregado'
        """
        params = []
        if ids_pedido:
            ids_limpios = []
            for x in ids_pedido:
                try:
                    ids_limpios.append(int(x))
                except Exception:
                    pass
            if ids_limpios:
                sql += " AND p.id = ANY(%s)"
                params.append(ids_limpios)
            else:
                return []
        else:
            sql += " AND p.id_vehiculo IS NOT NULL"
        sql += """
            ORDER BY p.fecha_entrega NULLS LAST, p.hora_comprometida NULLS LAST,
                     f.placa, p.numero_pedido
        """
        cur.execute(sql, params)
        return [
            {
                "id": r[0], "numero_pedido": r[1], "fecha_entrega": r[2],
                "hora_comprometida": r[3], "modalidad_horario": r[4],
                "cliente_nombre": r[5], "distrito": r[6], "direccion": r[7],
                "estado": r[8], "id_vehiculo": r[9], "placa": r[10],
                "ubicacion_estado": r[11] or "pendiente",
                "latitud": r[12], "longitud": r[13],
                "direccion_normalizada": r[14], "precision": r[15],
                "pin_manual": bool(r[16]),
                "bultos": int(r[17] or 0),
                "direccion_completada": r[18] or "",
            }
            for r in cur.fetchall()
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def listar_rutas_activas_para_recorrido(conn=None):
    """Devuelve las rutas activas con sus paradas en orden para Google Maps."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT r.id, r.fecha_entrega, r.id_vehiculo, f.placa, r.bloque,
                   r.viaje_num, r.salida, r.regreso, r.carga_min,
                   r.distancia_km
            FROM despacho_rutas r
            LEFT JOIN flota_vehiculos f ON f.id = r.id_vehiculo
            WHERE r.estado = 'Activa'
            ORDER BY r.fecha_entrega, COALESCE(f.placa, ''),
                     r.bloque, r.viaje_num, r.id
            """
        )
        filas = cur.fetchall()
        if not filas:
            return []
        rutas = []
        por_id = {}
        for r in filas:
            viaje_num = r[5]
            ruta = {
                "id": int(r[0]), "fecha_entrega": r[1],
                "id_vehiculo": r[2], "placa": r[3] or "",
                "bloque": r[4] or "",
                "viaje_num": viaje_num if viaje_num is not None else 1,
                "salida": r[6], "regreso": r[7],
                "carga_min": r[8], "distancia_km": r[9],
                "paradas": [],
            }
            rutas.append(ruta)
            por_id[ruta["id"]] = ruta
        cur.execute(
            """
            SELECT s.id_ruta, s.orden, p.id, p.numero_pedido, p.direccion,
                   u.latitud, u.longitud,
                   COALESCE(u.estado, 'pendiente'),
                   p.cliente_nombre, p.contacto_nombre, p.contacto_telefono,
                   p.hora_comprometida, p.referencia, COALESCE(p.bultos, 0),
                   p.distrito, s.llegada, s.fin_entrega, p.observaciones,
                   p.estado, u.direccion_completada
            FROM despacho_ruta_paradas s
            JOIN despacho_pedidos p ON p.id = s.id_pedido
            LEFT JOIN despacho_ubicaciones u ON u.id_pedido = s.id_pedido
            WHERE s.id_ruta = ANY(%s)
            ORDER BY s.id_ruta, s.orden
            """,
            (list(por_id.keys()),),
        )
        for s in cur.fetchall():
            ruta = por_id.get(int(s[0]))
            if ruta is None:
                continue
            ruta["paradas"].append({
                "orden": s[1], "id_pedido": int(s[2]),
                "numero_pedido": s[3],
                "direccion": s[19] or s[4] or "",
                "direccion_original": s[4] or "",
                "direccion_completada": s[19] or "",
                "latitud": s[5], "longitud": s[6],
                "ubicacion_estado": s[7] or "pendiente",
                "cliente_nombre": s[8] or "",
                "contacto_nombre": s[9] or "",
                "contacto_telefono": s[10] or "",
                "hora_comprometida": s[11],
                "referencia": s[12] or "",
                "bultos": int(s[13] or 0),
                "distrito": s[14] or "",
                "llegada": s[15],
                "fin_entrega": s[16],
                "observaciones": s[17] or "",
                "estado_pedido": s[18] or "",
                "detalles": [],
            })
        ids_pedidos = sorted({
            p["id_pedido"] for r in rutas for p in r["paradas"]
        })
        detalles_por_pedido = {}
        if ids_pedidos:
            cur.execute(
                """
                SELECT id_pedido, descripcion_producto, categoria, cantidad
                FROM despacho_pedido_detalle
                WHERE id_pedido = ANY(%s)
                ORDER BY id_pedido, linea_origen NULLS LAST, id
                """,
                (ids_pedidos,),
            )
            for d in cur.fetchall():
                detalles_por_pedido.setdefault(int(d[0]), []).append({
                    "descripcion_producto": d[1] or "",
                    "categoria": d[2] or "",
                    "cantidad": d[3],
                })
        for ruta in rutas:
            for parada in ruta["paradas"]:
                parada["detalles"] = detalles_por_pedido.get(
                    parada["id_pedido"], [])
        return rutas
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def listar_importaciones(limite=50, conn=None):
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
        SELECT i.id, i.archivo_nombre, i.usuario, i.fecha_carga,
               i.filas_detectadas, i.pedidos_detectados, i.pedidos_nuevos,
               i.pedidos_actualizados, i.pedidos_omitidos,
               i.pedidos_sin_cambios, i.estado,
               COALESCE(string_agg(
                   DISTINCT to_char(p.fecha_entrega, 'DD/MM/YYYY'),
                   ', ' ORDER BY to_char(p.fecha_entrega, 'DD/MM/YYYY')
               ), '') AS fechas_entrega
        FROM despacho_importaciones i
        LEFT JOIN despacho_pedidos p ON p.id_importacion = i.id
        GROUP BY i.id
        ORDER BY i.fecha_carga DESC, i.id DESC
        LIMIT %s
            """,
            (int(limite),),
        )
        return [
            {
                "id": r[0], "archivo": r[1], "usuario": r[2],
            "fecha": r[3], "filas": r[4], "pedidos": r[5],
            "nuevos": r[6], "actualizados": r[7], "omitidos": r[8],
            "sin_cambios": r[9], "estado": r[10],
            "fechas_entrega": r[11] or "",
        }
            for r in cur.fetchall()
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def listar_vehiculos_activos(conn=None):
    """Móviles operativas para el desplegable de asignación manual."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id, placa, marca, modelo, categoria, estado
            FROM flota_vehiculos
            WHERE estado = 'Operativo'
            ORDER BY placa
            """
        )
        return [
            {"id": r[0], "placa": r[1], "marca": r[2], "modelo": r[3],
             "categoria": r[4], "estado": r[5]}
            for r in cur.fetchall()
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


# =========================================================
# UNIDADES DE DESPACHO (Moto / Auto) Y ASIGNACIÓN MANUAL
# =========================================================
def tipo_sugerido(categoria):
    """Solo existen dos tipos de despacho: moto y auto.

    La categoría L3 de la flota es la motocicleta; M1/N1 corresponden a autos
    (incluidas camionetas/furgones). El usuario puede corregirlo en la ventana
    de configuración.
    """
    cat = (categoria or "").strip().upper()
    return "moto" if cat == "L3" else "auto"


def _conductor_subconsulta():
    return """
        COALESCE((
            SELECT c.nombres
            FROM choferes c
            WHERE c.estado = 'Activo'
              AND UPPER(TRIM(SPLIT_PART(COALESCE(c.movil_asignado, ''), '|', 1)))
                  = UPPER(TRIM(f.placa))
            ORDER BY c.id
            LIMIT 1
        ), '') AS conductor
    """


def listar_unidades_config(conn=None):
    """Todas las unidades operativas con su tipo y selección de despacho."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT f.id, f.placa, f.marca, f.modelo, f.categoria, f.estado,
                   COALESCE(
                       NULLIF(LOWER(TRIM(p.tipo_unidad)), ''),
                       CASE WHEN UPPER(TRIM(COALESCE(f.categoria, ''))) = 'L3'
                            THEN 'moto' ELSE 'auto' END
                   ) AS tipo_unidad,
                   COALESCE(p.disponible_despacho, FALSE) AS disponible_despacho,
                   COALESCE(p.capacidad_kg, 0) AS capacidad_kg,
                   COALESCE(p.capacidad_m3, 0) AS capacidad_m3,
                   COALESCE(p.max_pedidos_viaje, 0) AS max_pedidos_viaje,
            """
            + _conductor_subconsulta()
            + """
            FROM flota_vehiculos f
            LEFT JOIN despacho_vehiculo_perfil p ON p.id_vehiculo = f.id
            WHERE f.estado = 'Operativo'
            ORDER BY tipo_unidad, f.placa
            """
        )
        filas = cur.fetchall()
        return [
            {
                "id": r[0], "placa": r[1], "marca": r[2], "modelo": r[3],
                "categoria": r[4], "estado": r[5],
                "tipo_unidad": "moto" if str(r[6]).lower() == "moto" else "auto",
                "disponible_despacho": bool(r[7]),
                "capacidad_kg": float(r[8] or 0),
                "capacidad_m3": float(r[9] or 0),
                "max_pedidos_viaje": int(r[10] or 0),
                "conductor": r[11] or "",
            }
            for r in filas
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_config_unidades(unidades, conn=None):
    """Guarda qué unidades se usan para despacho y su tipo (moto/auto).

    No permite desactivar una unidad que todavía tiene pedidos asignados: así
    no se pierde una asignación hecha por el usuario.
    """
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")

    try:
        cur = conn.cursor()
        ids = [int(u["id"]) for u in unidades or []]
        if not ids:
            raise ValueError("No hay unidades para guardar.")
        cur.execute(
            """
            SELECT id, placa, estado FROM flota_vehiculos
            WHERE id = ANY(%s)
            """,
            (ids,),
        )
        activas = {r[0]: (r[1], r[2]) for r in cur.fetchall()}
        desactivadas = [int(u["id"]) for u in unidades
                        if not bool(u.get("disponible_despacho"))]
        if desactivadas:
            cur.execute(
                """
                SELECT id_vehiculo, COUNT(*)
                FROM despacho_pedidos
                WHERE id_vehiculo = ANY(%s)
                GROUP BY id_vehiculo
                """,
                (desactivadas,),
            )
            con_pedidos = {r[0]: r[1] for r in cur.fetchall()}
            if con_pedidos:
                detalles = []
                for id_v, n in con_pedidos.items():
                    placa = (activas.get(id_v) or ("", ""))[0]
                    detalles.append("%s (%d pedido(s))" % (placa or str(id_v), n))
                raise ValueError(
                    "No se puede quitar del despacho una unidad con pedidos "
                    "asignados. Primero reasigne o retire esos pedidos: "
                    + ", ".join(detalles))

        for u in unidades:
            id_v = int(u["id"])
            if id_v not in activas:
                raise ValueError("Unidad inexistente: %s" % id_v)
            if activas[id_v][1] != "Operativo":
                raise ValueError("La unidad %s no está operativa." % activas[id_v][0])
            tipo = "moto" if str(u.get("tipo_unidad") or "").strip().lower() == "moto" else "auto"
            disponible = bool(u.get("disponible_despacho"))
            try:
                max_pedidos = int(u.get("max_pedidos_viaje") or 0)
            except Exception:
                max_pedidos = 0
            if max_pedidos < 0 or max_pedidos > 100:
                raise ValueError(
                    "El máximo de pedidos por viaje debe estar entre 0 y 100.")
            cur.execute(
                """
                INSERT INTO despacho_vehiculo_perfil
                    (id_vehiculo, tipo_unidad, disponible_despacho,
                     max_pedidos_viaje, actualizado_en)
                VALUES (%s, %s, %s, %s, NOW())
                ON CONFLICT (id_vehiculo) DO UPDATE SET
                    tipo_unidad = EXCLUDED.tipo_unidad,
                    disponible_despacho = EXCLUDED.disponible_despacho,
                    max_pedidos_viaje = EXCLUDED.max_pedidos_viaje,
                    actualizado_en = NOW()
                """,
                (id_v, tipo, disponible, max_pedidos),
            )
        if propia:
            conn.commit()
        return len(unidades)
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def listar_exclusiones_autoasignacion(fecha, conn=None):
    """Unidades excluidas de Autoasignar para una fecha de entrega."""
    from conexion import conectar_db, liberar_conexion

    try:
        fecha_txt = str(fecha or "")[:10]
        datetime.strptime(fecha_txt, "%Y-%m-%d")
    except Exception:
        return []
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id_vehiculo
            FROM despacho_exclusiones_autoasignacion
            WHERE fecha_entrega = %s
            ORDER BY id_vehiculo
            """,
            (fecha_txt,),
        )
        return [int(r[0]) for r in cur.fetchall()]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_exclusiones_autoasignacion(fecha, ids_vehiculos, usuario=None, conn=None):
    """Reemplaza las unidades excluidas de Autoasignar para una fecha."""
    from conexion import conectar_db, liberar_conexion

    try:
        fecha_txt = str(fecha or "")[:10]
        fecha_obj = datetime.strptime(fecha_txt, "%Y-%m-%d").date()
    except Exception:
        raise ValueError("La fecha de exclusión no es válida.")
    ids = []
    for x in ids_vehiculos or []:
        try:
            valor = int(x)
        except Exception:
            continue
        if valor not in ids:
            ids.append(valor)
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            "DELETE FROM despacho_exclusiones_autoasignacion "
            "WHERE fecha_entrega = %s",
            (fecha_obj,),
        )
        for id_v in ids:
            cur.execute(
                """
                INSERT INTO despacho_exclusiones_autoasignacion
                    (fecha_entrega, id_vehiculo, creado_por, actualizado_en)
                VALUES (%s, %s, %s, NOW())
                ON CONFLICT (fecha_entrega, id_vehiculo) DO UPDATE SET
                    actualizado_en = NOW()
                """,
                (fecha_obj, id_v, usuario or ""),
            )
        if propia:
            conn.commit()
        return len(ids)
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def listar_moviles_despacho(conn=None, fecha=None):
    """Unidades activas y seleccionadas para despacho, para los desplegables."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        fecha_txt = str(fecha or "")[:10] if fecha is not None else ""
        sql = (
            """
            SELECT f.id, f.placa, f.marca, f.modelo,
                   COALESCE(
                       NULLIF(LOWER(TRIM(p.tipo_unidad)), ''),
                       CASE WHEN UPPER(TRIM(COALESCE(f.categoria, ''))) = 'L3'
                            THEN 'moto' ELSE 'auto' END
                   ) AS tipo_unidad,
            """
            + _conductor_subconsulta()
            + """
                   , COALESCE(p.max_pedidos_viaje, 0) AS max_pedidos_viaje
            FROM flota_vehiculos f
            JOIN despacho_vehiculo_perfil p ON p.id_vehiculo = f.id
            WHERE f.estado = 'Operativo'
              AND p.disponible_despacho = TRUE
            """
        )
        params = []
        if fecha_txt:
            sql += """
              AND NOT EXISTS (
                  SELECT 1
                  FROM despacho_exclusiones_autoasignacion e
                  WHERE e.fecha_entrega = %s
                    AND e.id_vehiculo = f.id
              )
            """
            params.append(fecha_txt)
        sql += " ORDER BY tipo_unidad, f.placa"
        cur.execute(sql, params)
        return [
            {
                "id": r[0], "placa": r[1], "marca": r[2], "modelo": r[3],
                "tipo_unidad": "moto" if str(r[4]).lower() == "moto" else "auto",
                "conductor": r[5] or "",
                "max_pedidos_viaje": int(r[6] or 0),
            }
            for r in cur.fetchall()
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def asignar_vehiculo_a_pedidos(ids_pedido, id_vehiculo, usuario=None, conn=None):
    """Asigna (o retira, con id_vehiculo=None) una móvil a uno o varios pedidos.

    La asignación es manual. No cambia el estado de entrega ni el contenido del
    pedido. Si se indica una móvil, debe estar activa y habilitada para despacho.
    """
    from conexion import conectar_db, liberar_conexion

    ids = []
    for x in ids_pedido or []:
        try:
            ids.append(int(x))
        except Exception:
            continue
    if not ids:
        raise ValueError("No hay pedidos seleccionados.")

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        if id_vehiculo is not None:
            id_v = int(id_vehiculo)
            cur.execute(
                """
                SELECT f.placa
                FROM flota_vehiculos f
                JOIN despacho_vehiculo_perfil p ON p.id_vehiculo = f.id
                WHERE f.id = %s AND f.estado = 'Operativo'
                  AND p.disponible_despacho = TRUE
                """,
                (id_v,),
            )
            fila = cur.fetchone()
            if not fila:
                raise ValueError(
                    "La móvil seleccionada no está activa o no está habilitada para despacho.")
        else:
            id_v = None
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET id_vehiculo = %s,
                actualizado_en = NOW(),
                actualizado_por = %s
            WHERE id = ANY(%s)
            """,
            (id_v, usuario or "", ids),
        )
        afectados = cur.rowcount or 0
        # Si un pedido cambia de móvil (o se desasigna), ya no puede seguir
        # apareciendo en la ruta anterior. La ruta se volverá a generar al
        # asignar desde la ventana de rutas.
        _quitar_pedidos_de_rutas(cur, ids)
        if propia:
            conn.commit()
        return afectados
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def _quitar_pedidos_de_rutas(cursor, ids):
    """Saca los pedidos de rutas activas y borra rutas que queden vacías."""
    ids = [int(x) for x in ids]
    if not ids:
        return
    cursor.execute(
        "DELETE FROM despacho_ruta_paradas WHERE id_pedido = ANY(%s)", (ids,))
    cursor.execute(
        """
        DELETE FROM despacho_rutas r
        WHERE NOT EXISTS (
            SELECT 1 FROM despacho_ruta_paradas p WHERE p.id_ruta = r.id
        )
        """
    )


def guardar_asignacion_con_ruta(ids_pedido, id_vehiculo, bultos_por_pedido,
                                ruta, usuario=None, conn=None):
    """Asigna móvil y bultos y guarda, en una sola transacción, la ruta nueva.

    La ruta debe haber sido calculada solo para estos pedidos. Si algo falla
    no queda ni asignación ni bultos ni ruta. No envía notificaciones: la API
    de la app lee estas tablas en el siguiente refresco.
    """
    from conexion import conectar_db, liberar_conexion

    ids = []
    for x in ids_pedido or []:
        try:
            ids.append(int(x))
        except Exception:
            pass
    if not ids:
        raise ValueError("No hay pedidos seleccionados.")
    if id_vehiculo is None:
        raise ValueError("Seleccione una móvil para asignar.")
    if not ruta or not (ruta.get("paradas") or []):
        raise ValueError("La ruta calculada está vacía.")
    bultos = {}
    for k, v in (bultos_por_pedido or {}).items():
        n = int(v)
        if n < 0:
            raise ValueError("La cantidad de bultos no puede ser negativa.")
        bultos[int(k)] = n

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        id_v = int(id_vehiculo)
        cur.execute(
            """
            SELECT f.placa
            FROM flota_vehiculos f
            JOIN despacho_vehiculo_perfil p ON p.id_vehiculo = f.id
            WHERE f.id = %s AND f.estado = 'Operativo'
              AND p.disponible_despacho = TRUE
            """,
            (id_v,),
        )
        if not cur.fetchone():
            raise ValueError(
                "La móvil seleccionada no está activa o no está habilitada para despacho.")
        cur.execute(
            """
            SELECT id, numero_pedido, estado, fecha_entrega, COALESCE(bultos, 0)
            FROM despacho_pedidos WHERE id = ANY(%s)
            """,
            (ids,),
        )
        filas = cur.fetchall()
        if len(filas) != len(ids):
            raise ValueError("No se encontraron todos los pedidos seleccionados.")
        numero_a_id = {}
        fechas = set()
        for r in filas:
            estado = str(r[2] or "")
            if estado in ("Entregado", "Cancelado", "Reprogramado", "Entrega fallida"):
                raise ValueError(
                    "El pedido %s está en estado %s y no se puede planificar."
                    % (r[1], estado))
            if r[3] is not None:
                fechas.add(r[3])
            numero_a_id[str(r[1])] = int(r[0])
        if len(fechas) > 1:
            raise ValueError(
                "Los pedidos seleccionados tienen fechas de entrega distintas. "
                "Seleccione pedidos de una misma fecha.")
        for i in ids:
            if i not in bultos:
                raise ValueError(
                    "Falta la cantidad de bultos de uno de los pedidos seleccionados.")

        paradas = list(ruta.get("paradas") or [])
        vistos = set()
        for p in paradas:
            clave = str(p.get("numero_pedido"))
            if clave not in numero_a_id:
                raise ValueError(
                    "La ruta incluye el pedido %s, que no está entre los seleccionados."
                    % clave)
            if numero_a_id[clave] in vistos:
                raise ValueError("La ruta repite un pedido.")
            vistos.add(numero_a_id[clave])
        if vistos != set(ids):
            raise ValueError(
                "La ruta no contiene exactamente los pedidos seleccionados.")

        _quitar_pedidos_de_rutas(cur, ids)
        for i in ids:
            cur.execute(
                """
                UPDATE despacho_pedidos
                SET id_vehiculo = %s, bultos = %s,
                    actualizado_en = NOW(), actualizado_por = %s
                WHERE id = %s
                """,
                (id_v, int(bultos[i]), usuario or "", i),
            )
        carga_seg = int(ruta.get("carga_seg") or
                        int(ruta.get("carga_min") or 0) * 60)
        excede = carga_seg > 120 * 60
        cur.execute(
            """
            INSERT INTO despacho_rutas
                (id_vehiculo, fecha_entrega, salida, regreso, duracion_min,
                 distancia_km, carga_min, excede_2h, bloque, viaje_num, modo_horario,
                 jornada_inicio, jornada_fin, creado_por)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
            RETURNING id
            """,
            (
                id_v,
                ruta.get("fecha") or (next(iter(fechas)) if fechas else None),
                ruta.get("salida") or None,
                ruta.get("regreso") or None,
                int(ruta.get("duracion_min") or 0),
                float(ruta.get("distancia_km") or 0),
                int(ruta.get("carga_min") or 0),
                excede,
                ruta.get("bloque") or None,
                (int(ruta.get("viaje_num"))
                 if ruta.get("viaje_num") is not None else None),
                ruta.get("modo_horario") or "flexible",
                ruta.get("jornada_inicio") or None,
                ruta.get("jornada_fin") or None,
                usuario or "",
            ),
        )
        id_ruta = int(cur.fetchone()[0])
        for p in paradas:
            id_pedido = numero_a_id[str(p.get("numero_pedido"))]
            cur.execute(
                """
                INSERT INTO despacho_ruta_paradas
                    (id_ruta, id_pedido, orden, hora_cita, llegada,
                     inicio_entrega, fin_entrega, viaje_min, espera_min,
                     distancia_km)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    id_ruta, id_pedido, int(p.get("orden") or 0),
                    p.get("hora_cita") or None,
                    p.get("llegada") or None,
                    p.get("inicio_entrega") or None,
                    p.get("fin_entrega") or None,
                    int(p.get("viaje_min") or 0),
                    int(p.get("espera_min") or 0),
                    float(p.get("distancia_km") or 0),
                ),
            )
        if propia:
            conn.commit()
        return {
            "id_ruta": id_ruta,
            "asignados": len(ids),
            "excede_2h": excede,
            "carga_min": int(ruta.get("carga_min") or 0),
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def reemplazar_ruta_por_pedido_quitado(id_pedido_quitado, ids_restantes,
                                        id_vehiculo, bultos_por_pedido,
                                        ruta_nueva, usuario=None, conn=None):
    """Saca un pedido de una ruta activa y guarda la ruta recalculada restante.

    El pedido quitado no se cancela: queda sin móvil asignado. La operación
    usa una sola transacción para que no queden rutas viejas o asignaciones a
    medias si falla el guardado.
    """
    from conexion import conectar_db, liberar_conexion

    try:
        quitado = int(id_pedido_quitado)
    except Exception:
        raise ValueError("Pedido a quitar inválido.")
    restantes = []
    for x in ids_restantes or []:
        try:
            valor = int(x)
        except Exception:
            continue
        if valor != quitado and valor not in restantes:
            restantes.append(valor)
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        _quitar_pedidos_de_rutas(cur, [quitado])
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET id_vehiculo = NULL, actualizado_en = NOW(),
                actualizado_por = %s
            WHERE id = %s
            """,
            (usuario or "", quitado),
        )
        if restantes:
            guardar_asignacion_con_ruta(
                restantes, int(id_vehiculo), bultos_por_pedido or {},
                ruta_nueva, usuario=usuario or "", conn=conn)
        if propia:
            conn.commit()
        return {
            "pedido_quitado": quitado,
            "paradas_restantes": len(restantes),
            "ruta_eliminada": not restantes,
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def actualizar_ruta_con_plan(id_ruta, plan, usuario=None, conn=None):
    """Reemplaza horarios/paradas de una ruta activa sin cambiar su ID."""
    from conexion import conectar_db, liberar_conexion

    try:
        ruta_id = int(id_ruta)
    except Exception:
        raise ValueError("La ruta a recalcular no es válida.")
    paradas = list((plan or {}).get("paradas") or [])
    if not paradas:
        raise ValueError("El plan recalculado no tiene paradas.")
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT estado, id_vehiculo, bloque, viaje_num "
            "FROM despacho_rutas WHERE id = %s",
            (ruta_id,),
        )
        fila = cur.fetchone()
        if not fila:
            raise ValueError("La ruta ya no existe.")
        if str(fila[0] or "") != "Activa":
            raise ValueError("La ruta ya no está activa.")
        cur.execute(
            """
            SELECT s.id_pedido, p.numero_pedido
            FROM despacho_ruta_paradas s
            JOIN despacho_pedidos p ON p.id = s.id_pedido
            WHERE s.id_ruta = %s
            """,
            (ruta_id,),
        )
        numero_a_id = {}
        for id_pedido, numero in cur.fetchall():
            numero_a_id[str(numero)] = int(id_pedido)
        numeros_plan = [str(p.get("numero_pedido")) for p in paradas]
        if len(set(numeros_plan)) != len(numeros_plan):
            raise ValueError("El plan recalculado repite un pedido.")
        if set(numeros_plan) != set(numero_a_id):
            raise ValueError(
                "La ruta cambió mientras se recalculaba. "
                "Actualiza y vuelve a intentarlo.")
        carga_seg = int(plan.get("carga_seg") or
                        int(plan.get("carga_min") or 0) * 60)
        cur.execute(
            """
            UPDATE despacho_rutas
            SET salida = %s, regreso = %s, duracion_min = %s,
                distancia_km = %s, carga_min = %s, excede_2h = %s,
                modo_horario = %s, jornada_inicio = %s, jornada_fin = %s
            WHERE id = %s
            """,
            (
                plan.get("salida") or None,
                plan.get("regreso") or None,
                int(plan.get("duracion_min") or 0),
                float(plan.get("distancia_km") or 0),
                int(plan.get("carga_min") or 0),
                carga_seg > 120 * 60,
                plan.get("modo_horario") or "flexible",
                plan.get("jornada_inicio") or None,
                plan.get("jornada_fin") or None,
                ruta_id,
            ),
        )
        cur.execute(
            "DELETE FROM despacho_ruta_paradas WHERE id_ruta = %s", (ruta_id,))
        for p in paradas:
            id_pedido = numero_a_id[str(p.get("numero_pedido"))]
            cur.execute(
                """
                INSERT INTO despacho_ruta_paradas
                    (id_ruta, id_pedido, orden, hora_cita, llegada,
                     inicio_entrega, fin_entrega, viaje_min, espera_min,
                     distancia_km)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """,
                (
                    ruta_id, id_pedido, int(p.get("orden") or 0),
                    p.get("hora_cita") or None, p.get("llegada") or None,
                    p.get("inicio_entrega") or None,
                    p.get("fin_entrega") or None,
                    int(p.get("viaje_min") or 0),
                    int(p.get("espera_min") or 0),
                    float(p.get("distancia_km") or 0),
                ),
            )
        if propia:
            conn.commit()
        return {
            "id_ruta": ruta_id, "paradas": len(paradas),
            "salida": plan.get("salida") or "",
            "regreso": plan.get("regreso") or "",
            "carga_min": int(plan.get("carga_min") or 0),
            "distancia_km": float(plan.get("distancia_km") or 0),
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def actualizar_bultos_pedido(id_pedido, bultos, usuario=None, conn=None):
    """Guarda la cantidad de bultos de un pedido desde la tabla principal."""
    from conexion import conectar_db, liberar_conexion

    try:
        n = int(bultos)
    except Exception:
        raise ValueError("La cantidad de bultos debe ser un número entero.")
    if n < 0:
        raise ValueError("La cantidad de bultos no puede ser negativa.")
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return 0
    try:
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET bultos = %s, actualizado_en = NOW(), actualizado_por = %s
            WHERE id = %s
            """,
            (n, usuario or "", int(id_pedido)),
        )
        afectados = cur.rowcount or 0
        if propia:
            conn.commit()
        return afectados
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def mover_pedido_a_fecha(id_pedido, nueva_fecha, usuario=None, conn=None):
    """Pasa un pedido de un día anterior a la fecha indicada.

    Lo deja sin móvil, sin ruta activa y en estado Importado, conservando
    los bultos. El llamador debe quitar primero el pedido de su ruta si la
    tiene; aquí se rechaza si todavía queda alguna parada activa.
    """
    from conexion import conectar_db, liberar_conexion

    try:
        idp = int(id_pedido)
    except Exception:
        raise ValueError("El pedido seleccionado no es válido.")
    if isinstance(nueva_fecha, datetime):
        nueva = nueva_fecha.date()
    elif isinstance(nueva_fecha, date):
        nueva = nueva_fecha
    else:
        try:
            nueva = date.fromisoformat(str(nueva_fecha or "").strip()[:10])
        except Exception:
            raise ValueError("La fecha de destino no es válida.")
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT numero_pedido, fecha_entrega, estado, id_vehiculo,
                   COALESCE(bultos, 0)
            FROM despacho_pedidos
            WHERE id = %s
            FOR UPDATE
            """,
            (idp,),
        )
        fila = cur.fetchone()
        if not fila:
            raise ValueError("El pedido ya no existe.")
        numero, fecha_actual, estado_actual, id_vehiculo, bultos = fila
        estado_actual = str(estado_actual or "").strip()
        if estado_actual in ("Entregado", "Cancelado"):
            raise ValueError(
                "El pedido está en estado %s y no se puede pasar a hoy."
                % estado_actual)
        if isinstance(fecha_actual, datetime):
            fecha_actual = fecha_actual.date()
        if fecha_actual is None:
            raise ValueError("El pedido no tiene fecha de entrega.")
        if fecha_actual >= nueva:
            raise ValueError(
                "Solo se puede pasar a una fecha posterior; el pedido es del "
                "%s." % fecha_actual.strftime("%d/%m/%Y"))
        cur.execute(
            """
            SELECT r.id
            FROM despacho_ruta_paradas s
            JOIN despacho_rutas r ON r.id = s.id_ruta
            WHERE s.id_pedido = %s AND r.estado = 'Activa'
            LIMIT 1
            """,
            (idp,),
        )
        if cur.fetchone():
            raise ValueError(
                "El pedido sigue en una ruta activa. Primero quítalo de la "
                "ruta y vuelve a intentar.")
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET fecha_entrega = %s, id_vehiculo = NULL,
                estado = 'Importado', actualizado_en = NOW(),
                actualizado_por = %s
            WHERE id = %s
            """,
            (nueva, usuario or "", idp),
        )
        if propia:
            conn.commit()
        return {
            "id_pedido": idp,
            "numero_pedido": numero,
            "fecha_anterior": fecha_actual.isoformat(),
            "fecha_nueva": nueva.isoformat(),
            "estado_anterior": estado_actual,
            "estado": "Importado",
            "id_vehiculo_anterior": id_vehiculo,
            "bultos": int(bultos or 0),
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def actualizar_bultos_varios(bultos_por_id, usuario=None, conn=None):
    """Guarda en una sola transacción los bultos cargados después de autoasignar."""
    from conexion import conectar_db, liberar_conexion

    if not bultos_por_id:
        return 0
    datos = []
    for idp, cant in bultos_por_id.items():
        try:
            n = int(cant)
            clave = int(idp)
        except Exception:
            raise ValueError("Cantidad o pedido inválido en los bultos.")
        if n < 0:
            raise ValueError("La cantidad de bultos no puede ser negativa.")
        datos.append((n, usuario or "", clave))
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return 0
    try:
        cur = conn.cursor()
        cur.executemany(
            """
            UPDATE despacho_pedidos
            SET bultos = %s, actualizado_en = NOW(), actualizado_por = %s
            WHERE id = %s
            """,
            datos,
        )
        afectados = cur.rowcount or 0
        if propia:
            conn.commit()
        return afectados
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_asignacion_automatica(fecha, viajes, usuario=None, conn=None):
    """Reemplaza la asignación pendiente de una fecha por una propuesta automática.

    ``viajes`` es la lista que devuelve el planificador automático. Cada viaje
    trae id_vehiculo, paradas, salida/regreso y tiempos. Se ejecuta todo en una
    sola transacción: o queda completa la nueva distribución o no cambia nada.
    """
    from conexion import conectar_db, liberar_conexion

    if not viajes:
        raise ValueError("La asignación automática no generó viajes.")
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id, numero_pedido, COALESCE(bultos, 0), estado
            FROM despacho_pedidos
            WHERE fecha_entrega = %s
              AND COALESCE(estado, '') NOT IN
                  ('Entregado', 'Cancelado', 'Reprogramado',
                   'Entrega fallida', 'En ruta')
            FOR UPDATE
            """,
            (fecha,),
        )
        filas = cur.fetchall()
        if not filas:
            raise ValueError("No hay pedidos pendientes para esa fecha.")
        pendientes = {int(r[0]): r for r in filas}
        numero_a_id = {str(r[1]): int(r[0]) for r in filas}
        # Validar que la propuesta use solo pedidos de esta fecha y no repita.
        vistos = set()
        for v in viajes:
            if not v.get("id_vehiculo"):
                raise ValueError("Un viaje no tiene móvil asignado.")
            for p in v.get("paradas") or []:
                clave = str(p.get("numero_pedido"))
                if clave not in numero_a_id:
                    raise ValueError(
                        "La propuesta incluye un pedido que no pertenece a la fecha: %s"
                        % clave)
                idp = numero_a_id[clave]
                if idp in vistos:
                    raise ValueError("La propuesta repite el pedido %s." % clave)
                vistos.add(idp)

        _quitar_pedidos_de_rutas(cur, list(pendientes.keys()))
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET id_vehiculo = NULL, actualizado_en = NOW(), actualizado_por = %s
            WHERE id = ANY(%s)
            """,
            (usuario or "", list(pendientes.keys())),
        )

        for v in viajes:
            ids = []
            for p in v.get("paradas") or []:
                ids.append(numero_a_id[str(p.get("numero_pedido"))])
            bultos_por_pedido = {
                i: int(pendientes[i][2] or 0) for i in ids
            }
            guardar_asignacion_con_ruta(
                ids, int(v["id_vehiculo"]), bultos_por_pedido, v,
                usuario=usuario or "", conn=conn)
        activar_orden_ruta_auto(
            fecha, usuario=usuario, conn=conn)
        if propia:
            conn.commit()
        return {
            "pedidos_pendientes": len(pendientes),
            "asignados": len(vistos),
            "viajes": len(viajes),
            "pendientes_sin_ruta": len(pendientes) - len(vistos),
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def _config_despacho_actual(cur):
    cur.execute("SELECT datos FROM despacho_configuracion WHERE id = 1 FOR UPDATE")
    fila = cur.fetchone()
    datos = fila[0] if fila else {}
    if isinstance(datos, dict):
        return dict(datos)
    try:
        return dict(json.loads(datos or "{}"))
    except Exception:
        return {}


def activar_orden_ruta_auto(fecha, usuario=None, conn=None):
    """Mantiene la tabla ordenada por ruta hasta terminar la fecha asignada."""
    from conexion import conectar_db, liberar_conexion

    if isinstance(fecha, datetime):
        fdia = fecha.date()
    elif isinstance(fecha, date):
        fdia = fecha
    else:
        try:
            fdia = datetime.strptime(str(fecha)[:10], "%Y-%m-%d").date()
        except Exception:
            raise ValueError("Fecha inválida para el orden por autoasignación.")
    expira = datetime.combine(
        fdia + timedelta(days=1), time.min) - timedelta(seconds=1)
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return
    try:
        cur = conn.cursor()
        cfg = _config_despacho_actual(cur)
        fechas = cfg.get("orden_ruta_auto")
        if not isinstance(fechas, dict):
            fechas = {}
        fechas[fdia.isoformat()] = expira.isoformat(timespec="seconds")
        cfg["orden_ruta_auto"] = fechas
        cur.execute(
            """
            INSERT INTO despacho_configuracion
                (id, datos, actualizado_en, actualizado_por)
            VALUES (1, %s::jsonb, NOW(), %s)
            ON CONFLICT (id) DO UPDATE SET
                datos = EXCLUDED.datos,
                actualizado_en = NOW(),
                actualizado_por = EXCLUDED.actualizado_por
            """,
            (json.dumps(cfg, ensure_ascii=False, default=str), usuario or ""),
        )
        if propia:
            conn.commit()
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def obtener_fechas_orden_ruta_auto(ahora=None, conn=None):
    """Devuelve las fechas cuya vista por autoasignación sigue vigente."""
    from conexion import conectar_db, liberar_conexion

    if ahora is None:
        ahora = datetime.now()
    if isinstance(ahora, datetime) and ahora.tzinfo is not None:
        ahora = ahora.replace(tzinfo=None)
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return set()
    try:
        cur = conn.cursor()
        cur.execute("SELECT datos FROM despacho_configuracion WHERE id = 1")
        fila = cur.fetchone()
        cfg = fila[0] if fila else {}
        if not isinstance(cfg, dict):
            cfg = json.loads(cfg or "{}")
        fechas = cfg.get("orden_ruta_auto") or {}
        activas = set()
        for f, hasta in fechas.items():
            try:
                if datetime.fromisoformat(str(hasta).replace("Z", "")) >= ahora:
                    activas.add(str(f))
            except Exception:
                pass
        return activas
    except Exception:
        return set()
    finally:
        if propia:
            liberar_conexion(conn)


def limpiar_datos_despacho(usuario=None, conn=None):
    """Respalda y borra los datos operativos del módulo, sin tocar configuración.

    Conserva tienda/puntos de partida, perfiles de unidades y configuración.
    """
    from pathlib import Path
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    tablas_operativas = (
        "despacho_ruta_paradas", "despacho_rutas", "despacho_eventos",
        "despacho_posiciones", "despacho_pedido_detalle", "despacho_pedidos",
        "despacho_ubicaciones", "despacho_importaciones", "despacho_cambios",
        "despacho_geocache",
    )
    try:
        cur = conn.cursor()
        respaldo = {}
        conteos = {}
        for tabla in TABLAS_NUEVAS:
            try:
                cur.execute("SELECT * FROM %s" % tabla)
                filas = cur.fetchall()
                columnas = [d[0] for d in (cur.description or [])]
                respaldo[tabla] = [dict(zip(columnas, f)) for f in filas]
                conteos[tabla] = len(filas)
            except Exception:
                conn.rollback()
                cur = conn.cursor()
        try:
            import app_paths
            base = Path(app_paths.BASE_DIR) / "respaldos"
            if not base.exists():
                base = Path(app_paths.DATA_DIR) / "respaldos"
        except Exception:
            base = Path.cwd() / "respaldos"
        base.mkdir(parents=True, exist_ok=True)
        nombre = "despacho_operativo_%s.json" % datetime.now().strftime(
            "%Y%m%d_%H%M%S")
        ruta = base / nombre
        with open(ruta, "w", encoding="utf-8") as fh:
            json.dump({
                "generado_en": datetime.now().isoformat(timespec="seconds"),
                "usuario": usuario or "",
                "tablas": respaldo,
            }, fh, ensure_ascii=False, default=str, indent=1)
        for tabla in tablas_operativas:
            cur.execute("DELETE FROM %s" % tabla)
        cfg_actual = _config_despacho_actual(cur)
        if isinstance(cfg_actual.get("orden_ruta_auto"), dict):
            cfg_actual.pop("orden_ruta_auto", None)
            cur.execute(
                """
                UPDATE despacho_configuracion
                SET datos = %s::jsonb, actualizado_en = NOW(),
                    actualizado_por = %s
                WHERE id = 1
                """,
                (json.dumps(cfg_actual, ensure_ascii=False, default=str),
                 usuario or ""),
            )
        if propia:
            conn.commit()
        return {
            "respaldo": str(ruta),
            "eliminados": {t: conteos.get(t, 0) for t in tablas_operativas},
            "conservados": [
                "despacho_puntos_partida", "despacho_vehiculo_perfil",
                "despacho_configuracion", "despacho_exclusiones_autoasignacion",
            ],
        }
    except Exception:
        conn.rollback()
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def contar_pedidos_por_movil(conn=None):
    """Cuenta pedidos asignados por unidad de despacho y los sin asignar."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return {"unidades": [], "sin_asignar": 0}
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT f.id, f.placa, f.marca, f.modelo,
                   COALESCE(
                       NULLIF(LOWER(TRIM(p.tipo_unidad)), ''),
                       CASE WHEN UPPER(TRIM(COALESCE(f.categoria, ''))) = 'L3'
                            THEN 'moto' ELSE 'auto' END
                   ) AS tipo_unidad,
                   COUNT(pe.id) AS pedidos
            FROM flota_vehiculos f
            JOIN despacho_vehiculo_perfil p ON p.id_vehiculo = f.id
            LEFT JOIN despacho_pedidos pe ON pe.id_vehiculo = f.id
            WHERE f.estado = 'Operativo'
              AND p.disponible_despacho = TRUE
            GROUP BY f.id, f.placa, f.marca, f.modelo, p.tipo_unidad, f.categoria
            ORDER BY tipo_unidad, f.placa
            """
        )
        unidades = [
            {
                "id": r[0], "placa": r[1], "marca": r[2], "modelo": r[3],
                "tipo_unidad": "moto" if str(r[4]).lower() == "moto" else "auto",
                "pedidos": int(r[5] or 0),
            }
            for r in cur.fetchall()
        ]
        cur.execute("SELECT COUNT(*) FROM despacho_pedidos WHERE id_vehiculo IS NULL")
        sin_asignar = int(cur.fetchone()[0] or 0)
        return {"unidades": unidades, "sin_asignar": sin_asignar}
    except Exception:
        return {"unidades": [], "sin_asignar": 0}
    finally:
        if propia:
            liberar_conexion(conn)


def eliminar_importacion(id_importacion, conn=None):
    """Elimina una importación completa y los pedidos creados por ella.

    Por seguridad:
    - no elimina una importación que haya actualizado pedidos existentes;
    - no elimina pedidos que ya estén en una planificación;
    - no elimina pedidos con estado posterior a la asignación inicial;
    - no borra el archivo Excel original de la PC.
    Devuelve un dict con lo eliminado.
    """
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT archivo_nombre, pedidos_nuevos, pedidos_actualizados
            FROM despacho_importaciones WHERE id = %s
            """,
            (int(id_importacion),),
        )
        fila = cur.fetchone()
        if not fila:
            raise ValueError("La importación ya no existe.")
        archivo, _nuevos, actualizados = fila
        if int(actualizados or 0) > 0:
            raise ValueError(
                "Esta importación actualizó pedidos que ya existían. "
                "Para borrarla sin afectar pedidos anteriores, primero debe "
                "existir una carga que solo haya creado pedidos.")

        cur.execute(
            """
            SELECT id, estado, COALESCE(bloqueado, FALSE)
            FROM despacho_pedidos
            WHERE id_importacion = %s
            """,
            (int(id_importacion),),
        )
        pedidos = cur.fetchall()
        ids = [r[0] for r in pedidos]
        permitidos = {"Importado", "Pendiente de validación",
                      "Pendiente de asignación"}
        no_permitidos = [
            r for r in pedidos
            if r[2] or str(r[1] or "") not in permitidos
        ]
        if no_permitidos:
            raise ValueError(
                "No se puede eliminar: %d pedido(s) ya están bloqueados o en "
                "una etapa posterior (planificado, en ruta, entregado, etc.)."
                % len(no_permitidos))
        if ids:
            cur.execute("SELECT to_regclass('public.despacho_plan_pedidos')")
            if cur.fetchone()[0]:
                cur.execute(
                    "SELECT COUNT(*) FROM despacho_plan_pedidos "
                    "WHERE id_pedido = ANY(%s)",
                    (ids,),
                )
                if int(cur.fetchone()[0] or 0) > 0:
                    raise ValueError(
                        "No se puede eliminar: los pedidos forman parte de una planificación.")

        detalles = 0
        if ids:
            cur.execute(
                "SELECT COUNT(*) FROM despacho_pedido_detalle "
                "WHERE id_pedido = ANY(%s)",
                (ids,),
            )
            detalles = int(cur.fetchone()[0] or 0)
            # Los cambios de estos pedidos también se retiran; la acción de
            # borrado queda en bitacora_auditoria.
            cur.execute(
                "DELETE FROM despacho_cambios "
                "WHERE entidad = 'pedido' AND id_entidad = ANY(%s)",
                ([str(x) for x in ids],),
            )
            cur.execute("DELETE FROM despacho_pedidos WHERE id = ANY(%s)", (ids,))

        cur.execute("DELETE FROM despacho_importaciones WHERE id = %s",
                    (int(id_importacion),))
        if propia:
            conn.commit()
        return {
            "id_importacion": int(id_importacion),
            "archivo": archivo,
            "pedidos": len(ids),
            "detalles": detalles,
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


# =========================================================
# GEOCODIFICACIÓN
# =========================================================
def _resultado_geocode_para_guardar(resultado):
    elegido = resultado.get("elegido") if isinstance(resultado, dict) else None
    if not elegido:
        candidatos = (resultado or {}).get("candidatos") or []
        elegido = candidatos[0] if candidatos else {}
    return elegido or {}


def guardar_validacion_manual_ubicacion(id_pedido, direccion, distrito,
                                         latitud, longitud, usuario=None,
                                         conn=None):
    """Valida una ubicación manualmente y permite corregir dirección o pin.

    El pin queda marcado como manual para que el geocodificador automático no
    lo sobrescriba. Actualiza la dirección y el distrito del pedido.
    """
    from conexion import conectar_db, liberar_conexion

    direccion = str(direccion or "").strip()
    distrito = str(distrito or "").strip()
    if not direccion:
        raise ValueError("La dirección no puede estar vacía.")
    if not distrito:
        raise ValueError("El distrito no puede estar vacío.")
    try:
        lat = float(str(latitud).strip().replace(",", "."))
        lng = float(str(longitud).strip().replace(",", "."))
    except Exception:
        raise ValueError("La latitud y la longitud deben ser coordenadas válidas.")
    if not (-90 <= lat <= 90) or not (-180 <= lng <= 180):
        raise ValueError("Las coordenadas están fuera de rango.")
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            "SELECT id, direccion, distrito FROM despacho_pedidos WHERE id = %s",
            (int(id_pedido),))
        anterior = cur.fetchone()
        if not anterior:
            raise ValueError("El pedido ya no existe.")
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET direccion = %s, distrito = %s, actualizado_en = NOW(),
                actualizado_por = %s
            WHERE id = %s
            """,
            (direccion, distrito, usuario or "", int(id_pedido)))
        cur.execute(
            """
            INSERT INTO despacho_ubicaciones
                (id_pedido, direccion_normalizada, latitud, longitud,
                 distrito_detectado, precision, estado, componentes, pin_manual,
                 validado_por, validado_en, actualizado_en)
            VALUES (%s, %s, %s, %s, %s, 'MANUAL', 'validada', '{}'::jsonb, TRUE,
                    %s, NOW(), NOW())
            ON CONFLICT (id_pedido) DO UPDATE SET
                direccion_normalizada = EXCLUDED.direccion_normalizada,
                latitud = EXCLUDED.latitud,
                longitud = EXCLUDED.longitud,
                distrito_detectado = EXCLUDED.distrito_detectado,
                precision = 'MANUAL',
                estado = 'validada',
                componentes = '{}'::jsonb,
                place_id = NULL,
                direccion_completada = NULL,
                pin_manual = TRUE,
                validado_por = EXCLUDED.validado_por,
                validado_en = NOW(),
                actualizado_en = NOW()
            """,
            (int(id_pedido), direccion, lat, lng, distrito, usuario or ""))
        if propia:
            conn.commit()
        return {
            "id": int(id_pedido),
            "direccion_anterior": anterior[1] or "",
            "distrito_anterior": anterior[2] or "",
            "direccion": direccion, "distrito": distrito,
            "latitud": lat, "longitud": lng,
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def obtener_cache_geocodificacion(hash_consulta, conn=None):
    """Devuelve el resultado guardado si sigue vigente; si no, None."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return None
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT componentes FROM despacho_geocache
            WHERE hash_consulta = %s
              AND (expira_en IS NULL OR expira_en > NOW())
            """,
            (str(hash_consulta),),
        )
        fila = cur.fetchone()
        if not fila:
            return None
        datos = fila[0]
        if isinstance(datos, dict) and datos.get("estado"):
            return datos
        return None
    except Exception:
        return None
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_cache_geocodificacion(hash_consulta, consulta, resultado, conn=None):
    """Guarda el resultado; si usó LocationIQ, solo por 48 horas."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return False
    try:
        elegido = _resultado_geocode_para_guardar(resultado)
        horas_cache = (
            48 if (
                resultado.get("proveedor") == "locationiq"
                or resultado.get("locationiq_consultado")
                or resultado.get("error_photon")
                or resultado.get("estado_principal") is not None
            ) else 30 * 24)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO despacho_geocache
                (hash_consulta, consulta, place_id, direccion_normalizada,
                 latitud, longitud, componentes, creado_en, expira_en)
            VALUES (%s, %s, %s, %s, %s, %s, %s::jsonb, NOW(),
                    NOW() + (%s * INTERVAL '1 hour'))
            ON CONFLICT (hash_consulta) DO UPDATE SET
                consulta = EXCLUDED.consulta,
                place_id = EXCLUDED.place_id,
                direccion_normalizada = EXCLUDED.direccion_normalizada,
                latitud = EXCLUDED.latitud,
                longitud = EXCLUDED.longitud,
                componentes = EXCLUDED.componentes,
                creado_en = NOW(),
                expira_en = NOW() + (%s * INTERVAL '1 hour')
            """,
            (
                str(hash_consulta), str(consulta),
                elegido.get("place_id") or None,
                elegido.get("direccion_normalizada") or None,
                elegido.get("lat"), elegido.get("lng"),
                _json(resultado),
                int(horas_cache), int(horas_cache),
            ),
        )
        if propia:
            conn.commit()
        return True
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if propia:
            liberar_conexion(conn)


def _clave_correccion_direccion(direccion, distrito):
    from despacho_maps import normalizar_texto
    return normalizar_texto(direccion) + "|" + normalizar_texto(distrito)


def obtener_correccion_direccion(direccion, distrito, conn=None):
    """Devuelve una corrección aprendida para esa dirección y distrito."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return None
    try:
        clave = _clave_correccion_direccion(direccion, distrito)
        cur = conn.cursor()
        cur.execute(
            """
            SELECT direccion_corregida, origen, latitud, longitud, precision,
                   direccion_normalizada
            FROM despacho_correcciones_direccion
            WHERE clave_original = %s
            """,
            (clave,),
        )
        r = cur.fetchone()
        if not r:
            return None
        cur.execute(
            """
            UPDATE despacho_correcciones_direccion
            SET usos = usos + 1, actualizado_en = NOW()
            WHERE clave_original = %s
            """,
            (clave,),
        )
        if propia:
            conn.commit()
        return {
            "direccion_corregida": r[0], "origen": r[1],
            "latitud": r[2], "longitud": r[3], "precision": r[4],
            "direccion_normalizada": r[5] or "",
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        return None
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_correccion_direccion(direccion_original, distrito,
                                  direccion_corregida, resultado,
                                  origen="IA", conn=None):
    """Aprende una corrección solo después de que Google la validó."""
    from conexion import conectar_db, liberar_conexion

    elegido = (resultado or {}).get("elegido") or {}
    if str((resultado or {}).get("estado") or "") != "validada" or not elegido:
        return False
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return False
    try:
        clave = _clave_correccion_direccion(direccion_original, distrito)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO despacho_correcciones_direccion
                (clave_original, direccion_original, distrito,
                 direccion_corregida, origen, latitud, longitud, place_id,
                 precision, direccion_normalizada, usos, creado_en,
                 actualizado_en)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, 1, NOW(), NOW())
            ON CONFLICT (clave_original) DO UPDATE SET
                direccion_corregida = EXCLUDED.direccion_corregida,
                origen = EXCLUDED.origen,
                latitud = EXCLUDED.latitud,
                longitud = EXCLUDED.longitud,
                place_id = EXCLUDED.place_id,
                precision = EXCLUDED.precision,
                direccion_normalizada = EXCLUDED.direccion_normalizada,
                usos = despacho_correcciones_direccion.usos + 1,
                actualizado_en = NOW()
            """,
            (
                clave, str(direccion_original or "").strip(),
                str(distrito or "").strip(), str(direccion_corregida or "").strip(),
                str(origen or "IA"),
                elegido.get("lat"), elegido.get("lng"),
                elegido.get("place_id") or None,
                elegido.get("precision") or None,
                elegido.get("direccion_normalizada") or None,
            ),
        )
        if propia:
            conn.commit()
        return True
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_correccion_aprendida(direccion_original, distrito,
                                  direccion_corregida, latitud=None,
                                  longitud=None, precision=None,
                                  direccion_normalizada=None, origen="manual",
                                  conn=None):
    """Guarda una corrección indicada por el usuario y la aplica a los existentes."""
    from conexion import conectar_db, liberar_conexion

    direccion_original = str(direccion_original or "").strip()
    distrito = str(distrito or "").strip()
    direccion_corregida = str(direccion_corregida or "").strip()
    if not direccion_original or not distrito or not direccion_corregida:
        raise ValueError("La dirección original, el distrito y la corrección son obligatorios.")
    # Una corrección solo se aprende si la dirección corregida pertenece
    # realmente al mismo distrito. El geocodificador ya exige coincidencia
    # estricta de distrito para aceptar un candidato.
    from despacho_maps import geocodificar as geocodificar_maps
    try:
        validacion = geocodificar_maps(
            direccion_corregida, distrito, permitir_aproximada=True)
    except Exception as e:
        raise ValueError(
            "No se pudo validar la dirección corregida con el distrito: %s" % e)
    if (str(validacion.get("estado") or "") not in (
            "validada", "validada_aproximada")
            or not validacion.get("elegido")):
        raise ValueError(
            "La dirección corregida no pertenece al distrito %s o no se pudo "
            "confirmar con el geocodificador." % distrito)
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        clave = _clave_correccion_direccion(direccion_original, distrito)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO despacho_correcciones_direccion
                (clave_original, direccion_original, distrito,
                 direccion_corregida, origen, latitud, longitud, place_id,
                 precision, direccion_normalizada, usos, creado_en,
                 actualizado_en)
            VALUES (%s, %s, %s, %s, %s, %s, %s, NULL, %s, %s, 1, NOW(), NOW())
            ON CONFLICT (clave_original) DO UPDATE SET
                direccion_original = EXCLUDED.direccion_original,
                distrito = EXCLUDED.distrito,
                direccion_corregida = EXCLUDED.direccion_corregida,
                origen = EXCLUDED.origen,
                latitud = EXCLUDED.latitud,
                longitud = EXCLUDED.longitud,
                precision = EXCLUDED.precision,
                direccion_normalizada = EXCLUDED.direccion_normalizada,
                usos = despacho_correcciones_direccion.usos + 1,
                actualizado_en = NOW()
            """,
            (
                clave, direccion_original, distrito, direccion_corregida,
                str(origen or "manual"),
                float(latitud) if latitud is not None else None,
                float(longitud) if longitud is not None else None,
                precision, direccion_normalizada,
            ),
        )
        # La próxima geocodificación de esta dirección debe releer la corrección.
        try:
            from despacho_maps import construir_consulta, hash_consulta
            consulta = construir_consulta(direccion_original, distrito)
            cur.execute(
                "DELETE FROM despacho_geocache WHERE hash_consulta = %s",
                (hash_consulta(consulta),),
            )
        except Exception:
            pass
        actualizados = 0
        cur.execute("SELECT id, direccion, distrito FROM despacho_pedidos")
        for id_pedido, direccion_pedido, distrito_pedido in cur.fetchall():
            if _clave_correccion_direccion(
                    direccion_pedido, distrito_pedido) != clave:
                continue
            cur.execute(
                """
                UPDATE despacho_ubicaciones
                SET direccion_completada = %s, actualizado_en = NOW()
                WHERE id_pedido = %s
                """,
                (direccion_corregida, int(id_pedido)),
            )
            actualizados += cur.rowcount
        if propia:
            conn.commit()
        return {
            "direccion_corregida": direccion_corregida,
            "pedidos_actualizados": actualizados,
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def listar_pedidos_para_geocodificar(conn=None):
    """Pedidos cuya dirección todavía no está validada geográficamente."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT p.id, p.numero_pedido, p.direccion, p.distrito,
                   COALESCE(u.estado, 'pendiente')
            FROM despacho_pedidos p
            LEFT JOIN despacho_ubicaciones u ON u.id_pedido = p.id
            WHERE TRIM(COALESCE(p.direccion, '')) <> ''
              AND TRIM(COALESCE(p.distrito, '')) <> ''
              AND COALESCE(u.estado, 'pendiente')
                  NOT IN ('validada', 'validada_aproximada')
              AND COALESCE(u.pin_manual, FALSE) = FALSE
            ORDER BY p.fecha_entrega NULLS LAST,
                     p.hora_comprometida NULLS LAST, p.numero_pedido
            """
        )
        return [
            {"id": r[0], "numero_pedido": r[1], "direccion": r[2],
             "distrito": r[3], "estado": r[4]}
            for r in cur.fetchall()
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_geocodificacion_pedido(id_pedido, resultado, conn=None):
    """Guarda el resultado de Google para la dirección de un pedido."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        elegido = _resultado_geocode_para_guardar(resultado)
        estado = str((resultado or {}).get("estado") or "error")
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO despacho_ubicaciones
                (id_pedido, direccion_normalizada, direccion_completada,
                 latitud, longitud, place_id, distrito_detectado, precision,
                 estado, componentes, pin_manual, validado_en, actualizado_en)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s::jsonb, FALSE,
                    CASE WHEN %s IN ('validada', 'validada_aproximada')
                         THEN NOW() ELSE NULL END, NOW())
            ON CONFLICT (id_pedido) DO UPDATE SET
                direccion_normalizada = EXCLUDED.direccion_normalizada,
                direccion_completada = EXCLUDED.direccion_completada,
                latitud = EXCLUDED.latitud,
                longitud = EXCLUDED.longitud,
                place_id = EXCLUDED.place_id,
                distrito_detectado = EXCLUDED.distrito_detectado,
                precision = EXCLUDED.precision,
                estado = EXCLUDED.estado,
                componentes = EXCLUDED.componentes,
                pin_manual = FALSE,
                validado_en = EXCLUDED.validado_en,
                actualizado_en = NOW()
            """,
            (
                int(id_pedido),
                elegido.get("direccion_normalizada") or None,
                elegido.get("direccion_completada") or "",
                elegido.get("lat"), elegido.get("lng"),
                elegido.get("place_id") or None,
                elegido.get("distrito_detectado") or None,
                elegido.get("precision") or None,
                estado,
                _json(resultado or {}),
                estado,
            ),
        )
        if propia:
            conn.commit()
        return estado
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def listar_puntos_partida(conn=None):
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT id, nombre, direccion, distrito, latitud, longitud,
                   es_principal, activo
            FROM despacho_puntos_partida
            WHERE activo = TRUE
            ORDER BY es_principal DESC, id
            """
        )
        return [
            {"id": r[0], "nombre": r[1], "direccion": r[2],
             "distrito": r[3], "latitud": r[4], "longitud": r[5],
             "es_principal": bool(r[6]), "activo": bool(r[7])}
            for r in cur.fetchall()
        ]
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_geocodificacion_punto(id_punto, resultado, conn=None):
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        elegido = _resultado_geocode_para_guardar(resultado)
        if elegido.get("lat") is None or elegido.get("lng") is None:
            return False
        cur = conn.cursor()
        cur.execute(
            """
            UPDATE despacho_puntos_partida
            SET latitud = %s, longitud = %s, actualizado_en = NOW()
            WHERE id = %s
            """,
            (elegido.get("lat"), elegido.get("lng"), int(id_punto)),
        )
        if propia:
            conn.commit()
        return True
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def guardar_punto_partida_principal(direccion, distrito, latitud, longitud,
                                    nombre=None, conn=None):
    """Crea o actualiza el punto de partida principal activo.

    Si existe un punto principal, conserva su nombre salvo que se indique
    ``nombre``. Si no hay puntos activos, crea uno nuevo. Al final deja como
    principal únicamente el punto actualizado.
    """
    from conexion import conectar_db, liberar_conexion

    direccion = str(direccion or "").strip()
    distrito = str(distrito or "").strip()
    if not direccion:
        raise ValueError("La dirección de la central es obligatoria.")
    if not distrito:
        raise ValueError("El distrito de la central es obligatorio.")
    try:
        lat = float(latitud)
        lng = float(longitud)
    except Exception:
        raise ValueError("Las coordenadas de la central no son válidas.")
    if not (-90 <= lat <= 90 and -180 <= lng <= 180):
        raise ValueError("Las coordenadas de la central están fuera de rango.")

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        # Mismo orden que usan las rutas para encontrar la central efectiva.
        cur.execute(
            """
            SELECT id, es_principal
            FROM despacho_puntos_partida
            WHERE activo = TRUE
            ORDER BY es_principal DESC, id
            """
        )
        filas = cur.fetchall()
        id_punto = filas[0][0] if filas else None
        for fila in filas:
            if fila[1]:
                id_punto = fila[0]
        if id_punto is not None:
            if nombre is not None:
                cur.execute(
                    """
                    UPDATE despacho_puntos_partida
                    SET nombre = %s, direccion = %s, distrito = %s,
                        latitud = %s, longitud = %s, es_principal = TRUE,
                        actualizado_en = NOW()
                    WHERE id = %s
                    """,
                    (str(nombre).strip() or "Tienda central", direccion,
                     distrito, lat, lng, id_punto),
                )
            else:
                cur.execute(
                    """
                    UPDATE despacho_puntos_partida
                    SET direccion = %s, distrito = %s, latitud = %s,
                        longitud = %s, es_principal = TRUE,
                        actualizado_en = NOW()
                    WHERE id = %s
                    """,
                    (direccion, distrito, lat, lng, id_punto),
                )
        else:
            cur.execute(
                """
                INSERT INTO despacho_puntos_partida
                    (nombre, direccion, distrito, latitud, longitud,
                     es_principal, activo)
                VALUES (%s, %s, %s, %s, %s, TRUE, TRUE)
                RETURNING id
                """,
                (str(nombre or "Tienda central").strip() or "Tienda central",
                 direccion, distrito, lat, lng),
            )
            id_punto = cur.fetchone()[0]
        cur.execute(
            """
            UPDATE despacho_puntos_partida
            SET es_principal = FALSE, actualizado_en = NOW()
            WHERE activo = TRUE AND id <> %s AND es_principal = TRUE
            """,
            (id_punto,),
        )
        if propia:
            conn.commit()
        return id_punto
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def contar_estado_ubicaciones(conn=None):
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return {}
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT COALESCE(estado, 'pendiente'), COUNT(*)
            FROM despacho_ubicaciones GROUP BY COALESCE(estado, 'pendiente')
            """
        )
        return {r[0]: int(r[1]) for r in cur.fetchall()}
    except Exception:
        return {}
    finally:
        if propia:
            liberar_conexion(conn)


# =========================================================
# SEGUIMIENTO / EVIDENCIAS DE LA APP
# =========================================================
def confirmar_entrega_manual_sin_foto(id_pedido, usuario=None, conn=None,
                                       observacion=None):
    """Marca un pedido como entregado desde escritorio, sin foto."""
    from conexion import conectar_db, liberar_conexion

    try:
        idp = int(id_pedido)
    except Exception:
        raise ValueError("El pedido seleccionado no es válido.")
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        raise ValueError("No hay conexión con Supabase.")
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT estado, id_vehiculo, numero_pedido, bloqueado
            FROM despacho_pedidos
            WHERE id = %s
            FOR UPDATE
            """,
            (idp,),
        )
        fila = cur.fetchone()
        if not fila:
            raise ValueError("El pedido ya no existe.")
        estado = str(fila[0] or "").strip()
        if estado == "Entregado":
            return {
                "id_pedido": idp, "numero_pedido": fila[2],
                "estado": estado, "ya_entregado": True, "evento_id": None,
            }
        if estado in ("Cancelado", "Reprogramado"):
            raise ValueError(
                "El pedido está en estado %s y no se puede confirmar como "
                "entregado." % estado)
        if bool(fila[3]):
            raise ValueError(
                "El pedido está bloqueado; desbloquéalo antes de confirmar "
                "la entrega.")
        observacion = str(
            observacion or "Entrega confirmada en escritorio sin fotografía."
        ).strip()
        cur.execute(
            """
            INSERT INTO despacho_eventos
                (id_pedido, id_vehiculo, username, tipo, fecha_hora_cliente,
                 observacion)
            VALUES (%s, %s, %s, 'entrega', NOW(), %s)
            RETURNING id
            """,
            (idp, fila[1], usuario or "", observacion or None),
        )
        evento_id = cur.fetchone()[0]
        cur.execute(
            """
            UPDATE despacho_pedidos
            SET estado = 'Entregado', actualizado_en = NOW(),
                actualizado_por = %s
            WHERE id = %s
            """,
            (usuario or "", idp),
        )
        if propia:
            conn.commit()
        return {
            "id_pedido": idp, "numero_pedido": fila[2],
            "estado": "Entregado", "ya_entregado": False,
            "evento_id": int(evento_id),
        }
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        raise
    finally:
        if propia:
            liberar_conexion(conn)


def listar_eventos_app(limite=500, tipo="", id_vehiculo=None, conn=None):
    """Eventos enviados por la app, sin traer el base64 de la foto."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return []
    try:
        condiciones = []
        parametros = []
        if tipo:
            condiciones.append("e.tipo = %s")
            parametros.append(str(tipo))
        if id_vehiculo is not None:
            condiciones.append("e.id_vehiculo = %s")
            parametros.append(int(id_vehiculo))
        where = ("WHERE " + " AND ".join(condiciones)) if condiciones else ""
        parametros.append(max(1, min(int(limite or 500), 2000)))
        cur = conn.cursor()
        cur.execute(
            """
            SELECT e.id, e.id_pedido, p.numero_pedido, p.cliente_nombre,
                   e.id_vehiculo, f.placa, e.username, e.tipo,
                   COALESCE(e.fecha_hora_cliente, e.creado_en),
                   e.creado_en, e.observacion,
                   (e.foto_base64 IS NOT NULL AND e.foto_base64 <> '') AS tiene_foto,
                   e.foto_mime, p.estado
            FROM despacho_eventos e
            LEFT JOIN despacho_pedidos p ON p.id = e.id_pedido
            LEFT JOIN flota_vehiculos f ON f.id = e.id_vehiculo
            %s
            ORDER BY e.creado_en DESC, e.id DESC
            LIMIT %%s
            """ % where,
            tuple(parametros),
        )
        eventos = []
        for r in cur.fetchall():
            eventos.append({
                "id": r[0], "id_pedido": r[1], "numero_pedido": r[2] or "",
                "cliente_nombre": r[3] or "", "id_vehiculo": r[4],
                "placa": r[5] or r[6] or "", "username": r[6] or "",
                "tipo": r[7] or "", "fecha_hora": r[8], "creado_en": r[9],
                "observacion": r[10] or "", "tiene_foto": bool(r[11]),
                "foto_mime": r[12] or "", "estado_pedido": r[13] or "",
            })
        return eventos
    except Exception:
        return []
    finally:
        if propia:
            liberar_conexion(conn)


def obtener_ultima_posicion_unidad(id_vehiculo, conn=None):
    """Última posición GPS recibida de una unidad desde la APP."""
    from conexion import conectar_db, liberar_conexion

    try:
        id_v = int(id_vehiculo)
    except Exception:
        return None
    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return None
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT p.id, p.id_vehiculo, f.placa, p.username,
                   p.latitud, p.longitud, p.precision_gps, p.velocidad,
                   p.rumbo, p.fecha_hora_cliente, p.creado_en
            FROM despacho_posiciones p
            LEFT JOIN flota_vehiculos f ON f.id = p.id_vehiculo
            WHERE p.id_vehiculo = %s
            ORDER BY p.creado_en DESC, p.id DESC
            LIMIT 1
            """,
            (id_v,),
        )
        r = cur.fetchone()
        if not r:
            return None
        return {
            "id": r[0], "id_vehiculo": r[1], "placa": r[2] or "",
            "username": r[3] or "",
            "latitud": float(r[4]) if r[4] is not None else None,
            "longitud": float(r[5]) if r[5] is not None else None,
            "precision_gps": float(r[6]) if r[6] is not None else None,
            "velocidad": float(r[7]) if r[7] is not None else None,
            "rumbo": float(r[8]) if r[8] is not None else None,
            "fecha_hora_cliente": r[9], "creado_en": r[10],
        }
    except Exception:
        return None
    finally:
        if propia:
            liberar_conexion(conn)


def obtener_foto_evento(id_evento, conn=None):
    """Devuelve el evento con la foto base64 para mostrarla."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return None
    try:
        cur = conn.cursor()
        cur.execute(
            """
            SELECT e.id, e.tipo, e.id_pedido, p.numero_pedido,
                   p.cliente_nombre, e.id_vehiculo, f.placa, e.username,
                   COALESCE(e.fecha_hora_cliente, e.creado_en),
                   e.observacion, e.foto_base64, e.foto_mime, p.estado
            FROM despacho_eventos e
            LEFT JOIN despacho_pedidos p ON p.id = e.id_pedido
            LEFT JOIN flota_vehiculos f ON f.id = e.id_vehiculo
            WHERE e.id = %s
            """,
            (int(id_evento),),
        )
        r = cur.fetchone()
        if not r:
            return None
        return {
            "id": r[0], "tipo": r[1] or "", "id_pedido": r[2],
            "numero_pedido": r[3] or "", "cliente_nombre": r[4] or "",
            "id_vehiculo": r[5], "placa": r[6] or r[7] or "",
            "username": r[7] or "",
            "fecha_hora": r[8], "observacion": r[9] or "",
            "foto_base64": r[10], "foto_mime": r[11] or "",
            "estado_pedido": r[12] or "",
        }
    except Exception:
        return None
    finally:
        if propia:
            liberar_conexion(conn)


def eliminar_foto_evento(id_evento, conn=None):
    """Libera la foto de Supabase después de guardarla en el escritorio."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return False
    try:
        cur = conn.cursor()
        cur.execute(
            "UPDATE despacho_eventos SET foto_base64 = NULL, foto_mime = NULL "
            "WHERE id = %s",
            (int(id_evento),),
        )
        if propia:
            conn.commit()
        return True
    except Exception:
        if propia:
            try:
                conn.rollback()
            except Exception:
                pass
        return False
    finally:
        if propia:
            liberar_conexion(conn)
