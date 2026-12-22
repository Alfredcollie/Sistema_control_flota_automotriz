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
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_fecha ON despacho_pedidos (fecha_entrega, hora_comprometida)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_estado ON despacho_pedidos (estado)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_vehiculo ON despacho_pedidos (id_vehiculo)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_distrito ON despacho_pedidos (distrito)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_pedidos_cliente ON despacho_pedidos (cliente_nombre)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_detalle_pedido ON despacho_pedido_detalle (id_pedido)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_importaciones_fecha ON despacho_importaciones (fecha_carga DESC)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_cambios_fecha ON despacho_cambios (fecha DESC)",
    "CREATE INDEX IF NOT EXISTS idx_despacho_geocache_expira ON despacho_geocache (expira_en)",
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
                      conn=None, commit=True):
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

        for pedido in pedidos:
            numero = pedido["numero_pedido"]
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
                   vp.tipo_unidad
            FROM despacho_pedidos p
            LEFT JOIN (
                SELECT id_pedido, COUNT(*) AS lineas, SUM(cantidad) AS unidades
                FROM despacho_pedido_detalle
                GROUP BY id_pedido
            ) d ON d.id_pedido = p.id
            LEFT JOIN flota_vehiculos f ON f.id = p.id_vehiculo
            LEFT JOIN despacho_vehiculo_perfil vp ON vp.id_vehiculo = p.id_vehiculo
            WHERE 1=1
        """
        params = []
        if texto_busqueda:
            sql += """
                AND (
                    p.numero_pedido ILIKE %s OR
                    COALESCE(p.cliente_nombre, '') ILIKE %s OR
                    COALESCE(p.direccion, '') ILIKE %s OR
                    COALESCE(p.distrito, '') ILIKE %s OR
                    COALESCE(p.contacto_nombre, '') ILIKE %s OR
                    COALESCE(p.contacto_telefono, '') ILIKE %s OR
                    COALESCE(p.referencia, '') ILIKE %s
                )
            """
            patron = "%" + texto_busqueda + "%"
            params.extend([patron] * 7)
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
            }
            for r in filas
        ]
    except Exception:
        return []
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
        return pedido
    except Exception:
        return None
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
            SELECT id, archivo_nombre, usuario, fecha_carga, filas_detectadas,
                   pedidos_detectados, pedidos_nuevos, pedidos_actualizados,
                   pedidos_omitidos, pedidos_sin_cambios, estado
            FROM despacho_importaciones
            ORDER BY fecha_carga DESC, id DESC LIMIT %s
            """,
            (int(limite),),
        )
        return [
            {
                "id": r[0], "archivo": r[1], "usuario": r[2],
                "fecha": r[3], "filas": r[4], "pedidos": r[5],
                "nuevos": r[6], "actualizados": r[7], "omitidos": r[8],
                "sin_cambios": r[9], "estado": r[10],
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
                "conductor": r[10] or "",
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
            cur.execute(
                """
                INSERT INTO despacho_vehiculo_perfil
                    (id_vehiculo, tipo_unidad, disponible_despacho, actualizado_en)
                VALUES (%s, %s, %s, NOW())
                ON CONFLICT (id_vehiculo) DO UPDATE SET
                    tipo_unidad = EXCLUDED.tipo_unidad,
                    disponible_despacho = EXCLUDED.disponible_despacho,
                    actualizado_en = NOW()
                """,
                (id_v, tipo, disponible),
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


def listar_moviles_despacho(conn=None):
    """Unidades activas y seleccionadas para despacho, para los desplegables."""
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
            SELECT f.id, f.placa, f.marca, f.modelo,
                   COALESCE(
                       NULLIF(LOWER(TRIM(p.tipo_unidad)), ''),
                       CASE WHEN UPPER(TRIM(COALESCE(f.categoria, ''))) = 'L3'
                            THEN 'moto' ELSE 'auto' END
                   ) AS tipo_unidad,
            """
            + _conductor_subconsulta()
            + """
            FROM flota_vehiculos f
            JOIN despacho_vehiculo_perfil p ON p.id_vehiculo = f.id
            WHERE f.estado = 'Operativo'
              AND p.disponible_despacho = TRUE
            ORDER BY tipo_unidad, f.placa
            """
        )
        return [
            {
                "id": r[0], "placa": r[1], "marca": r[2], "modelo": r[3],
                "tipo_unidad": "moto" if str(r[4]).lower() == "moto" else "auto",
                "conductor": r[5] or "",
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
    """Guarda el resultado por 30 días (límite conservador de caché)."""
    from conexion import conectar_db, liberar_conexion

    propia = conn is None
    if propia:
        conn = conectar_db(silencioso=True)
    if conn is None:
        return False
    try:
        elegido = _resultado_geocode_para_guardar(resultado)
        cur = conn.cursor()
        cur.execute(
            """
            INSERT INTO despacho_geocache
                (hash_consulta, consulta, place_id, direccion_normalizada,
                 latitud, longitud, componentes, creado_en, expira_en)
            VALUES (%s, %s, %s, %s, %s, %s, %s::jsonb, NOW(),
                    NOW() + INTERVAL '30 days')
            ON CONFLICT (hash_consulta) DO UPDATE SET
                consulta = EXCLUDED.consulta,
                place_id = EXCLUDED.place_id,
                direccion_normalizada = EXCLUDED.direccion_normalizada,
                latitud = EXCLUDED.latitud,
                longitud = EXCLUDED.longitud,
                componentes = EXCLUDED.componentes,
                creado_en = NOW(),
                expira_en = NOW() + INTERVAL '30 days'
            """,
            (
                str(hash_consulta), str(consulta),
                elegido.get("place_id") or None,
                elegido.get("direccion_normalizada") or None,
                elegido.get("lat"), elegido.get("lng"),
                _json(resultado),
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
              AND COALESCE(u.estado, 'pendiente') <> 'validada'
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
                (id_pedido, direccion_normalizada, latitud, longitud, place_id,
                 distrito_detectado, precision, estado, componentes, pin_manual,
                 validado_en, actualizado_en)
            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s::jsonb, FALSE,
                    CASE WHEN %s = 'validada' THEN NOW() ELSE NULL END, NOW())
            ON CONFLICT (id_pedido) DO UPDATE SET
                direccion_normalizada = EXCLUDED.direccion_normalizada,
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
