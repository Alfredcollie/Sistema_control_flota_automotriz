# -*- coding: utf-8 -*-
"""Núcleo de la Asistencia GPS de Flota.

Se usa desde Configuración General (geocercas y sincronización de fotos) y
desde el módulo «Asistencia GPS». La app Android lee estas mismas tablas a
través de la API de Render.
"""
from __future__ import annotations

import ast
import base64
import hashlib
import io
import json
import os
import uuid
from datetime import date, datetime, timedelta, timezone
from typing import Any, Optional

# Perú no tiene horario de verano.
TZ_LIMA = timezone(timedelta(hours=-5), "America/Lima")

RADIO_DEFECTO_M = 30.0
RADIO_TIERRA_M = 6371000.0
_FOTO_MAX_LADO = 800


# ---------------------------------------------------------------------------
# Esquema
# ---------------------------------------------------------------------------
def asegurar_esquema_asistencia(conn) -> None:
    """Crea/actualiza las tablas de la asistencia. No borra datos."""
    with conn.cursor() as cur:
        sentencias = [
            "CREATE TABLE IF NOT EXISTS configuracion_geocerca ("
            " id SERIAL PRIMARY KEY,"
            " latitud NUMERIC,"
            " longitud NUMERIC,"
            " radio NUMERIC,"
            " estado VARCHAR(20) DEFAULT 'Activo')",
            "ALTER TABLE configuracion_geocerca ADD COLUMN IF NOT EXISTS nombre VARCHAR(150) DEFAULT ''",
            "ALTER TABLE configuracion_geocerca ADD COLUMN IF NOT EXISTS actualizado_en TIMESTAMPTZ DEFAULT now()",
            "CREATE TABLE IF NOT EXISTS asistencia_biometria ("
            " dni VARCHAR(30) PRIMARY KEY,"
            " foto_base64 TEXT NOT NULL,"
            " foto_mime VARCHAR(60) DEFAULT 'image/jpeg',"
            " foto_sha256 VARCHAR(64) DEFAULT '',"
            " actualizado_en TIMESTAMPTZ DEFAULT now())",
            "CREATE TABLE IF NOT EXISTS asistencia_marcaciones ("
            " id BIGSERIAL PRIMARY KEY,"
            " dni VARCHAR(30) NOT NULL,"
            " chofer_nombre VARCHAR(255) NOT NULL DEFAULT '',"
            " fecha_hora TIMESTAMPTZ NOT NULL DEFAULT now(),"
            " fecha_hora_cliente TIMESTAMPTZ,"
            " latitud NUMERIC(12,8),"
            " longitud NUMERIC(12,8),"
            " precision_gps NUMERIC(10,2),"
            " ubicacion_id INTEGER,"
            " ubicacion_nombre VARCHAR(150) DEFAULT '',"
            " distancia_metros NUMERIC(10,2),"
            " radio_metros NUMERIC(10,2),"
            " selfie_base64 TEXT,"
            " selfie_mime VARCHAR(60) DEFAULT 'image/jpeg',"
            " similitud_facial NUMERIC(8,5),"
            " verificado_facial BOOLEAN NOT NULL DEFAULT FALSE,"
            " clave_cliente VARCHAR(100),"
            " placa VARCHAR(30),"
            " actividad VARCHAR(30),"
            " foto_tablero_base64 TEXT,"
            " foto_tablero_en TIMESTAMPTZ,"
            " tablero_obligatorio BOOLEAN NOT NULL DEFAULT TRUE,"
            " creado_en TIMESTAMPTZ NOT NULL DEFAULT now())",
            "ALTER TABLE asistencia_marcaciones ADD COLUMN IF NOT EXISTS placa VARCHAR(30)",
            "ALTER TABLE asistencia_marcaciones ADD COLUMN IF NOT EXISTS actividad VARCHAR(30)",
            "ALTER TABLE asistencia_marcaciones ADD COLUMN IF NOT EXISTS foto_tablero_base64 TEXT",
            "ALTER TABLE asistencia_marcaciones ADD COLUMN IF NOT EXISTS foto_tablero_en TIMESTAMPTZ",
            "ALTER TABLE asistencia_marcaciones ADD COLUMN IF NOT EXISTS tablero_obligatorio BOOLEAN NOT NULL DEFAULT TRUE",
            "ALTER TABLE asistencia_marcaciones ALTER COLUMN latitud DROP NOT NULL",
            "ALTER TABLE asistencia_marcaciones ALTER COLUMN longitud DROP NOT NULL",
            "CREATE UNIQUE INDEX IF NOT EXISTS uq_asistencia_marcaciones_clave "
            " ON asistencia_marcaciones (clave_cliente) WHERE clave_cliente IS NOT NULL",
            "CREATE INDEX IF NOT EXISTS idx_asistencia_marcaciones_dni_fecha "
            " ON asistencia_marcaciones (dni, fecha_hora DESC)",
            "CREATE INDEX IF NOT EXISTS idx_asistencia_marcaciones_fecha "
            " ON asistencia_marcaciones (fecha_hora DESC)",
        ]
        for sql in sentencias:
            cur.execute(sql)
    conn.commit()


# ---------------------------------------------------------------------------
# Geocercas
# ---------------------------------------------------------------------------
def listar_ubicaciones(conn, solo_activas: bool = True) -> list[dict[str, Any]]:
    with conn.cursor() as cur:
        cur.execute(
            "SELECT id, COALESCE(nombre, ''), latitud, longitud, COALESCE(radio, %s), "
            "COALESCE(estado, 'Activo') FROM configuracion_geocerca ORDER BY id",
            (RADIO_DEFECTO_M,),
        )
        filas = cur.fetchall()
    resultado = []
    for r in filas:
        estado = str(r[5] or "Activo").strip().lower()
        activa = estado not in ("inactivo", "inactiva", "false", "0", "no")
        if solo_activas and not activa:
            continue
        try:
            lat, lon, radio = float(r[2]), float(r[3]), float(r[4] or RADIO_DEFECTO_M)
        except Exception:
            continue
        if not (-90 <= lat <= 90 and -180 <= lon <= 180) or radio <= 0:
            continue
        resultado.append({
            "id": int(r[0]),
            "nombre": str(r[1] or "").strip() or ("Ubicación %s" % r[0]),
            "latitud": lat, "longitud": lon,
            "radio_metros": radio, "activo": activa,
        })
    return resultado


def distancia_metros(lat1: float, lon1: float, lat2: float, lon2: float) -> float:
    """Haversine: distancia en metros entre dos coordenadas."""
    import math
    p1, p2 = math.radians(lat1), math.radians(lat2)
    dp = math.radians(lat2 - lat1)
    dl = math.radians(lon2 - lon1)
    a = math.sin(dp / 2) ** 2 + math.cos(p1) * math.cos(p2) * math.sin(dl / 2) ** 2
    a = max(0.0, min(1.0, a))
    return 2.0 * RADIO_TIERRA_M * math.asin(math.sqrt(a))


# ---------------------------------------------------------------------------
# Sincronización de fotografías de choferes (Control de Choferes -> Supabase)
# ---------------------------------------------------------------------------
def _documentos_de_ruta(valor: Any) -> dict:
    """La columna ruta_documentos puede venir como JSON o como dict de Python."""
    if isinstance(valor, dict):
        return valor
    texto = str(valor or "").strip()
    if not texto:
        return {}
    for cargador in (json.loads, ast.literal_eval):
        try:
            dato = cargador(texto)
            if isinstance(dato, dict):
                return dato
        except Exception:
            continue
    return {}


def _resolver_foto_carnet(ruta_relativa: str) -> str:
    """Encuentra la Foto Carnet en la carpeta sincronizada o local."""
    ruta_relativa = str(ruta_relativa or "").strip()
    if not ruta_relativa:
        return ""
    try:
        import choferes
        return choferes._resolver_documento(ruta_relativa) or ""
    except Exception:
        pass
    # Respaldo mínimo por si el módulo de choferes no se puede importar.
    try:
        from app_paths import ruta_drive_configurada
        ruta_drive = os.path.expanduser(ruta_drive_configurada() or "")
        candidatas = [
            os.path.join(ruta_drive, ruta_relativa),
            os.path.join(ruta_drive, os.path.basename(ruta_relativa)),
        ]
        for c in candidatas:
            if c and os.path.isfile(c):
                return os.path.normpath(c)
    except Exception:
        pass
    return ""


def _foto_carnet_procesada(ruta_archivo: str) -> bytes:
    """Lee la foto, respeta la orientación EXIF, la reduce y la pasa a JPEG."""
    from PIL import Image, ImageOps
    with Image.open(ruta_archivo) as original:
        imagen = ImageOps.exif_transpose(original)
        if imagen.mode in ("RGBA", "LA", "P"):
            imagen = imagen.convert("RGBA")
            fondo = Image.new("RGB", imagen.size, (255, 255, 255))
            fondo.paste(imagen, mask=imagen.split()[-1])
            imagen = fondo
        else:
            imagen = imagen.convert("RGB")
        imagen.thumbnail((_FOTO_MAX_LADO, _FOTO_MAX_LADO))
        salida = io.BytesIO()
        imagen.save(salida, format="JPEG", quality=86, optimize=True)
        return salida.getvalue()


def sincronizar_fotos(conn=None) -> dict[str, Any]:
    """Copia al Supabase la Foto Carnet de los choferes activos.

    Devuelve un diccionario con los totales y el detalle por chofer. Si no se
    pasa una conexión, abre y cierra la suya.
    """
    propia = conn is None
    if propia:
        from conexion import conectar_db, liberar_conexion
        conn = conectar_db()
        if not conn:
            return {"ok": False, "error": "Sin conexión a la base de datos.", "detalle": []}
    resultado = {
        "ok": True, "total_activos": 0, "actualizadas": 0, "sin_cambios": 0,
        "sin_foto": [], "errores": [], "detalle": [],
    }
    try:
        # El esquema (tablas/índices) lo mantiene la API de Render. Desde el
        # escritorio solo se leen/escriben datos con el rol flota_app.
        with conn.cursor() as cur:
            cur.execute(
                "SELECT BTRIM(dni), nombres, COALESCE(ruta_documentos, '') "
                "FROM choferes "
                "WHERE LOWER(BTRIM(COALESCE(estado, ''))) = 'activo' "
                "ORDER BY COALESCE(nombres, '')"
            )
            choferes = cur.fetchall()
        resultado["total_activos"] = len(choferes)

        for dni, nombre, ruta_documentos in choferes:
            dni = str(dni or "").strip()
            nombre = str(nombre or "").strip()
            docs = _documentos_de_ruta(ruta_documentos)
            ruta_relativa = str(docs.get("Foto Carnet") or "").strip()
            if not ruta_relativa:
                resultado["sin_foto"].append({"dni": dni, "nombre": nombre})
                resultado["detalle"].append({"dni": dni, "nombre": nombre, "estado": "sin_foto"})
                continue
            try:
                ruta_archivo = _resolver_foto_carnet(ruta_relativa)
                if not ruta_archivo or not os.path.isfile(ruta_archivo):
                    resultado["sin_foto"].append({"dni": dni, "nombre": nombre})
                    resultado["detalle"].append({"dni": dni, "nombre": nombre,
                                                 "estado": "archivo_no_encontrado"})
                    continue
                datos = _foto_carnet_procesada(ruta_archivo)
                huella = hashlib.sha256(datos).hexdigest()
                with conn.cursor() as cur:
                    cur.execute(
                        "SELECT COALESCE(foto_sha256, '') FROM asistencia_biometria WHERE dni = %s",
                        (dni,))
                    fila = cur.fetchone()
                if fila and str(fila[0] or "") == huella:
                    resultado["sin_cambios"] += 1
                    resultado["detalle"].append({"dni": dni, "nombre": nombre,
                                                 "estado": "sin_cambios"})
                    continue
                texto_b64 = base64.b64encode(datos).decode("ascii")
                with conn.cursor() as cur:
                    cur.execute(
                        "INSERT INTO asistencia_biometria "
                        "(dni, foto_base64, foto_mime, foto_sha256, actualizado_en) "
                        "VALUES (%s, %s, 'image/jpeg', %s, now()) "
                        "ON CONFLICT (dni) DO UPDATE SET "
                        " foto_base64 = EXCLUDED.foto_base64,"
                        " foto_mime = EXCLUDED.foto_mime,"
                        " foto_sha256 = EXCLUDED.foto_sha256,"
                        " actualizado_en = now()",
                        (dni, texto_b64, huella),
                    )
                conn.commit()
                resultado["actualizadas"] += 1
                resultado["detalle"].append({"dni": dni, "nombre": nombre,
                                             "estado": "actualizada",
                                             "bytes": len(datos)})
            except Exception as e:
                try:
                    conn.rollback()
                except Exception:
                    pass
                resultado["ok"] = False
                resultado["errores"].append({"dni": dni, "nombre": nombre, "error": str(e)})
                resultado["detalle"].append({"dni": dni, "nombre": nombre,
                                             "estado": "error", "error": str(e)})
    except Exception as e:
        resultado["ok"] = False
        resultado["errores"].append({"dni": "", "nombre": "", "error": str(e)})
    finally:
        if propia:
            from conexion import liberar_conexion
            liberar_conexion(conn)
    return resultado


# ---------------------------------------------------------------------------
# Consultas para el módulo de escritorio
# ---------------------------------------------------------------------------
def _a_float(valor, defecto=None):
    try:
        if valor is None or str(valor).strip() == "":
            return defecto
        return float(str(valor).replace(",", "."))
    except Exception:
        return defecto


def hora_texto(valor) -> Optional[str]:
    if not isinstance(valor, datetime):
        return None
    if valor.tzinfo is None:
        valor = valor.replace(tzinfo=timezone.utc)
    return valor.astimezone(TZ_LIMA).strftime("%H:%M:%S")


def fecha_lima(valor: datetime) -> date:
    if valor.tzinfo is None:
        valor = valor.replace(tzinfo=timezone.utc)
    return valor.astimezone(TZ_LIMA).date()


def duracion_texto(minutos: Optional[int]) -> Optional[str]:
    if minutos is None:
        return None
    horas, mins = divmod(int(minutos), 60)
    return "%d h %02d min" % (horas, mins)


def listar_resumenes(conn, desde: date, hasta: date, dni: str = "") -> list[dict[str, Any]]:
    """Devuelve un resumen por día y chofer (llegada = primera marca; salida =
    última marca si hay 2 o más marcas del día, hora de Perú)."""
    inicio = datetime.combine(desde, datetime.min.time(), tzinfo=TZ_LIMA).astimezone(timezone.utc)
    fin = datetime.combine(hasta + timedelta(days=1), datetime.min.time(), tzinfo=TZ_LIMA).astimezone(timezone.utc)
    cond = "m.fecha_hora >= %s AND m.fecha_hora < %s"
    params: list[Any] = [inicio, fin]
    dni = str(dni or "").strip()
    if dni:
        cond += " AND m.dni = %s"
        params.append(dni)
    with conn.cursor() as cur:
        cur.execute(
            "SELECT m.id, m.dni, COALESCE(NULLIF(BTRIM(m.chofer_nombre), ''), c.nombres, ''), "
            "       m.fecha_hora, m.latitud, m.longitud, m.precision_gps, m.ubicacion_id, "
            "       COALESCE(m.ubicacion_nombre, ''), m.distancia_metros, m.radio_metros, "
            "       m.similitud_facial, m.verificado_facial, COALESCE(m.selfie_base64, ''), "
            "       COALESCE(m.selfie_mime, 'image/jpeg'), COALESCE(m.clave_cliente, ''), "
            "       COALESCE(m.placa, ''), COALESCE(m.actividad, ''), "
            "       COALESCE(m.foto_tablero_base64, '') "
            "FROM asistencia_marcaciones m "
            "LEFT JOIN choferes c ON BTRIM(c.dni) = m.dni "
            "WHERE " + cond + " ORDER BY m.fecha_hora ASC, m.id ASC",
            tuple(params),
        )
        filas = cur.fetchall()

    marcas = []
    for r in filas:
        marcas.append({
            "id": int(r[0]), "dni": str(r[1] or "").strip(),
            "nombre": str(r[2] or "").strip(),
            "fecha_hora": r[3],
            "fecha": fecha_lima(r[3]),
            "latitud": _a_float(r[4]), "longitud": _a_float(r[5]),
            "precision_gps": _a_float(r[6]),
            "ubicacion_id": r[7], "ubicacion_nombre": str(r[8] or "").strip(),
            "distancia_metros": _a_float(r[9]), "radio_metros": _a_float(r[10]),
            "similitud_facial": _a_float(r[11]), "verificado_facial": bool(r[12]),
            "selfie_base64": r[13] or "", "selfie_mime": r[14] or "image/jpeg",
            "clave_cliente": str(r[15] or ""),
            "placa": str(r[16] or "").strip(),
            "actividad": str(r[17] or "").strip(),
            "foto_tablero_base64": r[18] or "",
        })

    grupos: dict[tuple[date, str], list[dict]] = {}
    for m in marcas:
        grupos.setdefault((m["fecha"], m["dni"]), []).append(m)

    resumenes = []
    for (dia, dni_g), lista in grupos.items():
        lista = sorted(lista, key=lambda x: (x["fecha_hora"], x["id"]))
        primera, ultima = lista[0], lista[-1]
        total = len(lista)
        minutos = None
        if total >= 2:
            seg = (ultima["fecha_hora"] - primera["fecha_hora"]).total_seconds()
            minutos = int(max(0, round(seg / 60.0)))
        sims = [m["similitud_facial"] for m in lista if m["similitud_facial"] is not None]
        placas_dia = sorted({str(m.get("placa") or "").strip() for m in lista
                             if str(m.get("placa") or "").strip()})
        placa_dia = " / ".join(placas_dia) if placas_dia else None
        actividades_dia = sorted({str(m.get("actividad") or "").strip() for m in lista
                                  if str(m.get("actividad") or "").strip()})
        actividad_dia = " / ".join(actividades_dia) if actividades_dia else None
        tableros = sum(1 for m in lista if str(m.get("foto_tablero_base64") or "").strip())
        resumenes.append({
            "fecha": dia, "fecha_texto": dia.strftime("%d/%m/%Y"),
            "dni": dni_g, "nombre": primera["nombre"] or "—",
            "llegada": hora_texto(primera["fecha_hora"]),
            "salida": hora_texto(ultima["fecha_hora"]) if total >= 2 else None,
            "primera": primera, "ultima": ultima,
            "total_marcas": total, "minutos": minutos,
            "duracion_texto": duracion_texto(minutos),
            "selfie": primera["selfie_base64"] or ultima["selfie_base64"] or "",
            "similitud_min": min(sims) if sims else None,
            "similitud_max": max(sims) if sims else None,
            "placa": placa_dia,
            "placa_pendiente": bool(total > 0 and not placas_dia),
            "actividad": actividad_dia,
            "actividad_pendiente": bool(total > 0 and not actividades_dia),
            "tableros": tableros,
            "tablero_pendiente": bool(total > 0 and tableros < total),
            "ubicaciones": sorted({m["ubicacion_nombre"] for m in lista if m["ubicacion_nombre"]}),
            "marcas": lista,
        })
    resumenes.sort(key=lambda x: (x["fecha"], x["dni"]), reverse=True)
    return resumenes


# ---------------------------------------------------------------------------
# Edición administrativa (solo Administrador / Super Administrador)
# ---------------------------------------------------------------------------
ROLES_EDICION_MARCAS = ("Super Administrador", "Administrador")

# Columnas que el editor puede modificar. La lista blanca evita que un error
# de la interfaz cambie el DNI, la clave de idempotencia o el creado_en.
_COLUMNAS_EDITABLES_MARCA = (
    "fecha_hora", "latitud", "longitud", "precision_gps",
    "ubicacion_id", "ubicacion_nombre", "distancia_metros", "radio_metros",
    "placa", "actividad", "selfie_base64", "selfie_mime",
    "verificado_facial", "similitud_facial",
)


def puede_editar_marcas(rol: Any) -> bool:
    """Editar o borrar marcas: solo Administrador o Super Administrador."""
    return str(rol or "").strip() in ROLES_EDICION_MARCAS


def rango_quincena(numero: int, hoy: Optional[date] = None) -> tuple[date, date]:
    """1.ª quincena = días 1–15; 2.ª quincena = 16–último día del mes de `hoy`."""
    hoy = hoy or date.today()
    try:
        numero = int(numero)
    except Exception:
        raise ValueError("La quincena debe ser 1 o 2.")
    if numero == 1:
        return hoy.replace(day=1), hoy.replace(day=15)
    if numero == 2:
        siguiente = (hoy.replace(day=28) + timedelta(days=4)).replace(day=1)
        return hoy.replace(day=16), siguiente - timedelta(days=1)
    raise ValueError("La quincena debe ser 1 o 2.")


def obtener_marca(conn, marca_id: int) -> Optional[dict[str, Any]]:
    """Lee una marca completa (solo campos administrables)."""
    with conn.cursor() as cur:
        cur.execute(
            "SELECT id, BTRIM(dni), COALESCE(chofer_nombre, ''), fecha_hora, "
            "       latitud, longitud, precision_gps, ubicacion_id, "
            "       COALESCE(ubicacion_nombre, ''), distancia_metros, radio_metros, "
            "       COALESCE(placa, ''), COALESCE(actividad, ''), "
            "       COALESCE(selfie_base64, ''), COALESCE(selfie_mime, 'image/jpeg'), "
            "       COALESCE(verificado_facial, FALSE), similitud_facial "
            "FROM asistencia_marcaciones WHERE id = %s",
            (int(marca_id),),
        )
        r = cur.fetchone()
    if not r:
        return None
    return {
        "id": int(r[0]),
        "dni": str(r[1] or "").strip(),
        "nombre": str(r[2] or "").strip(),
        "fecha_hora": r[3],
        "latitud": _a_float(r[4]),
        "longitud": _a_float(r[5]),
        "precision_gps": _a_float(r[6]),
        "ubicacion_id": r[7],
        "ubicacion_nombre": str(r[8] or "").strip(),
        "distancia_metros": _a_float(r[9]),
        "radio_metros": _a_float(r[10]),
        "placa": str(r[11] or "").strip(),
        "actividad": str(r[12] or "").strip(),
        "selfie_base64": r[13] or "",
        "selfie_mime": r[14] or "image/jpeg",
        "verificado_facial": bool(r[15]),
        "similitud_facial": _a_float(r[16]),
    }


def actualizar_marca(conn, marca_id: int, cambios: dict) -> int:
    """Actualiza solo las columnas permitidas de una marca y confirma (commit)."""
    campos = {}
    for columna, valor in (cambios or {}).items():
        if columna in _COLUMNAS_EDITABLES_MARCA:
            campos[columna] = valor
    if not campos:
        return 0
    asignaciones = ", ".join("%s = %%s" % columna for columna in campos)
    sql = "UPDATE asistencia_marcaciones SET " + asignaciones + " WHERE id = %s"
    with conn.cursor() as cur:
        cur.execute(sql, tuple(campos.values()) + (int(marca_id),))
        filas = cur.rowcount
    conn.commit()
    return filas


def eliminar_marcas(conn, ids) -> int:
    """Borra las marcas indicadas (incluidas sus selfies y fotos) y confirma."""
    lista = []
    for valor in ids or []:
        try:
            lista.append(int(valor))
        except Exception:
            continue
    if not lista:
        return 0
    with conn.cursor() as cur:
        cur.execute("DELETE FROM asistencia_marcaciones WHERE id = ANY(%s)", (lista,))
        filas = cur.rowcount
    conn.commit()
    return filas


# ---------------------------------------------------------------------------
# Registro manual por contingencia (desde Flota)
# ---------------------------------------------------------------------------
PREFIJO_CLAVE_CONTINGENCIA = "flota-manual-"


def listar_horarios_dia(conn, dni: str, dia: date) -> list[datetime]:
    """Horarios (fecha_hora) de las marcas de un chofer en un día de Perú."""
    dni_txt = str(dni or "").strip()
    if not dni_txt or not isinstance(dia, date):
        return []
    inicio = datetime.combine(dia, datetime.min.time(), tzinfo=TZ_LIMA).astimezone(timezone.utc)
    fin = inicio + timedelta(days=1)
    with conn.cursor() as cur:
        cur.execute(
            "SELECT fecha_hora FROM asistencia_marcaciones "
            "WHERE BTRIM(dni) = %s AND fecha_hora >= %s AND fecha_hora < %s "
            "ORDER BY fecha_hora ASC, id ASC",
            (dni_txt, inicio, fin),
        )
        return [r[0] for r in cur.fetchall() if isinstance(r[0], datetime)]


def _hora_aware(valor: datetime) -> datetime:
    if valor.tzinfo is None:
        return valor.replace(tzinfo=timezone.utc)
    return valor


def previsualizar_marca_del_dia(horarios, nueva_fecha_hora) -> dict:
    """Calcula qué papel tendrá una nueva marca dentro del día del chofer.

    Se usa la misma regla del reporte: primera marca = llegada; última marca =
    salida (solo si hay dos o más). Si la nueva marca empata en hora con una
    existente, queda después de ella porque su id será mayor.
    """
    if not isinstance(nueva_fecha_hora, datetime):
        raise ValueError("Falta la fecha y hora de la nueva marca.")
    existentes = sorted(
        _hora_aware(h) for h in (horarios or []) if isinstance(h, datetime))
    nueva = _hora_aware(nueva_fecha_hora)
    eventos = [(h, 0) for h in existentes] + [(nueva, 1)]
    eventos.sort(key=lambda x: (x[0], x[1]))
    idx = next(i for i, e in enumerate(eventos) if e[1] == 1)
    ordenados = [e[0] for e in eventos]
    total = len(ordenados)
    if total == 1:
        rol, tipo_esperado = "unica", "Llegada"
    elif idx == 0:
        rol, tipo_esperado = "llegada", "Llegada"
    elif idx == total - 1:
        rol, tipo_esperado = "salida", "Salida"
    else:
        rol, tipo_esperado = "intermedia", None
    return {
        "rol": rol,
        "tipo_esperado": tipo_esperado,
        "total": total,
        "llegada_antes": existentes[0] if existentes else None,
        "salida_antes": existentes[-1] if len(existentes) >= 2 else None,
        "llegada_despues": ordenados[0],
        "salida_despues": ordenados[-1] if total >= 2 else None,
    }


def crear_marca_contingencia(conn, *, dni, chofer_nombre, fecha_hora,
                             placa=None, actividad=None, ubicacion_nombre=None,
                             selfie_base64=None, foto_tablero_base64=None) -> int:
    """Registra una marca manual desde Flota (contingencia).

    No lleva GPS (latitud y longitud nulas), no tiene verificación facial y la
    foto del tablero no es obligatoria. No modifica las demás marcas del día.
    """
    dni_txt = str(dni or "").strip()
    nombre_txt = str(chofer_nombre or "").strip()
    if not dni_txt:
        raise ValueError("Falta el chofer.")
    if not isinstance(fecha_hora, datetime):
        raise ValueError("Falta la fecha y hora de la marca.")
    if fecha_hora.tzinfo is None:
        fecha_hora = fecha_hora.replace(tzinfo=TZ_LIMA)
    selfie = str(selfie_base64 or "").strip() or None
    tablero = str(foto_tablero_base64 or "").strip() or None
    placa_txt = str(placa or "").strip() or None
    actividad_txt = str(actividad or "").strip() or None
    lugar_txt = str(ubicacion_nombre or "").strip() or None
    clave = PREFIJO_CLAVE_CONTINGENCIA + uuid.uuid4().hex
    foto_en = datetime.now(timezone.utc) if tablero else None
    try:
        with conn.cursor() as cur:
            cur.execute(
                "INSERT INTO asistencia_marcaciones "
                "(dni, chofer_nombre, fecha_hora, latitud, longitud, precision_gps, "
                " ubicacion_id, ubicacion_nombre, distancia_metros, radio_metros, "
                " selfie_base64, selfie_mime, similitud_facial, verificado_facial, "
                " clave_cliente, placa, actividad, foto_tablero_base64, foto_tablero_en, "
                " tablero_obligatorio) "
                "VALUES (%s, %s, %s, NULL, NULL, NULL, NULL, %s, NULL, NULL, %s, "
                "        'image/jpeg', NULL, FALSE, %s, %s, %s, %s, %s, FALSE) "
                "RETURNING id",
                (dni_txt, nombre_txt, fecha_hora, lugar_txt, selfie, clave,
                 placa_txt, actividad_txt, tablero, foto_en),
            )
            nuevo_id = int(cur.fetchone()[0])
        conn.commit()
        return nuevo_id
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        raise


def es_marca_contingencia(marca) -> bool:
    """True si la marca fue registrada manualmente desde Flota."""
    clave = str((marca or {}).get("clave_cliente") or "")
    return clave.startswith(PREFIJO_CLAVE_CONTINGENCIA)
