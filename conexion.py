# -*- coding: utf-8 -*-
"""
CONEXION.PY (v3 SEGURA + OPTIMIZADA)
- Credenciales de Supabase en llavero del sistema (keyring).
- Pool de Conexiones Persistente (ThreadedConnectionPool).
- Auditoría Asíncrona (Background Threading).
"""
import logging
import os
import re
import sys
import psycopg2
from psycopg2 import pool
from psycopg2 import sql
import keyring
import threading
from datetime import datetime

# Bundle de certificados raíz (necesario para SSL a Supabase en macOS/PyInstaller)
try:
    import certifi
    _CA_BUNDLE = certifi.where()
except Exception:
    _CA_BUNDLE = None

SERVICE_NAME = "ControlFlota"

# =========================================================
# ⚙️ CREDENCIALES (Supabase)
# YA NO hay secretos en el código. Se leen, en este orden:
#   1) Llavero del sistema (keyring)  -> recomendado
#   2) Variables de entorno:
#        SUPABASE_DB_HOST      SUPABASE_DB_PORT
#        SUPABASE_DB_NAME      SUPABASE_DB_USER
#        SUPABASE_DB_PASSWORD
#   3) Archivo config_db.json (junto al ejecutable/.app)
# Para guardarlas en el llavero:  python configurar_credenciales.py
# =========================================================

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s [%(levelname)s] conexion_supabase: %(message)s"
)

# Variable global para el Pool de conexiones
_connection_pool = None

# Caché de credenciales. IMPORTANTE (macOS): cada lectura del llavero puede
# abrir un aviso pidiendo la clave del usuario. Si se lee varias veces, el
# aviso aparece varias veces; por eso se lee UNA sola vez por proceso.
_llavero_cache = None
_credenciales_cache = None
_credenciales_temporales = None
_rol_sesion = ""


def _credenciales_llavero():
    """Credenciales leídas del llavero del sistema (None si no existen).

    El resultado se cachea para no volver a pedir la clave del usuario
    (en macOS cada acceso al llavero puede mostrar un aviso).
    """
    global _llavero_cache
    if _llavero_cache is not None:
        return _llavero_cache

    def _get(clave):
        try:
            return keyring.get_password(SERVICE_NAME, clave)
        except Exception:
            return None

    _llavero_cache = {
        "host": _get("SUPABASE_DB_HOST"),
        "port": _get("SUPABASE_DB_PORT"),
        "dbname": _get("SUPABASE_DB_NAME"),
        "user": _get("SUPABASE_DB_USER"),
        "password": _get("SUPABASE_DB_PASSWORD"),
    }
    return _llavero_cache


def _credenciales_entorno():
    """Credenciales desde variables de entorno (alternativa al llavero)."""
    return {
        "host": os.environ.get("SUPABASE_DB_HOST", ""),
        "port": os.environ.get("SUPABASE_DB_PORT", ""),
        "dbname": os.environ.get("SUPABASE_DB_NAME", ""),
        "user": os.environ.get("SUPABASE_DB_USER", ""),
        "password": os.environ.get("SUPABASE_DB_PASSWORD", ""),
    }


def _credenciales_archivo():
    """Credenciales desde config_db.json (junto al ejecutable/.app).

    Útil para apps compiladas donde no hay llavero ni variables de entorno:
    basta dejar un archivo config_db.json al lado del .app/.exe con:
        {"host": "...", "port": "...", "dbname": "...", "user": "...", "password": "..."}
    """
    try:
        base = (
            os.path.dirname(sys.executable)
            if getattr(sys, "frozen", False)
            else os.path.dirname(os.path.abspath(__file__))
        )
        ruta = os.path.join(base, "config_db.json")
        if os.path.exists(ruta):
            import json
            with open(ruta, "r", encoding="utf-8") as f:
                datos = json.load(f)
            return {
                "host": datos.get("host", ""),
                "port": str(datos.get("port", "")),
                "dbname": datos.get("dbname", ""),
                "user": datos.get("user", ""),
                "password": datos.get("password", ""),
            }
    except Exception:
        pass
    return {"host": "", "port": "", "dbname": "", "user": "", "password": ""}


def leer_credenciales():
    """Credenciales para la base de datos.

    Orden de búsqueda:
      - App COMPILADA (.exe / .app): primero config_db.json (el archivo que se
        inyecta al compilar). Así la app NO toca el llavero y en macOS no
        aparece el aviso pidiendo la clave del usuario (antes salían 5 avisos,
        uno por cada dato guardado en el llavero).
      - Código fuente: llavero -> variables de entorno -> config_db.json.

    El resultado se resuelve UNA sola vez por proceso (caché).
    """
    global _credenciales_cache
    if _credenciales_cache is not None:
        return _credenciales_cache

    # La app instalada ya no lleva credenciales. Solo puede usar la sesión
    # temporal que emite la API después del login. La excepción sirve para
    # pruebas locales controladas en un ejecutable de desarrollo.
    if getattr(sys, "frozen", False) and os.environ.get("FLOTA_PERMITIR_CREDENCIALES_LOCALES") != "1":
        _credenciales_cache = {
            "host": "", "port": "", "dbname": "", "user": "", "password": ""
        }
        return _credenciales_cache

    env = _credenciales_entorno()
    archivo = _credenciales_archivo()
    if getattr(sys, "frozen", False) and archivo.get("password"):
        # Credenciales incluidas dentro de la app: no se abre el llavero.
        ll = {"host": "", "port": "", "dbname": "", "user": "", "password": ""}
    else:
        ll = _credenciales_llavero()
    _credenciales_cache = {
        "host": ll["host"] or env["host"] or archivo["host"],
        "port": ll["port"] or env["port"] or archivo["port"],
        "dbname": ll["dbname"] or env["dbname"] or archivo["dbname"],
        "user": ll["user"] or env["user"] or archivo["user"],
        "password": ll["password"] or env["password"] or archivo["password"],
    }
    return _credenciales_cache


def configurar_credenciales_temporales(credenciales):
    """Instala en memoria la credencial temporal que devolvió la API tras el login.

    No se guarda en disco ni en el llavero. Al terminar el proceso desaparece.
    """
    global _credenciales_temporales, _credenciales_cache, _rol_sesion, _connection_pool
    datos = dict(credenciales or {})
    requeridos = ("host", "port", "dbname", "user", "password")
    if not all(str(datos.get(k) or "").strip() for k in requeridos):
        raise ValueError("La API no devolvió credenciales temporales completas.")
    rol = str(datos.get("role") or "flota_app").strip()
    if not re.fullmatch(r"[a-z_][a-z0-9_]{0,55}", rol):
        raise ValueError("El rol temporal devuelto por la API no es válido.")
    if _connection_pool is not None:
        try:
            _connection_pool.closeall()
        except Exception:
            pass
    _connection_pool = None
    _credenciales_temporales = {
        "host": str(datos["host"]).strip(),
        "port": str(datos["port"]).strip(),
        "dbname": str(datos["dbname"]).strip(),
        "user": str(datos["user"]).strip(),
        "password": str(datos["password"]),
    }
    _credenciales_cache = dict(_credenciales_temporales)
    _rol_sesion = rol


def limpiar_credenciales_temporales():
    """Olvida la sesión de base actual (por ejemplo al cerrar sesión)."""
    global _credenciales_temporales, _credenciales_cache, _rol_sesion, _connection_pool
    if _connection_pool is not None:
        try:
            _connection_pool.closeall()
        except Exception:
            pass
    _connection_pool = None
    _credenciales_temporales = None
    _credenciales_cache = None
    _rol_sesion = ""


def _crear_pool(cred):
    """Crea el ThreadedConnectionPool con unas credenciales dadas (o None)."""
    if not cred["host"] or not cred["user"] or not cred["password"]:
        return None
    base = {
        "minconn": 1,
        "maxconn": 15,
        "host": cred["host"],
        "port": int(cred["port"]),
        "database": cred["dbname"],
        "user": cred["user"],
        "password": cred["password"],
        "connect_timeout": 10,
        # Supabase exige SSL. En macOS (app de PyInstaller) no hay CA raíz del
        # sistema, por eso forzamos SSL; si certifi está disponible se verifica
        # el certificado, y si no, se conecta igual sin verificar.
        "sslmode": "require",
    }
    if _CA_BUNDLE and os.path.exists(_CA_BUNDLE):
        try:
            return psycopg2.pool.ThreadedConnectionPool(**{**base, "sslrootcert": _CA_BUNDLE})
        except Exception:
            pass
    return psycopg2.pool.ThreadedConnectionPool(**base)


def inicializar_pool(silencioso=False):
    """Inicializa el pool de conexiones persistentes.

    Lee las credenciales por prioridad: llavero -> variables de entorno ->
    archivo config_db.json (junto al ejecutable/.app)."""
    global _connection_pool
    if _connection_pool is not None:
        return

    cred = leer_credenciales()
    if not cred["password"]:
        if not silencioso:
            logging.error(
                "No se encontró la contraseña de Supabase. Configúrala con "
                "'python configurar_credenciales.py', con las variables de "
                "entorno SUPABASE_DB_* o con un archivo config_db.json junto al ejecutable."
            )
        return

    try:
        _connection_pool = _crear_pool(cred)
        if _connection_pool is None and not silencioso:
            logging.error("No se pudo crear el pool de conexiones (credenciales incompletas).")
    except Exception as e:
        if not silencioso:
            logging.error(f"Error al conectar a Supabase: {e}")
        _connection_pool = None


def conectar_db(silencioso=False):
    """Obtiene una conexión pre-creada del Pool en lugar de crear una nueva."""
    global _connection_pool
    if _connection_pool is None:
        inicializar_pool(silencioso)
        
    try:
        if _connection_pool:
            conn = _connection_pool.getconn()
            if conn is not None:
                try:
                    # Un solo viaje al servidor: fijar el rol y restablecer el
                    # search_path antes de devolver la conexión. El autocommit
                    # temporal evita 2 commits de más en CADA consulta.
                    auto_anterior = conn.autocommit
                    if not auto_anterior:
                        try:
                            if conn.status != psycopg2.extensions.STATUS_READY:
                                conn.rollback()
                        except Exception:
                            pass
                    conn.autocommit = True
                    try:
                        with conn.cursor() as cur:
                            if _rol_sesion:
                                cur.execute(sql.SQL("SET ROLE {}; RESET search_path").format(
                                    sql.Identifier(_rol_sesion)))
                            else:
                                cur.execute("RESET search_path")
                    finally:
                        conn.autocommit = auto_anterior
                except Exception as e:
                    try:
                        conn.rollback()
                    except Exception:
                        pass
                    if not silencioso:
                        logging.error(f"No se pudo preparar el rol/search_path de la sesión: {e}")
            return conn
    except Exception as e:
        if not silencioso:
            logging.error(f"Error al obtener conexión del pool: {e}")
    return None


def liberar_conexion(conn):
    """Devuelve la conexión al pool para que sea reutilizada por otro proceso."""
    global _connection_pool
    if _connection_pool and conn:
        # 🛡️ Nunca devolver al pool una conexión con una transacción abierta o
        #    abortada: la siguiente consulta que la tomara fallaría con
        #    «current transaction is aborted» y el error aparecería en OTRO módulo.
        try:
            if not getattr(conn, "closed", 0):
                conn.rollback()
        except Exception:
            pass
        try:
            _connection_pool.putconn(conn)
        except Exception:
            pass


def _tarea_auditoria_asincrona(usuario, modulo, accion):
    """Función interna que se ejecuta en un hilo separado (Background)."""
    conn = conectar_db(silencioso=True)
    if not conn:
        return
    try:
        ahora = datetime.now()
        cursor = conn.cursor()
        cursor.execute(
            "INSERT INTO bitacora_auditoria (fecha, hora, usuario, modulo, accion) VALUES (%s, %s, %s, %s, %s)",
            (ahora.strftime("%d/%m/%Y"), ahora.strftime("%H:%M:%S"), usuario, modulo, accion)
        )
        conn.commit()
    except Exception as e:
        logging.error(f"Error en auditoría asíncrona: {e}")
    finally:
        # IMPORTANTE: Liberamos la conexión en lugar de cerrarla
        liberar_conexion(conn)


def registrar_auditoria(usuario, modulo, accion):
    """Registra una acción en la bitácora sin congelar la interfaz (Asíncrono)."""
    if usuario in ["Desconocido", "Invitado", None]:
        return
    
    # Lanzamos la escritura a la base de datos en un "hilo" paralelo (Daemon)
    hilo = threading.Thread(
        target=_tarea_auditoria_asincrona, 
        args=(usuario, modulo, accion),
        daemon=True
    )
    hilo.start()


if __name__ == "__main__":
    c = conectar_db()
    if c:
        print("✅ Conexión (Pool) correcta leyendo desde el llavero del sistema.")
        liberar_conexion(c)
    else:
        print("❌ Sin conexión. Ejecuta primero: python configurar_credenciales.py")
