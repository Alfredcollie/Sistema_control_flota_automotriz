# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import messagebox
import customtkinter as ctk
import psycopg2
import keyring
import subprocess
import sys
import os
import uuid
import re
from datetime import datetime

# Bundle de certificados raíz para SSL a Supabase en macOS/PyInstaller
try:
    import certifi
    _CA_BUNDLE = certifi.where()
except Exception:
    _CA_BUNDLE = None

# =========================================================
# ⚙️ CREDENCIALES DE LA BASE DE DATOS DE LICENCIAS
# El host / puerto / base / usuario NO son secretos.
# La CONTRASEÑA se resuelve por prioridad:
#   1) Llavero del sistema (servicio "ControlFlotaLicencias")
#   2) Variable de entorno SUPABASE_LIC_DB_PASSWORD
#   3) Archivo config_licencia.json (inyectado al compilar)
# Ya NO va en el código.
# NOTA: como la validación corre en el equipo del CLIENTE, la
# contraseña viaja dentro de la app compilada. Para protegerla de
# verdad hay que mover la validación a un API en servidor.
# =========================================================
SUPABASE_HOST = "aws-1-us-west-2.pooler.supabase.com"
SUPABASE_DB_NAME = "postgres"
SUPABASE_USER = "postgres.nqjfptmupnrkmgvnbyly"
SUPABASE_PORT = "6543"
SERVICE_NAME = "ControlFlotaLicencias"


_password_cache = None


def _leer_config_licencia():
    """Contraseña guardada en config_licencia.json (junto al .app/.exe)."""
    try:
        base = (
            os.path.dirname(sys.executable)
            if getattr(sys, "frozen", False)
            else os.path.dirname(os.path.abspath(__file__))
        )
        ruta = os.path.join(base, "config_licencia.json")
        if os.path.exists(ruta):
            import json
            with open(ruta, "r", encoding="utf-8-sig") as f:
                return str(json.load(f).get("password", "") or "")
    except Exception:
        pass
    return ""


def _password_licencia():
    """Contraseña de la base de licencias.

    Prioridad:
      - App COMPILADA (.exe / .app): config_licencia.json (inyectado al
        compilar) -> variable de entorno -> llavero. Se lee primero el
        archivo para NO abrir el llavero: en macOS cada lectura del llavero
        muestra un aviso pidiendo la clave del usuario.
      - Código fuente: llavero -> variable de entorno -> archivo.

    El resultado se cachea: se consulta una sola vez por proceso.
    """
    global _password_cache
    if _password_cache is not None:
        return _password_cache

    pw = ""
    if getattr(sys, "frozen", False):
        pw = _leer_config_licencia()

    if not pw:
        pw = os.environ.get("SUPABASE_LIC_DB_PASSWORD", "").strip()

    if not pw:
        try:
            llave = keyring.get_password(SERVICE_NAME, "SUPABASE_DB_PASSWORD")
            if llave:
                pw = llave
        except Exception:
            pass

    if not pw:
        pw = _leer_config_licencia()

    _password_cache = pw
    return _password_cache

# =========================================================
# 🚀 IDENTIFICADOR DEL SOFTWARE
# =========================================================
# Cambia este texto por el nombre exacto del software.
SOFTWARE_ASIGNADO = "Control de Flota Automotriz" 

def _ejecutar_comando(comando):
    """Ejecuta un comando sin shell y devuelve su salida como texto (o vacío si falla)."""
    try:
        return subprocess.check_output(
            comando, stderr=subprocess.DEVNULL, text=True,
            encoding="utf-8", errors="replace", timeout=10
        ).strip()
    except Exception:
        return ""


def obtener_hwid():
    """Genera o extrae el ID de Hardware único del equipo (HWID).
    Compatible con Windows, macOS (Intel y Apple Silicon M1/M2/M3/M4) y Linux."""
    hwid = ""
    try:
        if sys.platform == "win32":
            # WMIC fue eliminado en Windows 11 24H2+; usamos fuentes alternativas en orden.
            salida = _ejecutar_comando(["wmic", "csproduct", "get", "uuid"])
            if not salida:
                salida = _ejecutar_comando([
                    "powershell", "-NoProfile", "-Command",
                    "(Get-CimInstance -ClassName Win32_ComputerSystemProduct).UUID"
                ])
            for linea in salida.splitlines():
                linea = linea.strip()
                if linea and linea.lower() != "uuid":
                    hwid = linea
                    break
        elif sys.platform == "darwin":
            # ioreg con RUTA COMPLETA: dentro del .app compilado (PyInstaller)
            # el PATH es limitado y "ioreg" a secas no se encuentra, lo que hacía
            # caer a un identificador de red distinto. Normalizamos a mayúsculas.
            salida = _ejecutar_comando(["/usr/sbin/ioreg", "-rd1", "-c", "IOPlatformExpertDevice"])
            for linea in salida.splitlines():
                if "IOPlatformUUID" in linea:
                    m = re.search(r'"IOPlatformUUID"\s*=\s*"([^"]+)"', linea)
                    if m:
                        hwid = m.group(1).strip().upper()
                        break
            if not hwid:
                salida = _ejecutar_comando(["/usr/sbin/system_profiler", "SPHardwareDataType"])
                m = re.search(r"Hardware\s+UUID:\s*([A-Fa-f0-9-]+)", salida, re.IGNORECASE)
                if m:
                    hwid = m.group(1).strip().upper()
        else:
            hwid = _ejecutar_comando(["cat", "/etc/machine-id"])
            if not hwid:
                hwid = _ejecutar_comando(["cat", "/var/lib/dbus/machine-id"])
    except Exception:
        hwid = ""
    if not hwid:
        # Último recurso multiplataforma: identificador derivado del hardware base de Python
        hwid = str(uuid.UUID(int=uuid.getnode())).upper()
    # 🔤 macOS devuelve el UUID con distinta capitalización o con espacios: se
    #    normaliza para que coincida con el HWID registrado en la base.
    hwid = str(hwid or "").strip().strip('"').strip()
    return hwid.upper()

def consultar_licencia_supabase(hwid):
    """Se conecta a Supabase y verifica el estado de TODAS las licencias asociadas a este HWID y Software"""
    # App instalada / sesión normal: la consulta la hace nuestra API y la
    # contraseña de la base de licencias nunca viaja al cliente.
    try:
        import api_cliente
        if api_cliente.hay_sesion():
            try:
                respuesta = api_cliente.verificar_licencia(hwid, SOFTWARE_ASIGNADO)
                return bool(respuesta.get("valido")), str(respuesta.get("mensaje") or "")
            except api_cliente.ErrorConexion:
                return False, "Error: No hay conexión a Internet o el servidor de licencias no responde."
            except api_cliente.ErrorAPI as e:
                detalle = str(getattr(e, "detail", "") or e)
                if getattr(e, "status_code", 0) == 401:
                    detalle = "La sesión venció. Cierra la aplicación y vuelve a iniciar sesión."
                return False, "Error al verificar la licencia:\n" + detalle
    except ImportError:
        pass

    # Compatibilidad para desarrollo/pruebas locales desde el código fuente.
    try:
        password = _password_licencia()
        if not password:
            base_ruta = os.path.dirname(sys.executable) if getattr(sys, "frozen", False) else os.path.dirname(os.path.abspath(__file__))
            ruta_lic = os.path.join(base_ruta, "config_licencia.json")
            return False, (
                "Error: contraseña de licencias no configurada.\n\n"
                f"Carpeta de búsqueda: {base_ruta}\n"
                f"config_licencia.json existe: {os.path.exists(ruta_lic)}\n"
                f"config_db.json existe: {os.path.exists(os.path.join(base_ruta, 'config_db.json'))}"
            )
        base = dict(
            dbname=SUPABASE_DB_NAME,
            user=SUPABASE_USER,
            password=password,
            host=SUPABASE_HOST,
            port=SUPABASE_PORT,
            connect_timeout=5,
            sslmode="require"
        )
        conn = None
        if _CA_BUNDLE and os.path.exists(_CA_BUNDLE):
            try:
                conn = psycopg2.connect(**{**base, "sslrootcert": _CA_BUNDLE})
            except Exception:
                conn = None
        if conn is None:
            conn = psycopg2.connect(**base)
        cursor = conn.cursor()
        
        query = """
            SELECT e.estado, e.fecha_vencimiento, l.estado, l.fecha_vencimiento
            FROM lic_equipos e
            JOIN lic_asignaciones l ON e.licencia_id = l.id
            WHERE UPPER(TRIM(e.hwid)) = UPPER(TRIM(%s))
              AND UPPER(TRIM(l.software)) = UPPER(TRIM(%s))
        """
        cursor.execute(query, (hwid, SOFTWARE_ASIGNADO))
        resultados = cursor.fetchall()
        conn.close()

        if not resultados:
            return False, (
                f"Este equipo no cuenta con una licencia para el software '{SOFTWARE_ASIGNADO}'.\n\n"
                f"HWID consultado: {hwid}\n"
                f"Software: {SOFTWARE_ASIGNADO}\n"
                f"Base de datos: {SUPABASE_HOST}"
            )

        hoy = datetime.now()
        fmt = "%d/%m/%Y"
        errores = []

        # Revisar si al menos una de las licencias asignadas a este equipo es válida
        for res in resultados:
            estado_eq, venc_eq, estado_lic, venc_lic = res
            valido = True
            
            if estado_eq != 'Activa':
                errores.append(f"Acceso del equipo: {estado_eq.upper()}")
                valido = False
            if estado_lic != 'Activa':
                errores.append(f"Licencia general: {estado_lic.upper()}")
                valido = False

            try:
                if venc_eq:
                    if hoy > datetime.strptime(venc_eq, fmt):
                        errores.append("Licencia de equipo vencida")
                        valido = False
            except Exception: pass

            try:
                if venc_lic:
                    if hoy > datetime.strptime(venc_lic, fmt):
                        errores.append("Licencia general vencida")
                        valido = False
            except Exception: pass

            if valido:
                return True, "Licencia Válida"

        motivos = "\n".join(list(set(errores)))
        return False, f"Acceso denegado. Razones:\n{motivos}"

    except psycopg2.OperationalError:
        return False, "Error: No hay conexión a Internet o el servidor de licencias no responde."
    except Exception as e:
        return False, f"Error al verificar la licencia:\n{str(e)}"

def mostrar_pantalla_bloqueo(hwid, mensaje_error):
    app = ctk.CTk()
    app.title(f"Verificación de Licencia - {SOFTWARE_ASIGNADO}")
    app.geometry("600x400")
    app.resizable(False, False)
    ctk.set_appearance_mode("Light")

    app.update_idletasks()
    x = (app.winfo_screenwidth() // 2) - (600 // 2)
    y = (app.winfo_screenheight() // 2) - (400 // 2)
    app.geometry(f"+{x}+{y}")

    ctk.CTkLabel(app, text="🚫 ACCESO RESTRINGIDO", font=("Arial", 20, "bold"), text_color="#c0392b").pack(pady=(30, 10))
    ctk.CTkLabel(app, text=mensaje_error, font=("Arial", 12), text_color="#333333", justify="center").pack(pady=10)
    
    f_hwid = ctk.CTkFrame(app, fg_color="#f0f0f0", border_width=1, border_color="#cccccc")
    f_hwid.pack(fill="x", padx=40, pady=15)
    
    ctk.CTkLabel(f_hwid, text="CÓDIGO DE HARDWARE DE ESTE EQUIPO (HWID):", font=("Arial", 10, "bold"), text_color="#1f538d").pack(pady=(10, 5))
    
    ent_hwid = ctk.CTkEntry(f_hwid, font=("Courier", 12, "bold"), justify="center")
    ent_hwid.pack(fill="x", padx=20, pady=(0, 15))
    ent_hwid.insert(0, hwid)
    ent_hwid.configure(state="readonly")

    def copiar_hwid():
        app.clipboard_clear()
        app.clipboard_append(hwid)
        app.update()
        messagebox.showinfo("Copiado", "HWID copiado al portapapeles.")

    ctk.CTkButton(app, text="📋 Copiar Código HWID", font=("Arial", 12, "bold"), fg_color="#1f538d", hover_color="#163b65", command=copiar_hwid).pack(pady=5)
    ctk.CTkButton(app, text="❌ Cerrar Aplicación", font=("Arial", 12, "bold"), fg_color="#7f8c8d", hover_color="#606b6b", command=app.destroy).pack(pady=5)

    app.mainloop()

def comprobar_acceso():
    hwid = obtener_hwid()
    valido, mensaje = consultar_licencia_supabase(hwid)
    if valido: return True
    else:
        mostrar_pantalla_bloqueo(hwid, mensaje)
        return False

if __name__ == "__main__":
    comprobar_acceso()
