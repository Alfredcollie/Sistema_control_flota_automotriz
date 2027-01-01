# -*- coding: utf-8 -*-
"""
CONTROL_GENERAL.PY - SISTEMA DE CONTROL DE FLOTA AUTOMOTRIZ (v2 SEGURO Y MULTIPLATAFORMA)
Optimizado para máximo rendimiento y compatibilidad nativa en Windows y macOS.
- bcrypt (sin claves planas), sin usuarios hardcoded, migración automática.
- Usuarios con activo / intentos_fallidos, protección del Super Admin único.
- Config con ruta absoluta (app_paths), menú con módulos dinámicos.
- Integración Rclone Inteligente con Sincronización Automática en Segundo Plano.
- Soporte nativo para pantallas Retina (Mac) y High-DPI (Windows).
"""

# =========================================================
# REGISTRO DE ERRORES DE INICIO
# Captura fallas silenciosas en apps empaquetadas (p. ej. el
# .app de macOS) y las escribe en un archivo de log para
# poder diagnosticarlas desde la Terminal o compartirlas.
# =========================================================
import sys
import os
import re
from formato_numeros import formatear_numero
import traceback

_RUTA_LOG_ERROR = None


def _excepthook(tipo, valor, tb):
    global _RUTA_LOG_ERROR
    detalle = "".join(traceback.format_exception(tipo, valor, tb))
    try:
        if _RUTA_LOG_ERROR is None:
            try:
                from app_paths import DATA_DIR
                _RUTA_LOG_ERROR = str(DATA_DIR / "error_inicio.log")
            except Exception:
                _RUTA_LOG_ERROR = os.path.join(os.path.expanduser("~"), "ControlFlota_error_inicio.log")
        with open(_RUTA_LOG_ERROR, "w", encoding="utf-8") as f:
            f.write(detalle)
    except Exception:
        pass
    sys.__excepthook__(tipo, valor, tb)


sys.excepthook = _excepthook

import psycopg2
import tkinter as tk
import customtkinter as ctk
from tkinter import messagebox, filedialog, ttk, colorchooser
import subprocess
import sys
import os
import shutil
import json
import time
import importlib
import urllib.request
import urllib.error
import ssl
import bcrypt
import threading
from datetime import datetime, timedelta
from conexion import (
    conectar_db, registrar_auditoria, liberar_conexion,
    configurar_credenciales_temporales, limpiar_credenciales_temporales,
)
import api_cliente
from seguridad_local import limpiar_credenciales_legadas
from buffer_memoria import cache_sistema
from dialogos_seguros import seleccionar_archivo_dialogo, guardar_archivo_dialogo, seleccionar_carpeta_dialogo
from app_paths import CONFIG_FILE, DATA_DIR, obtener_device_id
from tareas_seguras import ejecutar_en_hilo
from config_nube import (cargar_bancos, guardar_bancos, cargar_cuenta_grifo,
                         guardar_cuenta_grifo, clave_existe_en_nube,
                         cargar_alerta_aceite_caja_km, guardar_alerta_aceite_caja_km,
                         cargar_rclone_sync, registrar_rclone_sync, borrar_rclone_sync,
                         guardar_rclone_token, obtener_rclone_token, borrar_rclone_token)

# 🌍 Todos los «abrir PDF» preguntan: Computadora / Teléfono / Multifuncional
try:
    from cargar_documento import instalar_selector_global
    instalar_selector_global()
except Exception as _e_selector:
    print("Aviso - selector de documentos:", _e_selector)

if sys.platform == "win32":
    import ctypes

try:
    from PIL import Image
    RESAMPLE_FILTER = getattr(Image, "Resampling", Image).LANCZOS if hasattr(Image, "Resampling") else getattr(Image, "LANCZOS", Image.ANTIALIAS)
    PIL_DISPONIBLE = True
except ImportError:
    PIL_DISPONIBLE = False
    RESAMPLE_FILTER = None

try:
    from validacion_licencia import comprobar_acceso
except ImportError:
    comprobar_acceso = None

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

# =========================================================
# MULTIPLATAFORMA: Ocultar consola solo en Windows
# =========================================================
if sys.platform == "win32":
    try:
        hwnd_cmd = ctypes.windll.kernel32.GetConsoleWindow()
        if hwnd_cmd:
            ctypes.windll.user32.ShowWindow(hwnd_cmd, 6)
    except Exception:
        pass


def _quitar_imagen_label(lbl):
    """Quita la imagen que muestra una CTkLabel.

    ⚠️ customtkinter NO limpia la imagen cuando recibe image=None (su
    _update_image() solo actúa si HAY imagen), así que al quitar un logo la
    vista previa seguía mostrando el anterior. Hay que limpiar la etiqueta Tk
    interna además de pasar image=None.
    """
    interior = getattr(lbl, "_label", None)
    if interior is not None:
        try:
            interior.configure(image="")
            return
        except Exception:
            pass
    try:
        lbl.configure(image="")
    except Exception:
        pass


def sincronizar_botones_pantalla_completa(ventana, activa=None):
    """Pone el mismo texto y color a TODOS los botones de pantalla completa.

    Recorre la ventana y actualiza cualquier widget marcado con
    '_boton_pantalla_completa = True' (el de la barra lateral y el del módulo
    de Nómina), así los dos botones nunca quedan desfasados.
    """
    if activa is None:
        activa = bool(getattr(ventana, "_pantalla_completa_activa", False))
    texto = "🗗 Salir de pantalla completa" if activa else "⛶ Pantalla completa"
    color = "#e67e22" if activa else "#34495e"
    hover = "#b9640f" if activa else "#2c3e50"
    pendientes = [ventana]
    while pendientes:
        widget = pendientes.pop()
        try:
            if getattr(widget, "_boton_pantalla_completa", False):
                widget.configure(text=texto, fg_color=color, hover_color=hover)
            pendientes.extend(widget.winfo_children())
        except Exception:
            pass
    return activa


def _ventana_raiz(ventana):
    """Sube por los 'master' hasta la ventana principal (Tk)."""
    actual = ventana
    try:
        while getattr(actual, "master", None) is not None:
            actual = actual.master
    except Exception:
        pass
    return actual


def _toplevels_visibles(padre):
    """Recorre el árbol y devuelve los Toplevel visibles (los módulos)."""
    encontrados = []
    try:
        hijos = padre.winfo_children()
    except Exception:
        return encontrados
    for w in hijos:
        try:
            if isinstance(w, tk.Toplevel):
                if w.winfo_exists() and w.winfo_viewable():
                    encontrados.append(w)
                continue
        except Exception:
            continue
        encontrados.extend(_toplevels_visibles(w))
    return encontrados


def ventana_al_frente(root):
    """Ventana que está DELANTE: el módulo o diálogo que el usuario tiene a la vista."""
    if root is None:
        return None
    # 1) Orden de apilamiento REAL del sistema (de abajo hacia arriba). Sirve
    #    aunque el módulo se cree dentro de un frame y no sea hijo directo.
    try:
        orden = list(root.tk.splitlist(root.tk.eval("wm stackorder %s" % root._w)))
    except Exception:
        orden = []
    for nombre in reversed(orden):
        if nombre == str(root._w):
            continue
        try:
            w = root.nametowidget(nombre)
        except Exception:
            continue
        try:
            if w.winfo_exists() and w.winfo_viewable():
                return w
        except Exception:
            continue
    # 2) Respaldo: el último Toplevel visible del árbol
    try:
        visibles = _toplevels_visibles(root)
        if visibles:
            return visibles[-1]
    except Exception:
        pass
    return root


def alternar_pantalla_completa(ventana, boton=None):
    """Alterna la ventana entre pantalla completa y su tamaño normal.

    El estado se guarda en la propia ventana ('_pantalla_completa_activa') para
    que la barra lateral y los módulos (por ejemplo Nómina) compartan el mismo
    estado y no se desincronicen. Devuelve True si quedó en pantalla completa.
    """
    activa = bool(getattr(ventana, "_pantalla_completa_activa", False))
    try:
        if activa:
            try:
                ventana.attributes("-fullscreen", False)
            except Exception:
                pass
            try:
                ventana.update_idletasks()
            except Exception:
                pass
            geometria = getattr(ventana, "_geometria_previa", "")
            if geometria:
                try:
                    ventana.geometry(geometria)
                except Exception:
                    pass
            # La ventana PRINCIPAL siempre trabaja maximizada; un MÓDULO vuelve a
            # su tamaño anterior (si no, al salir con Escape queda gigante).
            if ventana is _ventana_raiz(ventana):
                maximizar_ventana(ventana)
            ventana._pantalla_completa_activa = False
            accion_barra = getattr(ventana, "_alternar_barra_lateral", None)
            if callable(accion_barra):
                try:
                    accion_barra(False)
                except Exception as e:
                    print("Aviso - barra lateral:", e)
        else:
            try:
                ventana._geometria_previa = ventana.geometry()
            except Exception:
                ventana._geometria_previa = ""
            try:
                ventana.attributes("-fullscreen", True)
            except Exception:
                # macOS / Linux: respaldo por geometría si -fullscreen no está soportado
                ancho = ventana.winfo_screenwidth()
                alto = ventana.winfo_screenheight()
                ventana.geometry("%dx%d+0+0" % (ancho, alto))
            ventana._pantalla_completa_activa = True
            # En un módulo (ventana secundaria) Escape la devuelve a su tamaño
            # normal: la barra lateral de la ventana principal queda detrás.
            if ventana is not _ventana_raiz(ventana):
                try:
                    ventana.bind("<Escape>", lambda _e, v=ventana: alternar_pantalla_completa(v))
                except Exception:
                    pass
        # Los botones del sistema se ocultan en pantalla completa para ganar espacio
        accion_barra = getattr(ventana, "_alternar_barra_lateral", None)
        if callable(accion_barra):
            try:
                accion_barra(bool(getattr(ventana, "_pantalla_completa_activa", False)))
            except Exception as e:
                print("Aviso - barra lateral:", e)
        # 🪟 El módulo que está ADELANTE se estira al área visible al entrar en
        # pantalla completa y vuelve a su tamaño al salir.
        accion_modulo = getattr(ventana, "_alternar_modulo_pantalla", None)
        if callable(accion_modulo):
            try:
                accion_modulo(bool(getattr(ventana, "_pantalla_completa_activa", False)))
            except Exception as e:
                print("Aviso - módulo en pantalla completa:", e)
    except Exception as e:
        print("Aviso - Pantalla completa:", e)

    activa = bool(getattr(ventana, "_pantalla_completa_activa", False))
    if boton is not None and not getattr(boton, "_boton_pantalla_completa", False):
        try:
            boton.configure(text="🗗 Salir de pantalla completa" if activa else "⛶ Pantalla completa",
                            fg_color="#e67e22" if activa else "#34495e",
                            hover_color="#b9640f" if activa else "#2c3e50")
        except Exception:
            pass
    raiz = _ventana_raiz(ventana)
    sincronizar_botones_pantalla_completa(ventana, activa)
    return sincronizar_botones_pantalla_completa(raiz, activa)


def _sumar_meses_fecha(fecha_txt, meses):
    """Suma MESES de calendario a una fecha DD/MM/AAAA."""
    import calendar as _cal
    try:
        dt = datetime.strptime(str(fecha_txt).strip(), "%d/%m/%Y")
        total = (dt.month - 1) + int(meses)
        anio = dt.year + total // 12
        mes = total % 12 + 1
        dia = min(dt.day, _cal.monthrange(anio, mes)[1])
        return dt.replace(year=anio, month=mes, day=dia).strftime("%d/%m/%Y")
    except Exception:
        return ""


def _ultima_fecha_valida(*fechas):
    """Devuelve la fecha DD/MM/AAAA más reciente de las indicadas.

    Ignora las vacías o mal escritas. Se usa para leer el último cambio de
    aceite aunque haya quedado en 'fec_aceite' o en 'fecha_ultimo_aceite'
    (las dos columnas guardan lo mismo; si alguna quedó vieja, manda la nueva).
    """
    mejor = None
    for valor in fechas:
        texto = str(valor or "").strip()
        if not texto:
            continue
        try:
            dt = datetime.strptime(texto, "%d/%m/%Y")
        except Exception:
            continue
        if mejor is None or dt > mejor:
            mejor = dt
    return mejor.strftime("%d/%m/%Y") if mejor else ""



def maximizar_ventana_seguro(ventana):
    """Maximiza una ventana de forma compatible con Windows y macOS.

    En Windows se usa 'zoomed' (respeta la barra de tareas); en macOS/Linux se
    cubre la pantalla con geometry(), porque allí 'zoomed' no existe.
    """
    try:
        if sys.platform == "win32":
            try:
                ventana.state("zoomed")
                return True
            except Exception:
                pass
        ancho = ventana.winfo_screenwidth()
        alto = ventana.winfo_screenheight()
        # En macOS se deja espacio a la barra de menú (igual que el resto del programa)
        if sys.platform == "darwin":
            ventana.geometry("%dx%d+0+0" % (ancho, alto - 30))
        else:
            ventana.geometry("%dx%d+0+0" % (ancho, alto))
        return True
    except Exception as error:
        print("Aviso - maximizar ventana:", error)
        return False


def ventana_esta_maximizada(ventana):
    """¿La ventana está maximizada? (compatible con Windows y macOS)."""
    try:
        if sys.platform == "win32":
            return str(ventana.state()) == "zoomed"
        ancho = ventana.winfo_width()
        alto = ventana.winfo_height()
        return (ancho >= ventana.winfo_screenwidth() - 8
                and alto >= ventana.winfo_screenheight() - 8)
    except Exception:
        return False


def maximizar_ventana(ventana):
    """Maximiza la ventana de forma nativa según el sistema operativo."""
    try:
        if sys.platform == "win32":
            ventana.state("zoomed")
        elif sys.platform == "darwin":  # macOS no soporta -zoomed
            ventana.update_idletasks()
            w = ventana.winfo_screenwidth()
            h = ventana.winfo_screenheight()
            ventana.geometry(f"{w}x{h-30}+0+0")
        else:  # Linux
            try:
                ventana.attributes("-zoomed", True)
            except Exception:
                ventana.state("zoomed")
    except Exception:
        try:
            w = ventana.winfo_screenwidth()
            h = ventana.winfo_screenheight()
            ventana.geometry(f"{w}x{h}+0+0")
        except Exception:
            pass


def instalar_manejador_dock_mac(root, callback):
    """macOS: hace que el clic en el icono del Dock vuelva a mostrar las ventanas.

    En macOS Tk responde NO a "applicationShouldHandleReopen:" (ver
    tkMacOSXWindowEvent.c) y delega todo en un comando Tcl llamado
    ::tk::mac::ReopenApplication. Si ese comando NO existe, Tk no hace
    absolutamente nada: la ventana minimizada se queda en el Dock y el clic
    en el icono del programa no responde. Aquí registramos ese comando
    apuntando a nuestro propio manejador para que sí restaure la ventana.
    Devuelve True si el manejador quedó instalado.
    """
    if sys.platform != "darwin":
        return False
    try:
        # El namespace ::tk::mac existe en macOS, pero lo aseguramos por si acaso
        root.tk.eval("namespace eval ::tk::mac {}")
    except Exception:
        pass
    try:
        root.createcommand("::tk::mac::ReopenApplication", callback)
        return True
    except Exception:
        return False


def ruta_recurso(ruta_relativa):
    """Ruta absoluta válida en desarrollo y compilado (.exe / .app)."""
    try:
        ruta_base = sys._MEIPASS
    except Exception:
        ruta_base = os.path.abspath(".")
    return os.path.normpath(os.path.join(ruta_base, ruta_relativa))


def _contexto_ssl_seguro():
    """Contexto SSL que funciona en Windows y macOS.

    En macOS, Python (instalado desde python.org o dentro de un .app de
    PyInstaller) no tiene el bundle de certificados raíz y urllib lanza:
        CERTIFICATE_VERIFY_FAILED: unable to get local issuer certificate
    Por eso usamos certifi (incluido con 'requests'), que trae su propio
    bundle de CAs. Si certifi no está disponible, se desactiva la
    verificación como último recurso.
    """
    try:
        import certifi
        return ssl.create_default_context(cafile=certifi.where())
    except Exception:
        try:
            return ssl._create_unverified_context()
        except AttributeError:
            ctx = ssl.create_default_context()
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
            return ctx


# =========================================================
# FUNCIONES GLOBALES DE RCLONE (Sincronización Silenciosa)
# =========================================================
# =========================================================
# 🔗 RCLONE: VINCULACION DE GOOGLE DRIVE (Windows y macOS)
# =========================================================
PUERTO_AUTH_RCLONE = 53682        # puerto que usa rclone para el inicio de sesion de Google


def _rclone_puerto_ocupado(texto):
    """¿El error de rclone es porque el puerto de vinculación estaba ocupado?"""
    t = str(texto or "").lower()
    pistas = ("bind", "socket address", "dirección de socket", "direccion de socket",
              "only one usage", "solo se permite un uso", "already in use", "en uso",
              str(PUERTO_AUTH_RCLONE))
    return any(pista in t for pista in pistas)


def _nombre_proceso(pid):
    """Nombre del proceso con ese PID ('' si no se puede averiguar)."""
    try:
        if sys.platform == "win32":
            salida = subprocess.run(["tasklist", "/FI", "PID eq %s" % pid, "/FO", "CSV", "/NH"],
                                    capture_output=True, text=True, encoding="utf-8", errors="replace",
                                    creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0)).stdout or ""
            primera = salida.strip().splitlines()[0] if salida.strip() else ""
            return primera.split('","')[0].strip('"').strip().lower() if primera.startswith('"') else ""
        salida = subprocess.run(["ps", "-p", str(pid), "-o", "comm="], capture_output=True,
                                text=True, encoding="utf-8", errors="replace").stdout or ""
        return os.path.basename(salida.strip()).lower()
    except Exception:
        return ""


def _cerrar_proceso(pid):
    """Cierra el proceso con ese PID probando todas las vías disponibles.

    En Windows 'taskkill' no siempre puede (Acceso denegado con procesos
    elevados); 'wmic ... delete' sí suele lograrlo. Devuelve True si se cerró.
    """
    oculto = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
    ordenes = []
    if sys.platform == "win32":
        ordenes.append(["taskkill", "/F", "/PID", str(pid)])
        ordenes.append(["wmic", "process", "where", "processid=%s" % pid, "delete"])
    else:
        ordenes.append(["kill", "-9", str(pid)])
    for orden in ordenes:
        try:
            resultado = subprocess.run(orden, capture_output=True, creationflags=oculto)
            if getattr(resultado, "returncode", 1) == 0:
                return True
        except Exception:
            continue
    return False


def _matar_proceso(proceso):
    """Termina el proceso lanzado (si sigue vivo)."""
    try:
        if proceso is None or proceso.poll() is not None:
            return
    except Exception:
        return
    try:
        proceso.terminate()
        proceso.wait(timeout=8)
        return
    except Exception:
        pass
    try:
        proceso.kill()
    except Exception:
        pass
    try:
        _cerrar_proceso(proceso.pid)
    except Exception:
        pass


def liberar_puerto_rclone(puerto=PUERTO_AUTH_RCLONE, agresivo=False):
    """Cierra el RCLONE que quedó usando el puerto de vinculación.

    Cuando un intento anterior de vinculación deja un rclone vivo (o el navegador
    no cierra el proceso), el puerto sigue ocupado y el siguiente intento falla con
    "bind: Only one usage of each socket address". Aquí se cierra ese rclone.

    Seguridad: si el puerto lo ocupa OTRO programa, no se toca; se informa para que
    el usuario lo cierre. Devuelve el texto de lo que se hizo ('' si estaba libre).
    """
    cerrados, ajenos, sin_permiso = [], [], []
    crear_oculto = getattr(subprocess, "CREATE_NO_WINDOW", 0) if sys.platform == "win32" else 0
    pids = set()
    try:
        if sys.platform == "win32":
            salida = subprocess.run(["netstat", "-ano", "-p", "TCP"], capture_output=True, text=True,
                                    encoding="utf-8", errors="replace",
                                    creationflags=crear_oculto).stdout or ""
            for linea in salida.splitlines():
                partes = linea.split()
                if len(partes) >= 5 and partes[0].upper() == "TCP" and partes[1].endswith(":" + str(puerto)):
                    pids.add(partes[-1])
        else:
            salida = subprocess.run(["lsof", "-ti", "tcp:%d" % puerto], capture_output=True,
                                    text=True, encoding="utf-8", errors="replace").stdout or ""
            pids.update(salida.split())
    except Exception as e:
        print("Aviso - buscando el proceso del puerto de rclone:", e)

    for pid in pids:
        if not (pid.isdigit() and pid != "0"):
            continue
        nombre = _nombre_proceso(pid)
        if nombre and "rclone" not in nombre and not agresivo:
            ajenos.append("%s (PID %s)" % (nombre, pid))
            continue
        if _cerrar_proceso(pid):
            cerrados.append("%s (PID %s)" % (nombre or "rclone", pid))
        else:
            sin_permiso.append("%s (PID %s)" % (nombre or "proceso", pid))

    if not cerrados and agresivo:
        # Ultimo recurso: cerrar todos los rclone que hayan quedado abiertos
        try:
            if sys.platform == "win32":
                subprocess.run(["taskkill", "/F", "/IM", "rclone.exe"], capture_output=True,
                               creationflags=crear_oculto)
            else:
                subprocess.run(["pkill", "-f", "rclone"], capture_output=True)
            cerrados.append("todos los procesos rclone")
        except Exception as e:
            print("Aviso - cerrando rclone:", e)

    partes = []
    if cerrados:
        partes.append("se cerró " + ", ".join(cerrados))
    if ajenos:
        partes.append("el puerto %d lo usa otro programa: %s (ciérrelo e intente de nuevo)"
                      % (puerto, ", ".join(ajenos)))
    if sin_permiso:
        partes.append("no se pudo cerrar %s (ejecute el sistema como administrador o reinicie el equipo)"
                      % ", ".join(sin_permiso))
    return " | ".join(partes)


def vincular_rclone_drive(cmd_rclone, argumentos_config, remote, kwargs=None, segundos=300):
    """Vincula Google Drive con rclone cuidando el puerto de autenticación.

    1. Libera el puerto 53682 de cualquier rclone que haya quedado de un intento
       anterior (si el puerto lo usa otro programa, no se toca y se informa).
    2. Ejecuta 'rclone config create' con un tiempo máximo.
    3. Si falla por el puerto, lo libera y reintenta una vez.
    4. Pase lo que pase, NO deja el proceso de rclone vivo: es lo que dejaba el
       puerto ocupado y rompía la siguiente vinculación.
    """
    # Las opciones se combinan una sola vez (antes "creationflags" se pasaba dos veces
    # y Popen fallaba con "got multiple values for keyword argument").
    opciones = {k: v for k, v in dict(kwargs or {}).items() if k != "creationflags"}
    if sys.platform == "win32":
        # Ventana de consola oculta; si el llamador ya la definio, se respeta
        opciones["creationflags"] = dict(kwargs or {}).get(
            "creationflags", getattr(subprocess, "CREATE_NO_WINDOW", 0))

    def ejecutar():
        orden = [cmd_rclone, *(argumentos_config or []), "config", "create", remote, "drive",
                 "scope", "drive"]
        try:
            proceso = subprocess.Popen(orden, stdout=subprocess.PIPE, stderr=subprocess.PIPE, text=True,
                                       encoding="utf-8", errors="replace", **opciones)
        except Exception as e:
            return subprocess.CompletedProcess(orden, 1, "", "No se pudo ejecutar rclone: %s" % e)
        try:
            salida, error = proceso.communicate(timeout=segundos)
            return subprocess.CompletedProcess(orden, proceso.returncode, salida or "", error or "")
        except subprocess.TimeoutExpired:
            return subprocess.CompletedProcess(orden, 1, "", "El inicio de sesión tardó demasiado "
                                                                  "(se cerró rclone; vuelva a intentarlo).")
        finally:
            _matar_proceso(proceso)

    liberado = liberar_puerto_rclone()
    if liberado:
        print("Rclone: antes de vincular ->", liberado)
    resultado = ejecutar()
    if resultado.returncode != 0 and _rclone_puerto_ocupado(getattr(resultado, "stderr", "")):
        liberado2 = liberar_puerto_rclone(agresivo=True)
        print("Rclone: el puerto estaba ocupado; se reintenta ->", liberado2 or "sin procesos que cerrar")
        resultado = ejecutar()
    liberar_puerto_rclone()
    return resultado


def obtener_comando_rclone():
    """Detecta rclone en Windows, macOS (Intel y Apple Silicon) y Linux."""
    nombre_ejecutable = "rclone.exe" if sys.platform == "win32" else "rclone"
    
    if hasattr(sys, '_MEIPASS'):
        ruta_bundle = os.path.join(sys._MEIPASS, nombre_ejecutable)
        if os.path.exists(ruta_bundle):
            return ruta_bundle
            
    ruta_local = os.path.join(os.path.dirname(os.path.abspath(__file__)), nombre_ejecutable)
    if os.path.exists(ruta_local):
        return ruta_local

    en_path = shutil.which("rclone")
    if en_path:
        return en_path

    if sys.platform != "win32":
        rutas_unix = [
            "/opt/homebrew/bin/rclone",      # Mac Apple Silicon (M1/M2/M3/M4)
            "/usr/local/bin/rclone",         # Mac Intel / Linux local
            "/opt/local/bin/rclone",         # MacPorts
            os.path.expanduser("~/.local/bin/rclone"),
            "/usr/bin/rclone"
        ]
        for r in rutas_unix:
            if os.path.exists(r):
                return r
                
    return "rclone"


# =========================================================
# CONFIG Y TOKEN DE RCLONE COMPARTIDO (cifrado en Supabase)
# =========================================================
_config_rclone_asegurada = False


def _ruta_config_rclone_por_defecto():
    """Mejor intento de la ruta de config que rclone usa por defecto."""
    if sys.platform == "win32":
        base = os.environ.get("APPDATA", os.path.join(os.path.expanduser("~"), "AppData", "Roaming"))
        return os.path.join(base, "rclone", "rclone.conf")
    return os.path.expanduser("~/.config/rclone/rclone.conf")


def _asegurar_config_rclone():
    """Devuelve la ruta del rclone.conf que controla la app (en DATA_DIR).

    La primera vez, si ya existía un enlace hecho con el rclone.conf por defecto,
    lo copiamos para no perder la cuenta ya vinculada.
    """
    global _config_rclone_asegurada
    ruta = DATA_DIR / "rclone.conf"
    try:
        ruta.parent.mkdir(parents=True, exist_ok=True)
    except Exception:
        pass
    if not _config_rclone_asegurada:
        _config_rclone_asegurada = True
        if not ruta.exists():
            origen = _ruta_config_rclone_por_defecto()
            if origen and os.path.exists(origen):
                try:
                    shutil.copy2(origen, str(ruta))
                except Exception:
                    pass
    return str(ruta)


def _argumentos_config_rclone():
    """Flags globales para que rclone use siempre nuestro rclone.conf."""
    return ["--config", _asegurar_config_rclone()]


def sincronizar_token_rclone_local():
    """Descarga el token compartido (cifrado) desde Supabase y, si es válido y
    distinto, lo escribe en el rclone.conf local. Así los equipos esclavos ven
    los mismos archivos de Google Drive sin volver a vincular la cuenta."""
    try:
        texto = obtener_rclone_token()
        if not texto:
            return False
        ruta = _asegurar_config_rclone()
        actual = ""
        if os.path.exists(ruta):
            try:
                with open(ruta, "r", encoding="utf-8") as f:
                    actual = f.read()
            except Exception:
                pass
        if texto == actual:
            return False
        with open(ruta, "w", encoding="utf-8") as f:
            f.write(texto)
        return True
    except Exception:
        return False


def subir_token_rclone_nube():
    """Lee el rclone.conf local y lo sube cifrado a Supabase. Solo lo invoca el
    equipo propietario del enlace Rclone."""
    try:
        ruta = _asegurar_config_rclone()
        if not os.path.exists(ruta):
            return False
        with open(ruta, "r", encoding="utf-8") as f:
            texto = f.read()
        if not texto.strip():
            return False
        guardado = guardar_rclone_token(texto)
        # Se publica también la IDENTIDAD de las cuentas (remote -> huella estable,
        # sin el access_token que rclone renueva cada hora). Así los demás equipos
        # verifican que usan la misma cuenta sin depender del token.
        try:
            from politica_almacenamiento import identidad_local_actual
            from config_nube import actualizar_cuenta_remotos
            actualizar_cuenta_remotos(identidad_local_actual(), obtener_device_id())
        except Exception:
            pass
        return guardado
    except Exception:
        return False


def normalizar_ruta_local(ruta):
    """Convierte rutas locales a una ruta válida del sistema actual.

    Si la configuración guarda una ruta absoluta de Windows (ej: C:\\Users\\...
    o C:/Users/...) y el programa corre en macOS/Linux, esa ruta no existe y
    debe ignorarse (el usuario elegirá una carpeta válida en cada equipo).
    """
    if not ruta:
        return ""
    ruta = ruta.strip()
    if sys.platform != "win32":
        # Detectar prefijo de unidad de Windows (C:, D:, ...) sin importar el separador
        if len(ruta) >= 2 and ruta[1] == ":" and ruta[0].isalpha():
            return ""
        # Normalizar separadores de ruta para el sistema actual
        ruta = ruta.replace("\\", "/")
    return ruta


def _carpeta_archivos_programa(ruta_drive=""):
    """Carpeta donde se guardan los archivos generados por el programa.
    Usa la ruta_drive configurada si es válida y escribible; si no, la carpeta
    del programa. Es el mismo lugar donde se guardan cobranzas, órdenes, etc."""
    ruta = normalizar_ruta_local(ruta_drive or "")
    if ruta:
        ruta = os.path.expanduser(ruta)
        if os.path.isdir(ruta):
            try:
                prueba = os.path.join(ruta, ".escritura_programa")
                with open(prueba, "w", encoding="utf-8") as f:
                    f.write("x")
                os.remove(prueba)
                return ruta
            except Exception:
                pass
    return os.path.dirname(os.path.abspath(__file__))


def guardar_logo_en_programa(ruta_origen, ruta_drive=""):
    """Copia el logo a la carpeta de archivos del programa y devuelve la ruta
    canónica. Así el logo vive junto a los demás archivos (se sincroniza con la
    nube) y no depende de una ruta externa temporal."""
    try:
        if not ruta_origen or not os.path.isfile(ruta_origen):
            return ruta_origen or ""
        # 🔒 Política de almacenamiento: sin autorización no se copia ningún archivo
        try:
            from politica_almacenamiento import puede_guardar_archivos
            if not puede_guardar_archivos()[0]:
                return ruta_origen
        except ImportError:
            pass
        carpeta = _carpeta_archivos_programa(ruta_drive)
        ext = os.path.splitext(ruta_origen)[1].lower()
        if ext not in (".png", ".jpg", ".jpeg"):
            ext = ".png"
        destino = os.path.join(carpeta, f"logo_encabezado{ext}")
        if os.path.abspath(ruta_origen) == os.path.abspath(destino):
            return destino
        shutil.copy2(ruta_origen, destino)
        return destino
    except Exception:
        return ruta_origen or ""


def cargar_configuracion_general():
    config = {
        "ruta_drive": "",
        "rclone_remote": "gdrive:",
        "rclone_ruta_nube": "BLACK RIDERS - SISTEMA",
        "impresora": "",
        "simbolo_moneda": "S/.",
        "formato_numero": "1,000.00",
        "formato_fecha": "DD/MM/AAAA",
        "cuentas_bancarias": [],
        "cuenta_grifo_pagos": "",
        "ruc_empresa": "",
        "razon_social_empresa": "",
        "domicilio_fiscal_empresa": "",
        "igv_porcentaje": "0",
        "detraccion_porcentaje": "4",
        "detraccion_umbral": "400",
        "renta_mensual_porcentaje": "0",
        "renta_anual_porcentaje": "0",
        "regimen_empresa": "MYPE Tributario",
        "proveedor_fe": "Nubefact",
        "url_api_fe": "",
        "token_api_fe": "",
        "ultimo_factura": "F001-0",
        "ultimo_boleta": "B001-0",
        "ultimo_recibo": "E001-0",
        "usuario_sol": "",
        "clave_sol": "",
        "client_id_sire": "",
        "client_secret_sire": "",
        "2fa_metodo": "Inactivo",
        "tel_bot_token": "",
        "tel_chat_id": "",
        "email_smtp": "smtp.gmail.com",
        "email_port": "587",
        "email_user": "",
        "email_pass": "",
        "email_dest": "",
        "twi_sid": "",
        "twi_token": "",
        "twi_from": "",
        "twi_to": "",
        "dias_alerta_vencimiento": "30",
        "alerta_aceite_km": "5000",
        "alerta_aceite_meses": "6",
        "alerta_aceite_caja_km": "40000",
    "alerta_gas_km": "10000",
    "alerta_neumaticos_km": "50000",
    "ia_qwen_api_key": "",
    "ia_qwen_modelo": "",
        "alerta_mantenimiento_general_km": "10000",
        "color_menu_fondo": "#1a252c",
        "color_menu_btn": "#1f538d",
        "color_menu_hover": "#163b65",
        "color_menu_texto": "white",
        # 🖨️ Escáner de comprobantes (WIA + OCR) — propio de cada equipo
        "escaner_dispositivo": "", "escaner_dpi": "300", "escaner_color": "Escala de grises",
        "escaner_origen": "Cristal (una página a la vez)", "escaner_paginas": "1",
        "escaner_ocr": "Sí", "escaner_idioma_ocr": "Automático", "escaner_optimizar": "Sí",
        "escaner_modo": "Automático (sin ventanas)", "escaner_carpeta": "",
        "orden_operativos": ["clientes", "ordenes_cliente", "cronograma", "ordenes", "proveedores", "flota", "planificacion_despacho", "choferes", "asistencia_gps"],
        "orden_finanzas": ["ventas", "compras", "libro_diario", "libro_mayor", "impuestos", "cobranza", "dashboard", "banco", "cuentas", "nomina"],
        "orden_ajustes": ["configuracion", "usuarios", "bitacora"]
    }
    try:
        if os.path.exists(str(CONFIG_FILE)):
            with open(str(CONFIG_FILE), "r", encoding="utf-8") as f:
                config.update(json.load(f))
    except Exception:
        pass
    # Los datos bancarios y la cuenta del App Grifo viven en Supabase (nube),
    # no en el archivo local. Solo se toma la nube como fuente de verdad cuando
    # la clave ya existe allí (así no se pisa el dato local durante la migración).
    try:
        if clave_existe_en_nube("cuentas_bancarias"):
            config["cuentas_bancarias"] = cargar_bancos()
        if clave_existe_en_nube("cuenta_grifo_pagos"):
            config["cuenta_grifo_pagos"] = cargar_cuenta_grifo()
    except Exception:
        pass
    # La sincronización en la nube (remote y carpeta de la nube) también vive en
    # Supabase: el PRIMER equipo que la registra queda como fuente de verdad
    # ("el de siempre") para todos. La carpeta LOCAL sigue siendo por equipo.
    try:
        sync = cargar_rclone_sync()
        if sync:
            if sync.get("rclone_remote"):
                config["rclone_remote"] = sync["rclone_remote"]
            if sync.get("rclone_ruta_nube"):
                config["rclone_ruta_nube"] = sync["rclone_ruta_nube"]
    except Exception:
        pass
    # El intervalo de aceite de caja es global: Supabase manda sobre cualquier
    # valor local anterior para que todos los usuarios vean el mismo límite.
    try:
        valor_caja_nube = cargar_alerta_aceite_caja_km()
        if valor_caja_nube:
            config["alerta_aceite_caja_km"] = valor_caja_nube
    except Exception:
        pass
    return config


def ejecutar_sincronizacion_silenciosa():
    """Ejecuta una copia bilateral sin bloquear el programa principal."""
    config = cargar_configuracion_general()
    local = os.path.expanduser(normalizar_ruta_local(config.get("ruta_drive", "")))
    remote = config.get("rclone_remote", "gdrive:").strip()
    nube = config.get("rclone_ruta_nube", "BLACK RIDERS - SISTEMA").strip()

    if not local or not remote or not nube or not os.path.exists(local):
        return

    # Asegura que el token compartido (del equipo propietario) esté en el
    # rclone.conf local antes de sincronizar.
    sincronizar_token_rclone_local()

    cmd = obtener_comando_rclone()
    args_cfg = _argumentos_config_rclone()
    ruta_remota = f"{remote}{nube}" if remote.endswith(":") else f"{remote}:{nube}"

    kwargs = {}
    if sys.platform == "win32":
        kwargs["creationflags"] = 0x08000000

    # Se excluyen los archivos basura de macOS (.DS_Store y AppleDouble "._"):
    # son miles de archivos que ralentizan muchísimo el listado y la sincronización.
    exclusiones = ["--exclude", ".DS_Store*", "--exclude", "._*"]

    # 🚧 PROTECCIÓN (migración a la nueva estructura de carpetas):
    # Mientras la NUBE todavía conserve las carpetas antiguas de la raíz
    # ('facturas_recibidas', 'comprobantes_egresos', etc.), NO se descarga nada:
    # la descarga volvería a crear en el disco los duplicados que se están
    # limpiando. Cuando la nube quede migrada esta comprobación no encuentra
    # esas carpetas y la sincronización vuelve a funcionar como siempre.
    CARPETAS_ANTIGUAS = {
        "facturas_recibidas", "facturas_emitidas", "comprobantes_egresos",
        "comprobantes_ingresos", "comprobantes_impuestos", "comprobantes_transferencias",
        "archivos_flota", "documentos_vehiculos", "ordenes_generadas", "ordenes_anuladas",
        "cobranzas_generadas", "soportes_pagos_terceros", "inspecciones_pdf",
        "inspecciones", "cartas_eventos", "amonestaciones", "formularios_proveedores",
        "pautas_eventos", "cotizaciones",
    }
    puede_descargar = True
    try:
        listado = subprocess.run(
            [cmd, *args_cfg, "lsf", ruta_remota, "--max-depth", "1", "--dirs-only"],
            capture_output=True, text=True, encoding="utf-8", errors="replace",
            timeout=120, **kwargs)
        presentes = {linea.strip().strip("/").lower()
                     for linea in (listado.stdout or "").splitlines() if linea.strip()}
        if presentes & CARPETAS_ANTIGUAS:
            puede_descargar = False
            print("[sync] La nube aún tiene carpetas de la estructura anterior: "
                  "no se descargan archivos para no recrear duplicados.")
    except Exception:
        # Si no se puede comprobar, es más seguro NO descargar.
        puede_descargar = False

    try:
        if puede_descargar:
            subprocess.run([cmd, *args_cfg, "copy", ruta_remota, local, "--update", "--quiet", *exclusiones], timeout=600, **kwargs)
        subprocess.run([cmd, *args_cfg, "copy", local, ruta_remota, "--update", "--quiet", *exclusiones], timeout=600, **kwargs)
    except Exception:
        pass


def lanzar_sync_background():
    threading.Thread(target=ejecutar_sincronizacion_silenciosa, daemon=True).start()


# =========================================================
# MUDANZA DE LA CARPETA DE ARCHIVOS (Configuración General)
# =========================================================
def _tamano_legible(bytes_):
    try:
        for unidad in ("B", "KB", "MB", "GB", "TB"):
            if bytes_ < 1024 or unidad == "TB":
                return "%.1f %s" % (bytes_, unidad)
            bytes_ /= 1024.0
    except Exception:
        pass
    return ""


def mudar_carpeta_archivos(ruta_actual, ruta_nueva, parent=None):
    """Si el usuario cambió la carpeta de archivos, avisa y traslada todo.

    Devuelve:
        True  -> se mudó correctamente (hay que guardar y reiniciar)
        False -> no cambió la carpeta (se sigue guardando normal)
        None  -> canceló o hubo un problema (NO se guarda nada)
    """
    from mover_carpeta_archivos import contar, mover_contenido

    actual = os.path.abspath(os.path.expanduser(normalizar_ruta_local(ruta_actual or "")))
    nueva = os.path.abspath(os.path.expanduser(normalizar_ruta_local(ruta_nueva or "")))

    if not nueva or os.path.normcase(actual) == os.path.normcase(nueva):
        return False
    if not actual or not os.path.isdir(actual):
        return False                      # no hay carpeta anterior: nada que mover

    archivos, carpetas = contar(actual)
    if archivos == 0 and carpetas == 0:
        return False                      # carpeta vacía: no se avisa ni se mueve

    # Tamaño aproximado (solo consulta de tamaños, es rápido)
    total_bytes = 0
    for raiz, _d, ficheros in os.walk(actual):
        for f in ficheros:
            try:
                total_bytes += os.path.getsize(os.path.join(raiz, f))
            except OSError:
                pass

    mensaje = (
        "⚠️  VA A CAMBIAR LA CARPETA DE ARCHIVOS\n\n"
        "  Carpeta actual:\n    %s\n\n"
        "  Carpeta nueva:\n    %s\n\n"
        "Se moverán TODAS las carpetas y archivos: %d archivos (%s).\n\n"
        "Si la carpeta nueva ya tiene archivos, se combinarán sin borrar nada.\n"
        "Al terminar se guardará la configuración y el programa se reiniciará solo.\n\n"
        "Consejo: si el programa está subiendo archivos a la nube, espere a que\n"
        "termine antes de mudar la carpeta.\n\n"
        "¿Desea continuar?"
        % (actual, nueva, archivos, _tamano_legible(total_bytes))
    )
    if not messagebox.askyesno("Mudar los archivos a la nueva ubicación", mensaje, parent=parent):
        return None

    # Ventana de progreso
    ventana = etiqueta = barra = None
    try:
        if parent is not None:
            ventana = ctk.CTkToplevel(parent)
            ventana.title("Mudando los archivos…")
            ventana.geometry("480x150")
            ventana.resizable(False, False)
            ventana.transient(parent)
            ventana.grab_set()
            ctk.CTkLabel(ventana, text="Moviendo archivos a la nueva carpeta…",
                         font=("Arial", 12, "bold")).pack(padx=20, pady=(18, 8), anchor="w")
            barra = ctk.CTkProgressBar(ventana, width=440)
            barra.set(0)
            barra.pack(padx=20, pady=(0, 8))
            etiqueta = ctk.CTkLabel(ventana, text="Preparando…", font=("Arial", 10),
                                    text_color="#555")
            etiqueta.pack(padx=20, anchor="w")
            ventana.update_idletasks()
            ventana.update()
    except Exception:
        ventana = None

    def _progreso(hechos, total, nombre):
        try:
            if barra is not None and total:
                barra.set(hechos / float(total))
            if etiqueta is not None:
                etiqueta.configure(text="%d de %d  ·  %s" % (hechos, total, str(nombre)[:40]))
            if ventana is not None:
                ventana.update_idletasks()
                ventana.update()
        except Exception:
            pass

    resultado = mover_contenido(actual, nueva, al_progreso=_progreso)
    try:
        if ventana is not None:
            ventana.destroy()
    except Exception:
        pass

    if not resultado.get("ok"):
        detalle = "\n".join(resultado.get("errores", [])[:8])
        messagebox.showerror(
            "No se pudieron mover todos los archivos",
            "%s\n\nArchivos movidos: %d\n\n%s\n\n"
            "NO se guardó la nueva carpeta. Cierre los programas que tengan esos "
            "archivos abiertos y vuelva a intentarlo."
            % (resultado.get("detalle", ""), resultado.get("archivos", 0), detalle),
            parent=parent)
        return None

    messagebox.showinfo(
        "Archivos movidos",
        "%s\n\nCarpetas creadas: %d\n\nAhora se guardará la configuración y el "
        "programa se reiniciará." % (resultado.get("detalle", ""),
                                     resultado.get("carpetas", 0)),
        parent=parent)
    return True


def reiniciar_programa():
    """Cierra y vuelve a abrir el programa (para aplicar la nueva carpeta)."""
    try:
        if getattr(sys, "frozen", False):
            argumentos = [sys.executable] + sys.argv[1:]
        else:
            argumentos = [sys.executable] + sys.argv
        os.execv(sys.executable, argumentos)
    except Exception as e:
        print("No se pudo reiniciar automáticamente:", e)
        try:
            import subprocess
            subprocess.Popen([sys.executable] + sys.argv)
        except Exception:
            pass
        os._exit(0)


def limpiar_basura_macos(ruta_drive="", borrar_nube=True):
    """Elimina los archivos basura de macOS (.DS_Store y ._*) de la carpeta local
    de este equipo y de la carpeta de la nube.

    Devuelve (ok, mensaje).
    """
    config = cargar_configuracion_general()
    local = os.path.expanduser(normalizar_ruta_local(ruta_drive or config.get("ruta_drive", "")))
    remote = str(config.get("rclone_remote", "") or "").strip()
    nube = str(config.get("rclone_ruta_nube", "") or "").strip()

    es_basura = lambda n: n.startswith(".DS_Store") or n.startswith("._")   # noqa: E731

    borrados_local = 0
    if local and os.path.isdir(local):
        for raiz, _carpetas, archivos in os.walk(local):
            for nombre in archivos:
                if es_basura(nombre):
                    try:
                        os.remove(os.path.join(raiz, nombre))
                        borrados_local += 1
                    except Exception:
                        pass

    lineas = [f"🧹 Limpieza de archivos basura de macOS (.DS_Store)",
              f"Carpeta local: {local or '(no configurada)'}",
              f"   Archivos eliminados en local: {borrados_local}"]

    if not borrar_nube or not remote or not nube:
        return True, "\n".join(lineas)

    cmd = obtener_comando_rclone()
    args_cfg = _argumentos_config_rclone()
    ruta_remota = f"{remote}{nube}" if remote.endswith(":") else f"{remote}:{nube}"
    kwargs = {}
    if sys.platform == "win32":
        kwargs["creationflags"] = 0x08000000

    # Si el equipo tiene filtros globales por variable de entorno (RCLONE_EXCLUDE),
    # la limpieza debe ignorarlos: si no, los archivos basura no se verían ni borrarían.
    entorno_limpio = {k: v for k, v in os.environ.items()
                      if k.upper() not in ("RCLONE_EXCLUDE", "RCLONE_EXCLUDE_FROM",
                                           "RCLONE_FILTER", "RCLONE_FILTER_FROM",
                                           "RCLONE_INCLUDE", "RCLONE_INCLUDE_FROM")}

    def _correr(args, timeout):
        return subprocess.run([cmd, *args_cfg, *args], capture_output=True, text=True,
                              encoding="utf-8", errors="replace", timeout=timeout,
                              env=entorno_limpio, **kwargs)

    try:
        previos = _correr(["lsf", ruta_remota, "--recursive", "--files-only",
                           "--include", ".DS_Store*", "--include", "._*"], 1800)
        cantidad = len([l for l in (previos.stdout or "").splitlines() if l.strip()])
    except Exception:
        cantidad = -1

    try:
        res = _correr(["delete", ruta_remota, "--include", ".DS_Store*", "--include", "._*",
                       "--drive-use-trash=false", "--fast-list", "--quiet"], 3600)
        if res.returncode != 0:
            detalle = (res.stderr or "").strip()[:250]
            return False, "\n".join(lineas + [f"Nube: no se pudo completar la limpieza.\n{detalle}"])
    except subprocess.TimeoutExpired:
        return False, "\n".join(lineas + ["Nube: la limpieza tardó demasiado (se puede repetir luego)."])
    except Exception as e:
        return False, "\n".join(lineas + [f"Nube: error al limpiar: {e}"])

    try:
        restantes = _correr(["lsf", ruta_remota, "--recursive", "--files-only",
                             "--include", ".DS_Store*", "--include", "._*"], 1800)
        quedan = len([l for l in (restantes.stdout or "").splitlines() if l.strip()])
    except Exception:
        quedan = -1

    if cantidad >= 0:
        lineas.append(f"   Archivos en la nube antes de limpiar: {cantidad}")
    lineas.append(f"   Archivos en la nube ahora: {quedan if quedan >= 0 else 'no se pudo verificar'}")
    lineas.append("✅ Limpieza terminada.")
    return True, "\n".join(lineas)


def verificar_sincronizacion_carpeta():
    """Comprueba que la carpeta local de este equipo esté REALMENTE enlazada con
    la nube del equipo principal (usando la cuenta de Rclone compartida).

    Devuelve (ok: bool, mensaje: str).
    """
    config = cargar_configuracion_general()
    local = os.path.expanduser(normalizar_ruta_local(config.get("ruta_drive", "")))
    remote = str(config.get("rclone_remote", "") or "").strip()
    nube = str(config.get("rclone_ruta_nube", "") or "").strip()

    if not local or not os.path.isdir(local):
        return False, ("No hay una carpeta local válida configurada.\n\n"
                       "Ve a Configuración del Sistema → 'Carpeta Local' y elígela.")
    if not remote or not nube:
        return False, "Falta el nombre del Remote o de la Carpeta de la Nube."

    # Asegura que el token del equipo principal esté en el rclone.conf local
    sincronizar_token_rclone_local()

    cmd = obtener_comando_rclone()
    args_cfg = _argumentos_config_rclone()
    ruta_remota = f"{remote}{nube}" if remote.endswith(":") else f"{remote}:{nube}"

    kwargs = {}
    if sys.platform == "win32":
        kwargs["creationflags"] = 0x08000000

    import time as _time
    inicio = _time.time()

    def _rclone(args, timeout):
        # encoding/errors explícitos: la salida de rclone puede traer caracteres que
        # no existen en cp1252 (Windows) y romper la lectura del resultado.
        return subprocess.run([cmd, *args_cfg, *args], capture_output=True, text=True,
                              encoding="utf-8", errors="replace",
                              timeout=timeout, **kwargs)

    # 1) La CUENTA responde (consulta de cuota: rápida)
    try:
        res_cuenta = _rclone(["about", remote], 45)
    except FileNotFoundError:
        return False, "Rclone no está instalado (o no se encontró) en este equipo."
    except subprocess.TimeoutExpired:
        return False, ("La cuenta de Google Drive no respondió a tiempo (45 s).\n\n"
                       "Revisa la conexión a Internet o ejecuta de nuevo la verificación.")
    except Exception as e:
        return False, f"No se pudo ejecutar Rclone:\n{e}"

    if res_cuenta.returncode != 0:
        detalle = (res_cuenta.stderr or "").strip()[:300]
        return False, ("La cuenta de Rclone configurada no responde correctamente.\n\n" + detalle)

    # 2) La CARPETA de la nube es accesible.
    #    Se prueban primero subcarpetas de la app (rápidas) y, si aún no existen,
    #    el listado de la carpeta raíz (lento si tiene muchísimos archivos).
    subcarpetas = ("facturas_recibidas", "comprobantes_egresos", "ordenes_generadas",
                   "facturas_emitidas", "cobranzas_generadas")
    total_visible = None
    for sub in subcarpetas:
        try:
            res = _rclone(["lsf", f"{ruta_remota}/{sub}", "--max-depth", "1", "--files-only"], 90)
        except subprocess.TimeoutExpired:
            continue
        except Exception:
            continue
        if res.returncode == 0:
            total_visible = len([l for l in (res.stdout or "").splitlines() if l.strip()])
            break

    if total_visible is None:
        try:
            res_raiz = _rclone(["lsf", ruta_remota, "--max-depth", "1", "--dirs-only"], 240)
        except subprocess.TimeoutExpired:
            transcurrido = int(_time.time() - inicio)
            return False, ("⏱️ La verificación no terminó a tiempo (la carpeta de la nube tiene "
                           f"muchísimos archivos y el listado es lento).\n\n"
                           f"La cuenta de Google Drive SÍ responde correctamente.\n"
                           f"Tiempo transcurrido: {transcurrido} s\n\n"
                           "Consejo: si la carpeta de la nube tiene miles de archivos basura "
                           "(.DS_Store), conviene limpiarlos; eso también acelera la sincronización.")
        except Exception as e:
            return False, f"No se pudo verificar la carpeta de la nube:\n{e}"
        if res_raiz.returncode != 0:
            detalle = (res_raiz.stderr or "").strip()[:300]
            return False, ("No se pudo acceder a la carpeta de la nube con la cuenta configurada.\n\n"
                           f"Nube: {ruta_remota}\n\n{detalle}")
        total_visible = len([l for l in (res_raiz.stdout or "").splitlines() if l.strip()])

    segundos = _time.time() - inicio
    detalle_cuota = ""
    try:
        for linea in (res_cuenta.stdout or "").splitlines():
            if linea.strip().lower().startswith(("used", "free")):
                detalle_cuota += f"\n{linea.strip()}"
    except Exception:
        detalle_cuota = ""

    return True, (f"✅ Carpeta local SINCRONIZADA con la nube del equipo principal.\n\n"
                  f"Carpeta local: {local}\n"
                  f"Nube: {ruta_remota}\n"
                  f"Elementos/enlaces visibles: {total_visible}\n"
                  f"Verificación en {segundos:.1f} s{detalle_cuota}")


# =========================================================
# SEGURIDAD: HASH DE CONTRASEÑAS (BCRYPT)
# =========================================================
def hash_password(password: str) -> str:
    return bcrypt.hashpw(password.encode("utf-8"), bcrypt.gensalt()).decode("utf-8")


def verify_password(password: str, hashed: str) -> bool:
    try:
        return bcrypt.checkpw(password.encode("utf-8"), hashed.encode("utf-8"))
    except Exception:
        return False


# =========================================================
# INICIALIZACIÓN DE TABLAS + MIGRACIÓN
# =========================================================
def inicializar_seguridad_db():
    conn = conectar_db(silencioso=True)
    if not conn:
        return
    try:
        with conn.cursor() as cursor:
            cursor.execute("""
            CREATE TABLE IF NOT EXISTS usuarios (
                id SERIAL PRIMARY KEY,
                usuario VARCHAR(255) UNIQUE NOT NULL,
                clave VARCHAR(255),
                clave_hash TEXT,
                rol VARCHAR(50) NOT NULL,
                permisos TEXT DEFAULT '{}',
                activo BOOLEAN DEFAULT TRUE,
                intentos_fallidos INTEGER DEFAULT 0
            )
            """)
            upgrades = [
                "ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS clave_hash TEXT",
                "ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS permisos TEXT DEFAULT '{}'",
                "ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS activo BOOLEAN DEFAULT TRUE",
                "ALTER TABLE usuarios ADD COLUMN IF NOT EXISTS intentos_fallidos INTEGER DEFAULT 0",
                "ALTER TABLE usuarios ALTER COLUMN clave DROP NOT NULL",
            ]
            for sql in upgrades:
                try:
                    cursor.execute(sql)
                except Exception:
                    conn.rollback()

            try:
                cursor.execute("SELECT id, clave FROM usuarios WHERE clave IS NOT NULL AND (clave_hash IS NULL OR clave_hash = '')")
                for uid, clave_plana in cursor.fetchall():
                    if clave_plana:
                        cursor.execute("UPDATE usuarios SET clave_hash = %s, clave = NULL WHERE id = %s", (hash_password(clave_plana), uid))
                conn.commit()
            except Exception:
                conn.rollback()

            cursor.execute("""
            CREATE TABLE IF NOT EXISTS bitacora_auditoria (
                id SERIAL PRIMARY KEY,
                fecha VARCHAR(20),
                hora VARCHAR(20),
                usuario VARCHAR(100),
                modulo VARCHAR(100),
                accion TEXT
            )
            """)
            cursor.execute("""
            CREATE TABLE IF NOT EXISTS configuracion_geocerca (
                id SERIAL PRIMARY KEY,
                latitud NUMERIC,
                longitud NUMERIC,
                radio NUMERIC,
                estado VARCHAR(20) DEFAULT 'Activo',
                nombre VARCHAR(150) DEFAULT '',
                actualizado_en TIMESTAMPTZ DEFAULT now()
            )
            """)
            cursor.execute("SELECT COUNT(*) FROM configuracion_geocerca")
            if cursor.fetchone()[0] == 0:
                cursor.execute("INSERT INTO configuracion_geocerca (latitud, longitud, radio, estado, nombre) "
                               "VALUES (-12.046374, -77.042793, 30.0, 'Activo', 'Ubicación 1')")

            cursor.execute("""
            CREATE TABLE IF NOT EXISTS registro_asistencia (
                id SERIAL PRIMARY KEY,
                placa VARCHAR(50),
                fecha VARCHAR(20),
                hora_entrada VARCHAR(20),
                hora_salida VARCHAR(20),
                estado VARCHAR(50)
            )
            """)
            conn.commit()
            # ⚙️ Aceite de caja: se aseguran las columnas desde el arranque para
            #    que Compras, Cronograma y el dashboard las encuentren aunque
            #    Flota Automotriz todavía no se haya abierto en este equipo.
            try:
                cursor.execute("""
                    ALTER TABLE flota_vehiculos
                    ADD COLUMN IF NOT EXISTS fec_aceite_caja VARCHAR(20) DEFAULT '',
                    ADD COLUMN IF NOT EXISTS km_ultimo_aceite_caja NUMERIC DEFAULT 0
                """)
                conn.commit()
            except Exception:
                conn.rollback()
    except Exception as e:
        print("Error inicializando seguridad y GPS:", e)
    finally:
        liberar_conexion(conn)


# 🪟 Instancia activa del sistema (para que otros módulos refresquen ventanas)
INSTANCIA_ACTIVA = None


def refrescar_dashboard_activo():
    """Recarga el panel de alertas del dashboard si el sistema está abierto.

    La usan los módulos (Flota, Compras, Cronograma) al guardar fechas y
    kilómetros de mantenimiento. Así el dashboard no sigue mostrando las
    alertas viejas aunque el módulo siga abierto.
    """
    instancia = INSTANCIA_ACTIVA
    if instancia is None:
        return
    try:
        instancia._programar_refresco_dashboard(forzar=True)
    except Exception as e:
        print("Aviso - refrescando el dashboard:", e)


# =========================================================
# 🪟 AYUDAS DE LAS VENTANAS DE MÓDULOS
# =========================================================
def traer_al_frente(ventana, retrasos=(60, 260, 700, 1150)):
    """Deja la ventana DELANTE de la principal.

    CustomTkinter oculta y vuelve a mostrar cada ventana nueva para pintar su
    barra de título (y a los 1000 ms reajusta el tamaño mínimo): esos ciclos
    hacían que la ventana quedara DETRÁS. Por eso se trae al frente varias
    veces, con un 'topmost' momentáneo que se suelta enseguida.
    """
    try:
        ventana._windows_set_titlebar_color = lambda *a, **k: None
    except Exception:
        pass

    def _soltar_topmost():
        try:
            if ventana.winfo_exists():
                ventana.attributes("-topmost", False)
        except Exception:
            pass

    creada = time.time()

    def _traer():
        try:
            if not ventana.winfo_exists():
                return
            # 🛡️ Si el usuario ya la minimizó, no se vuelve a mostrar…
            #    salvo que se haya minimizado sola al abrir (primeros 2 s).
            if str(ventana.state()) == "iconic":
                if time.time() - creada <= 2.0:
                    ventana.deiconify()
                    ventana.lift()
                    ventana.focus_force()
                return
            ventana.deiconify()
            ventana.lift()
            try:
                ventana.attributes("-topmost", True)
                ventana.after(450, _soltar_topmost)
            except Exception:
                pass
            ventana.focus_force()
        except Exception:
            pass

    for retardo in retrasos:
        try:
            ventana.after(retardo, _traer)
        except Exception:
            pass


def poner_ventana_en_barra_tareas(ventana):
    """En Windows, da a la ventana su propio botón en la barra de tareas."""
    if sys.platform != "win32":
        return
    try:
        import ctypes
        user32 = ctypes.windll.user32
        hwnd = user32.GetParent(ventana.winfo_id()) or ventana.winfo_id()
        GWL_EXSTYLE, WS_EX_APPWINDOW = -20, 0x00040000
        estilo = user32.GetWindowLongW(hwnd, GWL_EXSTYLE)
        user32.SetWindowLongW(hwnd, GWL_EXSTYLE, estilo | WS_EX_APPWINDOW)
        SWP = 0x0020 | 0x0002 | 0x0001 | 0x0004
        user32.SetWindowPos(hwnd, 0, 0, 0, 0, 0, SWP)
    except Exception:
        pass


METODOS_RECARGA_MODULOS = ('cargar_datos', 'cargar_datos_tabla', 'cargar_tabla', 'refrescar_datos', 'actualizar_tabla', 'recargar_datos', 'refrescar', 'cargar_vehiculos', 'cargar_clientes_tabla', 'cargar_proveedores_tabla', 'refrescar_saldos', 'cargar_datos_pagar', 'cargar_datos_cobrar', 'refrescar_tree', 'cargar_historial', 'cargar_datos_nc', 'cargar_historial_ordenes', 'cargar_registros', 'cargar_solicitudes_tab', 'cargar_datos_diario', 'cargar_datos_mayor', 'cargar_datos_db', 'cargar_kpis', 'cargar_categorias', 'cargar_combos', 'refrescar_transferencias', 'refrescar_tabla_categorias', 'cargar_datos_iniciales', 'cargar_matriz_asistencia', 'cargar_panel', 'cargar_tareas_tabla', 'cargar_inspecciones', 'cargar_empleados', 'cargar_asignaciones', 'cargar_rangos_viaje', 'cargar_unidades_cliente', 'cargar_clientes', 'refrescar_combos_globales', 'cargar_personas_reloj', 'cargar_flota_activa', 'cargar_papeletas', 'cargar_parte', 'cargar_rendiciones', 'cargar_zonas', 'cargar_vehiculos_tabla', 'cargar_ordenes', 'cargar_facturas', 'cargar_pagos_clientes', 'cargar_cobros', 'cargar_comprobantes', 'cargar_saldos', 'actualizar_conciliacion_banco', 'refrescar_proveedores')


def _acepta_reset_pagina(metodo):
    """¿El método de recarga acepta el argumento reset_pagina?"""
    try:
        import inspect
        return "reset_pagina" in inspect.signature(metodo).parameters
    except Exception:
        return False


def _buscar_metodos_recarga(objeto, encontrados, vistos, profundidad=0):
    """Busca los métodos de recarga dentro del módulo y sus pestañas.

    Entra también en los paneles internos (las pestañas) pero nunca en los
    widgets: sus métodos no recargan datos y son cientos.
    """
    if objeto is None or id(objeto) in vistos or profundidad > 2:
        return
    vistos.add(id(objeto))
    for nombre in dir(objeto):
        if nombre.startswith("_"):
            continue
        try:
            valor = getattr(objeto, nombre)
        except Exception:
            continue
        if callable(valor):
            if nombre in METODOS_RECARGA_MODULOS:
                encontrados.append(valor)
        elif not isinstance(valor, (str, bytes, int, float, bool, list, tuple, dict, set)):
            try:
                import tkinter as _tk
                if isinstance(valor, _tk.Misc):
                    continue
            except Exception:
                pass
            _buscar_metodos_recarga(valor, encontrados, vistos, profundidad + 1)



class ControlGeneralEventos:
    # =========================================================
    # 🛡️ VIGILANTE DE BLOQUEOS MODALES COLGADOS
    # =========================================================
    def _vigilar_bloqueos_colgados(self):
        """Suelta un bloqueo modal que quedó apuntando a una ventana inexistente.

        Al abrir y cerrar varias ventanas seguidas (por ejemplo al cancelar
        facturas) un bloqueo modal puede quedar apuntando a una ventana ya
        destruida: la aplicación sigue viva pero NO responde a los clics.
        Se da un margen de 3 revisiones para no molestar a los diálogos que
        recién se están abriendo.
        """
        try:
            actual = None
            try:
                actual = self.root.grab_current()
            except Exception:
                actual = None

            if actual is None:
                self._aviso_grab_veces = 0
            else:
                existe = visible = False
                try:
                    existe = bool(actual.winfo_exists())
                    visible = bool(actual.winfo_viewable())
                    # 🪟 Una ventana MINIMIZADA sigue "visible" para Tk, pero no se
                    #    puede usar: si tiene el bloqueo, la aplicación no responde.
                    try:
                        if str(actual.state()) == "iconic":
                            visible = False
                    except Exception:
                        pass
                except Exception:
                    existe = visible = False

                if not existe:
                    self._liberar_grab_colgado(actual)      # ventana destruida
                    self._aviso_grab_veces = 0
                elif not visible:
                    veces = getattr(self, "_aviso_grab_veces", 0) + 1
                    self._aviso_grab_veces = veces
                    if veces >= 3:                          # oculta por varios segundos
                        self._liberar_grab_colgado(actual)
                        self._aviso_grab_veces = 0
                else:
                    self._aviso_grab_veces = 0
        except Exception:
            pass
        try:
            self.root.after(1200, self._vigilar_bloqueos_colgados)
        except Exception:
            pass

    def _liberar_grab_colgado(self, ventana):
        """Suelta el bloqueo modal (sobre la ventana que lo tiene)."""
        liberado = False
        try:
            ventana.grab_release()
            liberado = True
        except Exception:
            liberado = False
        if not liberado:
            try:
                self.root.grab_release()
                liberado = True
            except Exception:
                pass
        if liberado:
            print("[Vigilante] se liberó un bloqueo modal colgado.")

    def __init__(self, root):
        global INSTANCIA_ACTIVA
        INSTANCIA_ACTIVA = self
        self.root = root
        self.root.title("SISTEMA DE CONTROL DE FLOTA AUTOMOTRIZ")
        self.root.protocol("WM_DELETE_WINDOW", self.confirmar_salida)
        self._avisos_error_mostrados = 0
        self._instalar_aviso_de_errores()
        # Al actualizar una instalación anterior, quitar credenciales que se
        # copiaban dentro del programa. En código fuente no hace nada.
        limpiar_credenciales_legadas()

        # 🍏 macOS: si el programa se minimiza, el clic en su icono del Dock debe
        # devolverlo a pantalla (ver instalar_manejador_dock_mac).
        self.login_en_pantalla = False
        self.dashboard_listo = False
        self.manejador_dock_mac = instalar_manejador_dock_mac(self.root, self.restaurar_ventanas_desde_dock)

        self.usuario_activo = "No autenticado"
        self.rol_activo = "Ninguno"
        self.permisos_activos = {}
        self.modulos_sistema = {
            "clientes": "👥 Gestión de Clientes",
            "ordenes_cliente": "📥 Órdenes de Cliente",
            "cronograma": "📅 Cronograma y Vencimientos",
            "ordenes": "📝 Órdenes de Servicio / Compra",
            "proveedores": "📦 Gestión de Proveedores",
            "flota": "🚙 Flota Automotriz",
            "planificacion_despacho": "🚚 Planificación de Despacho",
            "choferes": "👤 Control de Choferes",
            "asistencia_gps": "📍 Asistencia GPS (App)",
            "ventas": "💼 Ventas (Facturas y Cobros)",
            "compras": "🛒 Compras (Facturas y Pagos)",
            "libro_diario": "📖 Libro Diario General",
            "libro_mayor": "📊 Libro Mayor Analítico",
            "impuestos": "🧮 Cálculo de Impuestos",
            "cobranza": "💰 Cálculo de Cobranza",
            "dashboard": "📈 Dashboard Gerencial",
            "banco": "🏦 Banco (Saldos y Conciliación)",
            "cuentas": "📋 Cuentas por Cobrar / Pagar",
            "nomina": "🧾 Nómina y Asistencia",
            "configuracion": "⚙️ Configuración General",
            "usuarios": "🛠️ Configurar Usuarios",
            "bitacora": "📜 Bitácora de Auditoría",
            "inspeccion_vehicular": "🔍 Inspección Vehicular",
            "amonestaciones": "📋 Amonestaciones y Suspensiones",
            "contratos_actas": "📄 Contratos y Actas"
        }
        self.funciones_modulos = {
            "clientes": self.abrir_modulo_clientes,
            "ordenes_cliente": self.abrir_modulo_ordenes_cliente,
            "cronograma": self.abrir_modulo_cronograma,
            "ordenes": self.abrir_modulo_ordenes,
            "proveedores": self.abrir_modulo_proveedores,
            "flota": self.abrir_modulo_flota,
            "planificacion_despacho": self.abrir_modulo_planificacion_despacho,
            "choferes": self.abrir_modulo_choferes,
            "asistencia_gps": self.abrir_modulo_asistencia_gps,
            "ventas": self.abrir_modulo_ventas,
            "compras": self.abrir_modulo_compras,
            "libro_diario": self.abrir_modulo_libro_diario,
            "libro_mayor": self.abrir_modulo_libro_mayor,
            "impuestos": self.abrir_calculo_impuestos,
            "cobranza": self.abrir_modulo_cobranza,
            "dashboard": self.abrir_estadisticas_financiera,
            "banco": self.abrir_modulo_banco,
            "cuentas": self.abrir_modulo_cuentas,
            "nomina": self.abrir_modulo_nomina,
            "configuracion": self.abrir_configuracion_general,
            "usuarios": self.abrir_gestion_usuarios,
            "bitacora": self.abrir_modulo_bitacora,
            "inspeccion_vehicular": self.abrir_modulo_inspeccion_vehicular,
            "amonestaciones": self.abrir_modulo_amonestaciones,
            "contratos_actas": self.abrir_modulo_contratos_actas
        }
        self.root.withdraw()
        self.abrir_ventana_login()

    def _instalar_aviso_de_errores(self):
        """Registra y avisa cuando algo falla dentro de un botón o ventana.

        Sin esto, cualquier error en un botón (por ejemplo una función que no
        existe) se perdía en silencio: el usuario veía que "no hacía nada".
        """
        def _reportar(tipo, valor, traza):
            detalle = "".join(traceback.format_exception(tipo, valor, traza))
            try:
                with open(str(DATA_DIR / "error_aplicacion.log"), "a", encoding="utf-8") as archivo:
                    archivo.write(f"\n[{datetime.now():%Y-%m-%d %H:%M:%S}] {detalle}")
            except Exception:
                pass
            print(detalle)
            # No se saturan los avisos: se muestran los primeros 5 de la sesión
            if self._avisos_error_mostrados >= 5:
                return
            self._avisos_error_mostrados += 1
            try:
                messagebox.showerror(
                    "Error inesperado",
                    f"Ocurrió un error y la operación no se completó:\n\n{valor}\n\n"
                    "El detalle se guardó en 'error_aplicacion.log'.")
            except Exception:
                pass

        try:
            self.root.report_callback_exception = _reportar
        except Exception:
            pass

    def tiene_permiso(self, modulo_key):
        if self.rol_activo == "Super Administrador":
            return True
        return self.permisos_activos.get(modulo_key, False)

    # =======================================================
    # LOGIN SEGURO
    # =======================================================
    def _primer_entry(self, widget):
        """Primer campo de texto del acceso seguro (para no perder el foco)."""
        try:
            if isinstance(widget, (ctk.CTkEntry, tk.Entry)):
                return widget
            for hijo in widget.winfo_children():
                encontrado = self._primer_entry(hijo)
                if encontrado is not None:
                    return encontrado
        except Exception:
            pass
        return None

    def _traer_login_al_frente(self):
        """🔐 Mantiene el acceso seguro por encima de cualquier ventana abierta."""
        ventana = getattr(self, "v_login", None)
        try:
            if ventana is None or not ventana.winfo_exists():
                return
            enfocado = None
            try:
                actual = ventana.focus_get()
                if actual is not None and str(actual).startswith(str(ventana)):
                    enfocado = actual
            except Exception:
                enfocado = None
            if str(ventana.state()) == "iconic":
                ventana.deiconify()
            ventana.attributes("-topmost", True)
            ventana.lift()
            try:
                ventana.focus_force()
            except Exception:
                pass
            try:
                if enfocado is None or str(enfocado) == str(ventana):
                    enfocado = self._primer_entry(ventana)
                if enfocado is not None and enfocado.winfo_exists():
                    enfocado.focus_set()
            except Exception:
                pass
        except Exception:
            pass

    def _aviso_login(self, tipo, titulo, texto):
        """Muestra el aviso encima del acceso seguro y vuelve a subir el login."""
        ventana = getattr(self, "v_login", None)
        try:
            if ventana is not None and ventana.winfo_exists():
                ventana.attributes("-topmost", False)
        except Exception:
            pass
        try:
            opciones = {"parent": ventana} if ventana is not None else {}
            if str(tipo).lower() == "error":
                messagebox.showerror(titulo, texto, **opciones)
            else:
                messagebox.showinfo(titulo, texto, **opciones)
        finally:
            self._traer_login_al_frente()

    def abrir_ventana_login(self):
        self.v_login = ctk.CTkToplevel(self.root)
        self.login_en_pantalla = True
        self.v_login.title("Acceso Seguro")
        ancho_ventana = 400
        alto_ventana = 560
        self.v_login.geometry(f"{ancho_ventana}x{alto_ventana}")
        self.v_login.resizable(False, False)
        self.v_login.protocol("WM_DELETE_WINDOW", self.root.quit)
        
        self.v_login.update_idletasks()
        x = max(0, (self.v_login.winfo_screenwidth() // 2) - (ancho_ventana // 2))
        y = max(0, (self.v_login.winfo_screenheight() // 2) - (alto_ventana // 2))
        self.v_login.geometry(f"{ancho_ventana}x{alto_ventana}+{x}+{y}")
        self._traer_login_al_frente()
        for _retraso in (120, 350, 800, 1500):
            try:
                self.v_login.after(_retraso, self._traer_login_al_frente)
            except Exception:
                pass
        self.v_login.attributes("-topmost", True)
        self.v_login.grab_set()

        frame_log = ctk.CTkFrame(self.v_login, corner_radius=15, fg_color="#f8f9fa", border_width=1, border_color="#e0e0e0")
        frame_log.pack(fill="both", expand=True, padx=20, pady=20)
        
        self.lbl_logo = ctk.CTkLabel(frame_log, text="")
        self.lbl_logo.pack(pady=(20, 5))
        
        if PIL_DISPONIBLE:
            ruta_logo = ruta_recurso("Logo_Collie_Software.png")
            if os.path.exists(ruta_logo):
                try:
                    imagen_original = Image.open(ruta_logo)
                    self.tamanio_actual = 10
                    self.tamanio_maximo = 135
                    self.tamanio_final = 115
                    self.fase_animacion = "creciendo"

                    def animar_logo():
                        if not self.v_login.winfo_exists():
                            return
                        if self.fase_animacion == "creciendo":
                            self.tamanio_actual += 15
                            if self.tamanio_actual >= self.tamanio_maximo:
                                self.fase_animacion = "rebotando"
                        elif self.fase_animacion == "rebotando":
                            self.tamanio_actual -= 4
                            if self.tamanio_actual <= self.tamanio_final:
                                self.fase_animacion = "terminado"
                                self.tamanio_actual = self.tamanio_final
                                
                        img_animada = ctk.CTkImage(
                            light_image=imagen_original,
                            dark_image=imagen_original,
                            size=(self.tamanio_actual, self.tamanio_actual)
                        )
                        self.lbl_logo.configure(image=img_animada)
                        if self.fase_animacion != "terminado":
                            self.v_login.after(16, animar_logo)

                    animar_logo()
                except Exception:
                    self.lbl_logo.configure(text="[ Error cargando logo ]", font=("Arial", 10))
            else:
                self.lbl_logo.configure(text="[ Logo no encontrado ]", font=("Arial", 12, "italic"))
        else:
            self.lbl_logo.configure(text="[ Instalar Pillow para ver logo ]", font=("Arial", 10))

        ctk.CTkLabel(frame_log, text="SISTEMA DE CONTROL DE FLOTA", font=("Arial", 16, "bold"), text_color="#1f538d").pack(pady=(0, 0))
        ctk.CTkLabel(frame_log, text="Inicio de Sesión", font=("Arial", 11, "italic"), text_color="#7f8c8d").pack(pady=(0, 20))
        ctk.CTkLabel(frame_log, text="Usuario:", font=("Arial", 11, "bold")).pack(anchor="w", padx=30, pady=2)
        ent_user = ctk.CTkEntry(frame_log, width=300, font=("Arial", 12))
        ent_user.pack(pady=(0, 15))
        ent_user.focus()
        
        ctk.CTkLabel(frame_log, text="Contraseña:", font=("Arial", 11, "bold")).pack(anchor="w", padx=30, pady=2)
        ent_pass = ctk.CTkEntry(frame_log, width=300, font=("Arial", 12), show="*")
        ent_pass.pack(pady=(0, 8))
        self.lbl_aviso_login = ctk.CTkLabel(
            frame_log, text="", font=("Arial", 10), text_color="#c0392b",
            wraplength=320, justify="left")
        self.lbl_aviso_login.pack(pady=(0, 8))
        ent_pass.bind("<Return>", lambda e: verificar_credenciales())

        def verificar_credenciales():
            user = ent_user.get().strip().lower()
            clave = ent_pass.get().strip()
            try:
                self.lbl_aviso_login.configure(text="")
            except Exception:
                pass

            try:
                sesion = api_cliente.login_escritorio(user, clave)
            except api_cliente.ErrorAPI as e:
                if e.status_code == 401:
                    mensaje = "Usuario o contraseña incorrectos."
                elif e.status_code == 403:
                    mensaje = "Este usuario está desactivado.\nContacta al administrador."
                elif e.status_code == 429:
                    mensaje = "Demasiados intentos fallidos. Espera unos minutos antes de volver a intentarlo."
                else:
                    mensaje = e.detail or "No se pudo iniciar sesión."
                try:
                    self.lbl_aviso_login.configure(text=mensaje)
                except Exception:
                    self._aviso_login("error", "Acceso Denegado", mensaje)
                self._traer_login_al_frente()
                if e.status_code == 401:
                    ent_pass.delete(0, tk.END)
                    ent_user.focus()
                return
            except api_cliente.ErrorConexion:
                self._aviso_login(
                    "info",
                    "📡 MODO LECTURA OFFLINE ACTIVADO",
                    "Sin conexión a Internet.\n\nIniciando en MODO LECTURA:\n• Podrás revisar clientes, cronograma y flota.\n• No se permitirán modificaciones hasta reconectarte.")
                self.usuario_activo = user if user else "Invitado"
                self.rol_activo = "Invitado Offline"
                self.permisos_activos = {"clientes": True, "cronograma": True, "flota": True}
                if hasattr(cache_sistema, "cargar_copia_local"):
                    cache_sistema.cargar_copia_local()
                cache_sistema.modo_lectura = True
                self.v_login.destroy()
                self.construir_dashboard_spa()
                return
            except Exception as e:
                self._aviso_login("error", "Error Crítico", f"Ocurrió un problema en el sistema:\n{e}")
                return

            try:
                configurar_credenciales_temporales(sesion["db"])
                prueba = conectar_db(silencioso=True)
                if not prueba:
                    raise RuntimeError("La API entregó la sesión, pero la base de datos no respondió.")
                liberar_conexion(prueba)

                # Las migraciones de arranque se hacen después del login, con el
                # rol dueño flota_app. Así la app instalada no necesita la
                # contraseña permanente de postgres.
                inicializar_seguridad_db()

                if comprobar_acceso is not None:
                    try:
                        acceso_ok = comprobar_acceso()
                    except Exception as e:
                        print(f"[Licencia Error] {e}")
                        acceso_ok = False
                    if not acceso_ok:
                        api_cliente.cerrar_sesion()
                        limpiar_credenciales_temporales()
                        try:
                            self.root.destroy()
                        except Exception:
                            pass
                        return

                self.usuario_activo = str(sesion.get("usuario") or user)
                self.rol_activo = str(sesion.get("rol") or "").strip()
                try:
                    self.permisos_activos = json.loads(sesion.get("permisos") or "{}")
                except Exception:
                    self.permisos_activos = {}

                registrar_auditoria(self.usuario_activo, "Seguridad", "Inicio de sesión exitoso")
                self.v_login.destroy()
                self.construir_dashboard_spa()
            except Exception as e:
                api_cliente.cerrar_sesion()
                limpiar_credenciales_temporales()
                self._aviso_login("error", "Error Crítico", f"Ocurrió un problema en el sistema:\n{e}")

        btn_entrar = ctk.CTkButton(
            frame_log,
            text="Ingresar al Sistema",
            width=200,
            height=35,
            font=("Arial", 12, "bold"),
            fg_color="#1f538d",
            hover_color="#163b65",
            command=verificar_credenciales
        )
        btn_entrar.pack(pady=5)

    # =======================================================
    # macOS: CLIC EN EL ICONO DEL DOCK (VENTANAS MINIMIZADAS)
    # =======================================================
    def _ventanas_secundarias(self):
        """Lista las ventanas Toplevel abiertas (login, diálogos, asistentes)."""
        encontradas = []

        def recorrer(widget):
            try:
                hijos = widget.winfo_children()
            except Exception:
                return
            for hijo in hijos:
                if isinstance(hijo, tk.Toplevel):
                    encontradas.append(hijo)
                recorrer(hijo)

        try:
            recorrer(self.root)
        except Exception:
            pass
        return encontradas

    def restaurar_ventanas_desde_dock(self):
        """Devuelve a pantalla el programa cuando se pulsa su icono en el Dock.

        En macOS Tk entrega el Apple Event "rapp" a este método (registrado como
        ::tk::mac::ReopenApplication). Sin él, Tk no restauraba nada y la ventana
        minimizada se quedaba en el Dock al hacer clic en el icono inferior.
        """
        if sys.platform != "darwin":
            return
        try:
            # 1) Cualquier ventana que estuviera minimizada vuelve a pantalla
            for ventana in self._ventanas_secundarias():
                try:
                    if ventana.winfo_exists() and ventana.state() == "iconic":
                        ventana.deiconify()
                except Exception:
                    pass

            # 2) En la pantalla de acceso, la ventana que debe subir es el login
            if getattr(self, "login_en_pantalla", False):
                try:
                    if self.v_login.winfo_exists():
                        if self.v_login.state() == "iconic":
                            self.v_login.deiconify()
                        self.v_login.lift()
                        self.v_login.focus_force()
                        try:
                            self.v_login.grab_set()
                        except Exception:
                            pass
                        return
                except Exception:
                    pass

            # 3) Ventana principal (dashboard ya construido)
            if getattr(self, "dashboard_listo", False):
                self.root.deiconify()
                self.root.lift()
                try:
                    self.root.focus_force()
                except Exception:
                    pass
        except Exception:
            pass

    # =======================================================
    # DASHBOARD PRINCIPAL Y CICLO DE SINCRONIZACIÓN
    # =======================================================
    def construir_dashboard_spa(self):
        for widget in self.root.winfo_children():
            widget.destroy()
            
        config = cargar_configuracion_general()
        c_fondo = config.get("color_menu_fondo", "#1a252c")
        c_btn = config.get("color_menu_btn", "#1f538d")
        c_hover = config.get("color_menu_hover", "#163b65")
        c_texto = config.get("color_menu_texto", "white")
        fondo_seguro = c_fondo if str(c_fondo).startswith("#") else "#1a252c"
        
        orden_ops = config.get("orden_operativos", ["clientes", "ordenes_cliente", "cronograma", "ordenes", "proveedores", "flota", "choferes"])
        orden_fin = config.get("orden_finanzas", ["ventas", "compras", "libro_diario", "libro_mayor", "impuestos", "cobranza", "dashboard", "banco", "cuentas"])
        orden_aju = config.get("orden_ajustes", ["configuracion", "usuarios", "bitacora"])
        # Los módulos Banco y Nómina siempre se ubican en Finanzas y Reportes
        orden_ops = [m for m in orden_ops if m not in ("banco", "nomina", "cuentas")]
        for modulo_fin in ("banco", "nomina", "cuentas"):
            if modulo_fin not in orden_fin:
                orden_fin.append(modulo_fin)
        todas = orden_ops + orden_fin + orden_aju
        for k in self.modulos_sistema:
            if k not in todas:
                orden_ops.append(k)

        self.login_en_pantalla = False
        self.dashboard_listo = True
        self.root.deiconify()
        maximizar_ventana(self.root)
        cache_sistema.iniciar_ciclo()
        
        self.root.after(5000, self.ciclo_sincronizacion_nube)
        # 🔄 El dashboard se actualiza solo cada 10 minutos (si no hay módulos
        #    ni diálogos modales abiertos).
        if not getattr(self, "_timer_dashboard_iniciado", False):
            self._timer_dashboard_iniciado = True
            self.root.after(600000, self._auto_refrescar_dashboard)
        self.root.lift()
        self.root.focus_force()
        
        self.sidebar = ctk.CTkFrame(self.root, width=280, corner_radius=0, fg_color=fondo_seguro)
        self.sidebar.pack(side="left", fill="y")
        self.sidebar.pack_propagate(False)
        
        self.contenedor_central = ctk.CTkFrame(self.root, corner_radius=0, fg_color="transparent")
        self.contenedor_central.pack(side="right", fill="both", expand=True)

        # 🪟 ESCRITORIO MULTIVENTANA: aquí se abren los módulos (varios a la vez)
        self._construir_escritorio()

        frame_top_sidebar = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        frame_top_sidebar.pack(side="top", fill="x", pady=(10, 5))
        
        ruta_logo_sidebar = ruta_recurso("Logo.png")
        if os.path.exists(ruta_logo_sidebar):
            try:
                if PIL_DISPONIBLE:
                    img_raw = Image.open(ruta_logo_sidebar)
                    self.img_sidebar_ctk = ctk.CTkImage(light_image=img_raw, dark_image=img_raw, size=(120, 50))
                    lbl_img = ctk.CTkLabel(frame_top_sidebar, image=self.img_sidebar_ctk, text="")
                    lbl_img.pack(pady=(15, 10))
                else:
                    self.logo_img = tk.PhotoImage(file=ruta_logo_sidebar)
                    tk.Label(frame_top_sidebar, image=self.logo_img, bg=fondo_seguro).pack(pady=(15, 10))
            except Exception:
                pass

        ctk.CTkLabel(frame_top_sidebar, text=f"👤 {self.usuario_activo.upper()}", font=("Arial", 11, "bold"), text_color="#28a745").pack(pady=(0, 2))
        ctk.CTkLabel(frame_top_sidebar, text=f"Rol: {self.rol_activo}", font=("Arial", 10), text_color="white").pack(pady=(0, 5))
        
        frame_bottom_sidebar = ctk.CTkFrame(self.sidebar, fg_color="transparent")
        frame_bottom_sidebar.pack(side="bottom", fill="x", pady=(5, 10))
        
        # 🛡️ El pie del menú va protegido: si algo fallara aquí, el programa
        #    debe entrar igual.
        try:
            lbl_firma_sidebar = ctk.CTkLabel(frame_bottom_sidebar, text="Software desarrollado por Alfred Collie\nVersión 1.5.4 © 2026", font=("Arial", 9, "italic"), text_color="#7f8c8d")
            lbl_firma_sidebar.pack(side="bottom", pady=(2, 5))
        except Exception as e_firma:
            print("Aviso - pie del menú:", e_firma)

        def cerrar_sistema():
            registrar_auditoria(self.usuario_activo, "Seguridad", "Cerró el sistema")
            self.root.quit()
            self.root.destroy()

        def cambiar_usuario():
            registrar_auditoria(self.usuario_activo, "Seguridad", "Cerró sesión para cambiar de usuario")
            self.usuario_activo = "No autenticado"
            self.rol_activo = "Ninguno"
            self.permisos_activos = {}
            # 🛡️ Vigilante de bloqueos modales colgados
            try:
                self.root.after(2000, self._vigilar_bloqueos_colgados)
            except Exception:
                pass
            self.root.withdraw()
            self.abrir_ventana_login()

        btn_salir = ctk.CTkButton(frame_bottom_sidebar, text="🚪 Salir del Sistema", command=cerrar_sistema, width=240, height=30, font=("Arial", 11, "bold"), fg_color="#c0392b", hover_color="#922b21")
        btn_salir.pack(side="bottom", pady=(2, 5))
        btn_cambio = ctk.CTkButton(frame_bottom_sidebar, text="🔄 Cambiar Usuario", command=cambiar_usuario, width=240, height=30, font=("Arial", 11, "bold"), fg_color="#555555", hover_color="#333333")
        btn_cambio.pack(side="bottom", pady=(2, 5))

        # 🪟 Sin botón de pantalla completa: el tamaño lo maneja Windows
        #    (cada ventana de módulo se maximiza y restaura con su botón).
        self.btn_pantalla_completa = None

        # Botón flotante de escape: aparece solo cuando la barra lateral está oculta
        # (pantalla completa), para no dejar al usuario sin forma visible de volver.
        self.btn_flotante_salir = ctk.CTkButton(
            self.root, text="🗗 Salir de pantalla completa", width=215, height=28,
            font=("Arial", 10, "bold"), fg_color="#e67e22", hover_color="#b9640f",
            command=lambda: alternar_pantalla_completa(ventana_al_frente(self.root), self.btn_pantalla_completa))

        # Ganchos en la ventana: cualquier módulo puede pedir ocultar la barra lateral
        self.root._alternar_barra_lateral = self.alternar_barra_lateral
        self.root._alternar_modulo_pantalla = self._acomodar_modulo_pantalla_completa
        self.root._boton_flotante_salir = self.btn_flotante_salir
        self.root._barra_lateral = self.sidebar

        # Los atajos viven en la ventana principal (siguen funcionando con cualquier
        # módulo abierto y no dejan enlaces huérfanos al cerrarlos).
        try:
            self.root.bind("<F11>", lambda _e: self._al_pulsar_f11())
            self.root.bind("<Escape>", self.salir_pantalla_completa)
        except Exception:
            pass
        
        linea_separadora = ctk.CTkFrame(frame_bottom_sidebar, height=2, fg_color="#34495e")
        linea_separadora.pack(side="bottom", fill="x", padx=20, pady=(5, 5))
        
        self.menu_scrollable = ctk.CTkScrollableFrame(self.sidebar, fg_color="transparent", scrollbar_button_color="#34495e")
        self.menu_scrollable.pack(side="top", fill="both", expand=True, padx=5, pady=0)

        def crear_btn_menu(texto, comando):
            btn = ctk.CTkButton(self.menu_scrollable, text=texto, command=comando, width=230, height=28, font=("Arial", 11, "bold"), fg_color=c_btn, hover_color=c_hover, text_color=c_texto, anchor="w")
            btn.pack(pady=2, padx=10)
            return btn

        grupos_render = [
            ("MÓDULOS OPERATIVOS", orden_ops),
            ("FINANZAS Y REPORTES", orden_fin),
            ("AJUSTES DE SISTEMA", orden_aju)
        ]
        for titulo_grupo, orden_grupo in grupos_render:
            modulos_permitidos = [m for m in orden_grupo if self.tiene_permiso(m)]
            if modulos_permitidos:
                espaciado_sup = 5 if titulo_grupo == "MÓDULOS OPERATIVOS" else 15
                ctk.CTkLabel(self.menu_scrollable, text=titulo_grupo, font=("Arial", 9, "bold"), text_color="#7f8c8d").pack(anchor="w", padx=15, pady=(espaciado_sup, 2))
                for key in modulos_permitidos:
                    if key in self.modulos_sistema and key in self.funciones_modulos:
                        crear_btn_menu(self.modulos_sistema[key], self.funciones_modulos[key])
                        
        self.mostrar_pantalla_bienvenida()


    def _al_pulsar_f11(self):
        """F11: expande/restaura la ventana del módulo (o la principal), como Eventos."""
        try:
            delante = ventana_al_frente(self.root)
        except Exception:
            delante = self.root
        clave_delante = None
        for clave, info in list(getattr(self, "ventanas_modulos", {}).items()):
            try:
                if info.get("ventana") is delante:
                    clave_delante = clave
                    break
            except Exception:
                continue
        if clave_delante:
            return self.alternar_maximizar_ventana(clave_delante)
        # Sin módulo delante no hay nada que expandir (el tamaño lo maneja Windows)
        return None

    def _entrar_pantalla_completa_al_abrir(self):
        """Pone la aplicación en pantalla completa (sin menú lateral) al abrir un módulo.

        Es el mismo comportamiento del programa de Eventos: el módulo ocupa toda
        la pantalla y el menú izquierdo se oculta (queda el botón flotante y la
        tecla Esc para volver).
        """
        try:
            if getattr(self.root, "_pantalla_completa_activa", False):
                return
            alternar_pantalla_completa(self.root,
                                       getattr(self, "btn_pantalla_completa", None))
        except Exception as e:
            print("Aviso - pantalla completa al abrir módulo:", e)

    def _salir_pantalla_completa_si_no_hay_modulos(self):
        """Si ya no queda ningún módulo abierto, vuelve a mostrar el menú lateral."""
        try:
            hay = any(not d.get("minimizada") for d in self.ventanas_modulos.values())
            if not hay and getattr(self.root, "_pantalla_completa_activa", False):
                alternar_pantalla_completa(self.root,
                                           getattr(self, "btn_pantalla_completa", None))
        except Exception as e:
            print("Aviso - salir de pantalla completa:", e)

    def alternar_barra_lateral(self, ocultar):
        """Oculta o vuelve a mostrar el menú lateral (se usa en pantalla completa).

        En pantalla completa se quitan los botones del sistema para que el módulo
        aproveche todo el ancho; queda un botón flotante para poder salir.
        """
        try:
            if ocultar:
                self.sidebar.pack_forget()
                try:
                    self.btn_flotante_salir.place(relx=1.0, rely=1.0, x=-16, y=-16, anchor="se")
                    self.btn_flotante_salir.lift()
                except Exception:
                    pass
            else:
                try:
                    self.btn_flotante_salir.place_forget()
                except Exception:
                    pass
                # Se vuelven a empaquetar ambos en el orden original para que la barra
                # lateral recupere su ancho y el contenido el resto de la ventana.
                self.contenedor_central.pack_forget()
                self.sidebar.pack(side="left", fill="y")
                self.contenedor_central.pack(side="right", fill="both", expand=True)
        except Exception as e:
            print("Aviso - barra lateral en pantalla completa:", e)

    def salir_pantalla_completa(self, evento=None):
        """Sale de pantalla completa con la tecla Esc (si estaba activa)."""
        if getattr(self.root, "_pantalla_completa_activa", False):
            alternar_pantalla_completa(self.root, getattr(self, "btn_pantalla_completa", None))

    def ciclo_sincronizacion_nube(self):
        lanzar_sync_background()
        self.root.after(600000, self.ciclo_sincronizacion_nube)

    # =======================================================
    # ESCRITORIO MULTIVENTANA (VARIOS MÓDULOS A LA VEZ)
    # Cada módulo se abre en su propia ventana dentro del escritorio:
    # se puede mover, redimensionar, minimizar (barra de tareas),
    # maximizar y cerrar. La ventana que se abre queda al frente.
    # =======================================================
    def _construir_escritorio(self):
        """Crea el escritorio (área de trabajo) y la barra de tareas."""
        self.ventanas_modulos = {}
        self.pestanas_modulos = {}
        self._clave_activa = None
        self._contador_cascada = 0
        self._arrastre = None

        # 🪟 La barra "Módulos abiertos" YA NO SE MUESTRA: cada módulo es ahora una
        #    ventana real de Windows (aparece en la barra de tareas del sistema).
        #    Se sigue construyendo (sin empaquetar) por compatibilidad.
        self.barra_tareas = ctk.CTkFrame(self.contenedor_central, height=34, corner_radius=0, fg_color="#1a252c")
        self.barra_tareas.pack(side="bottom", fill="x")
        self.barra_tareas.pack_propagate(False)

        ctk.CTkLabel(self.barra_tareas, text="🗂️ Módulos abiertos:", font=("Arial", 10, "bold"),
                     text_color="#bdc3c7").pack(side="left", padx=(10, 4))

        self.frame_botones_tareas = ctk.CTkFrame(self.barra_tareas, fg_color="transparent")
        self.frame_botones_tareas.pack(side="left", fill="both", expand=True, padx=(0, 10))

        ctk.CTkButton(self.barra_tareas, text="🧹 Cerrar todos", width=110, height=24,
                      font=("Arial", 10, "bold"), fg_color="#c0392b", hover_color="#922b21",
                      command=self.cerrar_todas_las_ventanas).pack(side="right", padx=8, pady=5)

        self._lbl_sin_ventanas = ctk.CTkLabel(self.frame_botones_tareas, text="(ninguno abierto)",
                                              font=("Arial", 10, "italic"), text_color="#7f8c8d")
        self._lbl_sin_ventanas.pack(side="left", padx=6)

        # Área de trabajo: se conserva el marco (otras partes lo usan) pero los
        # módulos ya NO se colocan aquí: cada uno abre su propia ventana.
        self.escritorio = ctk.CTkFrame(self.contenedor_central, corner_radius=0, fg_color="#e9edf2")
        self.escritorio.pack(side="top", fill="both", expand=True)
        self.escritorio.bind("<Configure>", self._al_redimensionar_escritorio)
        self._enganchar_foco_ventana()

    def _preparar_contenedor_modulo(self, widget):
        """Prepara el marco que recibe un módulo.

        Algunos módulos llaman métodos propios de una ventana (title, geometry...)
        sobre el contenedor que reciben. Como aquí el contenedor es un marco del
        escritorio, esos métodos se dejan como "sin efecto" en vez de fallar.
        """
        def dummy(*args, **kwargs): pass
        for metodo in ("title", "geometry", "resizable", "iconbitmap", "state",
                       "attributes", "maxsize", "minsize", "deiconify", "withdraw"):
            if not hasattr(widget, metodo):
                try: setattr(widget, metodo, dummy)
                except Exception: pass
        return widget

    def _titulo_modulo(self, clave, respaldo=""):
        """Nombre visible del módulo (para la barra de título y la barra de tareas)."""
        return self.modulos_sistema.get(clave) or respaldo or clave

    def limpiar_contenedor(self):
        """Cierra todas las ventanas de módulos y deja el escritorio limpio."""
        for clave in list(getattr(self, "ventanas_modulos", {}).keys()):
            self.cerrar_ventana(clave)
        # Compatibilidad: algunos módulos piden métodos de ventana al contenedor.
        def dummy(*args, **kwargs): pass
        if not hasattr(self.contenedor_central, 'title'): self.contenedor_central.title = dummy
        if not hasattr(self.contenedor_central, 'geometry'): self.contenedor_central.geometry = dummy
        if not hasattr(self.contenedor_central, 'resizable'): self.contenedor_central.resizable = dummy
        if not hasattr(self.contenedor_central, 'iconbitmap'): self.contenedor_central.iconbitmap = dummy

    def abrir_ventana_modulo(self, clave, titulo, constructor, ancho_rel=0.92, alto_rel=0.90):
        """Abre un módulo en SU PROPIA VENTANA (igual que el programa de Eventos).

        Cada módulo es una ventana real de Windows: se minimiza a la barra de
        tareas del sistema, se maximiza/restaura con su botón y se cierra con la X.
        Si el módulo ya estaba abierto, se trae al frente y se actualiza.
        """
        info = self.ventanas_modulos.get(clave)
        if info and self._ventana_viva(info.get("ventana")):
            self.traer_al_frente_ventana_modulo(clave)
            try:
                self._refrescar_modulo(clave)
            except Exception:
                pass
            return info.get("app")
        self.ventanas_modulos.pop(clave, None)

        titulo_ventana = titulo or self._titulo_modulo(clave)
        ventana = ctk.CTkToplevel(self.root)
        ventana.title(str(titulo_ventana) + "  |  Sistema de Control de Flota Automotriz")
        try:
            ventana.resizable(True, True)
        except Exception:
            pass

        # 📐 Tamaño y posición en cascada (después se maximiza)
        try:
            pantalla_w = ventana.winfo_screenwidth()
            pantalla_h = ventana.winfo_screenheight()
            ancho = min(1280, max(900, pantalla_w - 90))
            alto = min(820, max(600, pantalla_h - 110))
            posicion = len(self.ventanas_modulos)
            x = max(0, min(40 + posicion * 32, pantalla_w - ancho - 30))
            y = max(0, min(20 + posicion * 28, pantalla_h - alto - 60))
            ventana.geometry("%dx%d+%d+%d" % (ancho, alto, x, y))
            ventana.minsize(880, 560)
        except Exception:
            pass

        # ==================================================
        # 🪟 BARRA DE LA VENTANA: actualizar, minimizar, expandir y cerrar
        # ==================================================
        barra = ctk.CTkFrame(ventana, corner_radius=0, fg_color="#1a252c", height=34)
        barra.pack(side="top", fill="x")
        ctk.CTkLabel(barra, text="🪟 " + str(titulo_ventana), font=("Arial", 11, "bold"),
                     text_color="white", anchor="w").pack(side="left", padx=(10, 6), pady=5)

        def _cerrar(c=clave): self.cerrar_ventana(c)
        def _minimizar(c=clave): self.minimizar_ventana(c)
        def _expandir(c=clave): self.alternar_maximizar_ventana(c)
        def _actualizar(c=clave): self.actualizar_modulo(c)

        ctk.CTkButton(barra, text="✖ Cerrar", width=86, height=24, font=("Arial", 10, "bold"),
                      fg_color="#c0392b", hover_color="#922b21", command=_cerrar
                      ).pack(side="right", padx=(2, 8), pady=5)
        btn_max = ctk.CTkButton(barra, text="🗖 Expandir", width=98, height=24,
                                font=("Arial", 10, "bold"), fg_color="#34495e",
                                hover_color="#2c3e50", command=_expandir)
        btn_max.pack(side="right", padx=2, pady=5)
        ctk.CTkButton(barra, text="🗕 Minimizar", width=100, height=24, font=("Arial", 10, "bold"),
                      fg_color="#34495e", hover_color="#2c3e50", command=_minimizar
                      ).pack(side="right", padx=2, pady=5)
        ctk.CTkButton(barra, text="🔄 Actualizar", width=105, height=24,
                      font=("Arial", 10, "bold"), fg_color="#1f538d", hover_color="#163b65",
                      command=_actualizar).pack(side="right", padx=2, pady=5)
        ctk.CTkLabel(barra, text="Atajos: F5 actualizar · F11 expandir",
                     font=("Arial", 9, "italic"), text_color="#7f8c8d").pack(side="right", padx=10)

        cuerpo = ctk.CTkFrame(ventana, corner_radius=0, fg_color="transparent")
        cuerpo.pack(fill="both", expand=True)
        cuerpo._clave_modulo = clave
        self._preparar_contenedor_modulo(cuerpo)

        self.ventanas_modulos[clave] = {
            "titulo": titulo_ventana, "contenedor": cuerpo, "cuerpo": cuerpo,
            "ventana": ventana, "btn_tarea": None, "app": None, "btn_max": btn_max,
            "minimizada": False, "maximizada": False,
            "geometria": None, "geometria_previa": None, "letrero": None,
        }
        ventana._btn_expandir = btn_max
        ventana._modulo_geometria_previa = ventana.geometry()
        ventana._modulo_maximizado = False
        try:
            ventana.after(120, lambda c=clave: self._maximizar_ventana_modulo(c))
            ventana.after(220, lambda b=btn_max: b.configure(text="🗗 Restaurar"))
        except Exception:
            pass
        ventana.protocol("WM_DELETE_WINDOW", lambda c=clave: self.cerrar_ventana(c))
        ventana.bind("<Destroy>", lambda e, c=clave: self._al_destruir_ventana_modulo(e, c), add="+")
        ventana.bind("<F5>", lambda _e, c=clave: self.actualizar_modulo(c), add="+")
        ventana.bind("<F11>", lambda _e, c=clave: self.alternar_maximizar_ventana(c), add="+")
        ventana.bind("<FocusIn>", lambda _e, c=clave: self._marcar_clave_activa(c), add="+")

        # 🩺 Diagnóstico: si la ventana se minimiza sola, se anota con la pila
        def _registrar_iconic(evento=None, v=ventana, c=clave):
            try:
                if not self._ventana_viva(v) or str(v.state()) != "iconic":
                    return
                # Si la minimización la hizo el botón del módulo, no es un fallo
                if time.time() - getattr(self, "_ultima_minimizacion", 0.0) < 1.0:
                    return
                import traceback
                pila = "".join(traceback.format_stack()[-12:])
                self._registrar_minimizacion(
                    "DETECTADO %s | evento=%s | widget=%s | grab=%s | focus=%s\n%s"
                    % (c, evento, getattr(evento, "widget", None),
                       v.grab_current(), v.focus_get(), pila))
            except Exception:
                pass
        try:
            ventana.bind("<Unmap>", _registrar_iconic, add="+")
        except Exception:
            pass

        try:
            app = constructor(cuerpo)
        except Exception as e:
            self.cerrar_ventana(clave)
            messagebox.showerror("Error", "Fallo al abrir el módulo:\n\n%s" % e)
            return None
        self.ventanas_modulos[clave]["app"] = app
        # 🖥️ Se maximiza otra vez al terminar de construir (los módulos pesados
        #    tardan varios segundos y el primer intento se perdía).
        self._maximizar_ventana_modulo(clave)
        for retardo in (350, 900, 1800):
            try:
                ventana.after(retardo, lambda c=clave: self._maximizar_ventana_modulo(c))
            except Exception:
                pass
        # Muchos módulos no son widgets pero usan self.winfo_toplevel() como padre
        try:
            if app is not None and not hasattr(app, "winfo_toplevel"):
                def _toplevel_del_modulo(_v=ventana):
                    return _v
                app.winfo_toplevel = _toplevel_del_modulo
        except Exception:
            pass

        self._clave_activa = clave
        # 🪟 La ventana tiene su botón propio en la barra de tareas y se trae al
        #    frente varias veces (CustomTkinter la mandaba detrás al repintarse).
        poner_ventana_en_barra_tareas(ventana)
        traer_al_frente(ventana)
        self._enganchar_foco_ventana()
        self._actualizar_bienvenida()
        self._refrescar_barra_tareas()
        return app

    # ------------------------------------------------------------------
    # 🪟 APOYO DEL MODELO DE VENTANAS REALES
    # ------------------------------------------------------------------
    def _ventana_del_modulo(self, clave):
        info = self.ventanas_modulos.get(clave)
        return info.get("ventana") if info else None

    def _ventana_viva(self, ventana):
        """¿La ventana sigue existiendo?"""
        try:
            return ventana is not None and bool(ventana.winfo_exists())
        except Exception:
            return False

    def _marcar_clave_activa(self, clave):
        info = self.ventanas_modulos.get(clave)
        if not info:
            return
        self._clave_activa = clave
        if info.get("minimizada"):
            info["minimizada"] = False
        self._actualizar_bienvenida()
        self._resaltar_pestana()

    def traer_al_frente_ventana_modulo(self, clave):
        """Restaura (si estaba minimizada), trae al frente y enfoca la ventana."""
        ventana = self._ventana_del_modulo(clave)
        if not self._ventana_viva(ventana):
            return
        info = self.ventanas_modulos.get(clave) or {}
        try:
            if str(ventana.state()) == "iconic":
                ventana.deiconify()
            info["minimizada"] = False
        except Exception:
            pass
        try:
            ventana.lift()
        except Exception:
            pass

        def _soltar():
            try:
                if self._ventana_viva(ventana):
                    ventana.attributes("-topmost", False)
            except Exception:
                pass
        try:
            ventana.attributes("-topmost", True)
            ventana.after(400, _soltar)
        except Exception:
            pass
        try:
            ventana.focus_force()
        except Exception:
            pass
        self._marcar_clave_activa(clave)

    def _maximizar_ventana_modulo(self, clave):
        """Maximiza la ventana del módulo (Windows y macOS)."""
        ventana = self._ventana_del_modulo(clave)
        if not self._ventana_viva(ventana):
            return
        info = self.ventanas_modulos.get(clave) or {}
        try:
            if str(ventana.state()) == "iconic":
                return                      # minimizada a propósito: no se toca
        except Exception:
            pass
        # Se recuerda el tamaño para poder restaurarla
        try:
            if not getattr(ventana, "_modulo_geometria_previa", None):
                ventana._modulo_geometria_previa = ventana.geometry()
        except Exception:
            pass
        try:
            maximizar_ventana_seguro(ventana)   # Windows y macOS
        except Exception as error:
            print("Aviso - maximizar ventana del módulo:", error)
        try:
            ventana.deiconify()
            ventana.lift()
        except Exception:
            pass
        ventana._modulo_maximizado = True
        info["maximizada"] = True
        try:
            if info.get("btn_max") is not None:
                info["btn_max"].configure(text="🗗 Restaurar")
        except Exception:
            pass

    def _enganchar_foco_ventana(self):
        """Engancha (una sola vez) el foco de la principal para subir el módulo activo."""
        if getattr(self.root, "_foco_modulo_enganchado", False):
            return
        try:
            self.root.bind("<FocusIn>", self._subir_modulo_activo, add="+")
            self.root._foco_modulo_enganchado = True
        except Exception:
            pass

    def _al_enfocar_dashboard(self, evento=None):
        """Al volver a la ventana principal, recarga el panel de alertas.

        Los módulos son ventanas aparte. Si se actualizó un vehículo (fechas o
        kilómetros de aceite/mantenimiento) y se regresa al dashboard sin
        cerrar el módulo, antes el panel seguía mostrando las alertas viejas.
        """
        try:
            if not getattr(self, "dashboard_listo", False):
                return
            try:
                if self.root.grab_current() is not None:
                    return              # hay un diálogo modal abierto: esperar
            except Exception:
                pass
            ahora = time.time()
            if ahora - getattr(self, "_ultimo_refresco_dashboard", 0.0) < 3.0:
                return                  # evita reconstruir varias veces seguidas
            self._ultimo_refresco_dashboard = ahora
            self.refrescar_dashboard()
        except Exception as e:
            print("Aviso - refresco al enfocar el dashboard:", e)

    def _subir_modulo_activo(self, evento=None):
        """Si la principal recibe el foco, el módulo activo vuelve a ponerse delante."""
        clave = getattr(self, "_clave_activa", None)
        if not clave:
            return
        ventana = self._ventana_del_modulo(clave)
        if not self._ventana_viva(ventana):
            return
        try:
            # 🛡️ Si se acaba de minimizar, Windows devuelve el foco a la principal:
            #    no hay que subir nada (si no, la ventana minimizada vuelve sola).
            if time.time() - getattr(self, "_ultima_minimizacion", 0.0) < 0.8:
                return
            if str(ventana.state()) != "normal":
                return          # minimizada a propósito: NO se restaura
            if not ventana.winfo_viewable():
                return
        except Exception:
            return
        try:
            ventana.lift()
            # En Windows se fuerza al frente SIN restaurar (antes se usaba
            # SW_RESTORE, que "desminimizaba" la ventana que el usuario acababa
            # de minimizar: por eso no se podía minimizar con 2 módulos abiertos).
            if sys.platform == "win32":
                try:
                    import ctypes
                    user32 = ctypes.windll.user32
                    handle = user32.GetParent(ventana.winfo_id()) or ventana.winfo_id()
                    user32.SetForegroundWindow(handle)
                except Exception:
                    pass
            ventana.attributes("-topmost", True)

            def _soltar(_v=ventana):
                try:
                    if _v.winfo_exists():
                        _v.attributes("-topmost", False)
                except Exception:
                    pass
            ventana.after(160, _soltar)
        except Exception:
            pass

    def _al_destruir_ventana_modulo(self, evento, clave):
        """Si la ventana se destruye por fuera, se limpia el registro."""
        try:
            if getattr(evento, "widget", None) is not self._ventana_del_modulo(clave):
                return
        except Exception:
            pass
        info = self.ventanas_modulos.pop(clave, None)
        if info and self._clave_activa == clave:
            self._clave_activa = None
        self._actualizar_bienvenida()
        self._refrescar_barra_tareas()

    def _colocar_ventana_inicial(self, clave, ancho_rel=0.92, alto_rel=0.90):
        """Compatibilidad: la ventana la coloca Windows (cascada al abrir)."""
        return None

    def _geometria_actual(self, info):
        """Geometría de la ventana del módulo (la da Windows)."""
        try:
            ventana = (info or {}).get("ventana")
            if ventana is None or not ventana.winfo_exists():
                return None
            datos = ventana.geometry().split("+")[0].split("x")
            return {"ancho": int(datos[0]), "alto": int(datos[1])}
        except Exception:
            return None

    def _ubicar_ventana(self, info, x, y, ancho, alto):
        """Compatibilidad: no se usa con ventanas reales."""
        return None

    def _acomodar_modulo_pantalla_completa(self, activa):
        """Módulo de adelante: se estira en pantalla completa y vuelve al salir."""
        try:
            self.root.after(180, lambda: self._aplicar_acomodo_modulo(bool(activa)))
        except Exception:
            self._aplicar_acomodo_modulo(activa)

    def _aplicar_acomodo_modulo(self, activa):
        """Ya no se usa: los módulos son ventanas reales que maneja Windows."""
        return None

    def _refrescar_modulo(self, clave):
        """🔄 Vuelve a leer los datos del módulo (también los de sus pestañas).

        Devuelve cuántos apartados se recargaron (0 si el módulo no expone
        ninguno y solo se actualiza con sus propios botones).
        """
        info = self.ventanas_modulos.get(clave) or {}
        app = info.get("app")
        if app is None:
            return 0
        encontrados = []
        try:
            _buscar_metodos_recarga(app, encontrados, set())
        except Exception as error:
            print("Aviso - buscando recargas del módulo:", error)
            return 0
        ejecutados = 0
        for metodo in encontrados:
            try:
                if _acepta_reset_pagina(metodo):
                    metodo(reset_pagina=True)
                else:
                    metodo()
                ejecutados += 1
            except Exception as error:
                print("Aviso - recargando apartado del módulo:", error)
        return ejecutados


    # =========================================================
    # 🔄 ACTUALIZAR EL MÓDULO CON UN LETRERO (1,5 s)
    # =========================================================
    def _letrero_modulo(self, clave, texto, milisegundos=1500):
        """Muestra un letrero flotante sobre el módulo y lo quita solo.

        No bloquea la aplicación ni abre ventanas ni minimiza nada.
        """
        info = self.ventanas_modulos.get(clave)
        if not info:
            return
        cuerpo = info.get("cuerpo") or info.get("contenedor")
        if cuerpo is None:
            return
        try:
            anterior = info.get("letrero")
            if anterior is not None:
                try:
                    anterior.destroy()
                except Exception:
                    pass
                info["letrero"] = None

            letrero = ctk.CTkLabel(cuerpo, text=str(texto),
                                   font=("Arial", 13, "bold"), text_color="#ffffff",
                                   fg_color="#27ae60", corner_radius=10,
                                   height=40, width=400)
            letrero.place(relx=0.5, y=14, anchor="n")
            try:
                letrero.lift()
            except Exception:
                pass
            info["letrero"] = letrero

            def _quitar():
                try:
                    if letrero.winfo_exists():
                        letrero.destroy()
                except Exception:
                    pass
                if info.get("letrero") is letrero:
                    info["letrero"] = None

            cuerpo.after(int(milisegundos), _quitar)
        except Exception as e:
            print("Aviso - letrero del módulo:", e)

    def actualizar_modulo(self, clave, mostrar_letrero=True):
        """🔄 Vuelve a leer los datos y avisa con un letrero de 1,5 s.

        La ventana NO se minimiza ni se abre ningún mensaje: se queda en su
        sitio, al frente y actualizada.
        """
        info = self.ventanas_modulos.get(clave)
        if not info:
            return 0
        # si estaba minimizada, se restaura para que se vea el letrero
        try:
            if info.get("minimizada"):
                self.restaurar_ventana(clave)
        except Exception as e:
            print("Aviso - restaurar antes de actualizar:", e)

        recargado = 0
        try:
            if info.get("app") is not None:
                recargado = self._refrescar_modulo(clave) or 0
        except Exception as e:
            print("Aviso - actualizando el módulo:", e)

        # se trae al frente (sin minimizar)
        try:
            contenedor = info.get("contenedor")
            if contenedor is not None:
                contenedor.lift()
        except Exception:
            pass
        try:
            self.ventanas_modulos[clave]["minimizada"] = False
            self._refrescar_barra_tareas()
        except Exception:
            pass

        if mostrar_letrero:
            self._letrero_modulo(
                clave,
                "✅ Información actualizada" if recargado
                else "ℹ️ Este módulo se actualiza con sus propios botones",
                1500)
        return recargado

    def _traer_al_frente(self, clave):
        """La ventana indicada pasa al frente."""
        self.traer_al_frente_ventana_modulo(clave)

    def _traer_ventana_del_clic(self, evento=None):
        """Ya no se usa: las ventanas de los módulos son ventanas reales."""
        return None

    def _registrar_minimizacion(self, texto):
        """Deja una línea en minimizar.log (diagnóstico en el equipo del cliente)."""
        try:
            ruta = os.path.join(str(DATA_DIR), "minimizar.log")
            if os.path.exists(ruta) and os.path.getsize(ruta) > 200000:
                os.replace(ruta, ruta + ".1")
            with open(ruta, "a", encoding="utf-8") as archivo:
                archivo.write("%s | %s\n"
                              % (datetime.now().strftime("%d/%m/%Y %H:%M:%S"), texto))
        except Exception:
            pass

    def minimizar_ventana(self, clave):
        """Minimiza la ventana del módulo a la barra de tareas de Windows.

        Se minimiza un instante DESPUÉS del clic (hacerlo dentro del propio clic
        hacía que la ventana volviera) y, mientras tanto, se avisa para que el
        vigilante del foco no la restaure. Si Windows no la minimiza, se usa la
        API del sistema como respaldo.
        """
        info = self.ventanas_modulos.get(clave)
        if not info:
            return
        ventana = info.get("ventana")
        if not self._ventana_viva(ventana):
            return
        self._ultima_minimizacion = time.time()
        if self._clave_activa == clave:
            self._clave_activa = None
        info["minimizada"] = True
        try:
            ventana.attributes("-topmost", False)
        except Exception:
            pass

        def _minimizar():
            if not self._ventana_viva(ventana):
                return
            estado_antes = estado_despues = ""
            try:
                estado_antes = str(ventana.state())
                ventana.iconify()
            except Exception as error:
                print("Aviso - minimizar ventana:", error)
            try:
                estado_despues = str(ventana.state())
            except Exception:
                pass
            if estado_despues != "iconic":
                try:
                    if sys.platform == "win32":
                        u = ctypes.windll.user32
                        hwnd = u.GetParent(ventana.winfo_id()) or ventana.winfo_id()
                        u.ShowWindow(hwnd, 6)          # 6 = SW_MINIMIZE
                        estado_despues = str(ventana.state())
                except Exception as error:
                    print("Aviso - minimizar (API):", error)
            self._registrar_minimizacion(
                "modulo=%s ventanas_abiertas=%s antes=%s despues=%s"
                % (clave, len(self.ventanas_modulos), estado_antes, estado_despues))

        try:
            ventana.after(1, _minimizar)
        except Exception:
            _minimizar()
        self._actualizar_bienvenida()
        self._resaltar_pestana()

    def restaurar_ventana(self, clave):
        """Restaura una ventana minimizada (la vuelve a mostrar)."""
        info = self.ventanas_modulos.get(clave)
        if not info:
            return
        ventana = info.get("ventana")
        if not self._ventana_viva(ventana):
            return
        try:
            ventana.deiconify()
            ventana.lift()
        except Exception as error:
            print("Aviso - restaurar ventana:", error)
        info["minimizada"] = False
        self._clave_activa = clave
        self._actualizar_bienvenida()
        self._resaltar_pestana()

    def alternar_ventana(self, clave):
        """Restaura / minimiza la ventana del módulo."""
        info = self.ventanas_modulos.get(clave)
        if not info:
            return
        ventana = info.get("ventana")
        try:
            minimizada = self._ventana_viva(ventana) and str(ventana.state()) == "iconic"
        except Exception:
            minimizada = bool(info.get("minimizada"))
        if minimizada:
            self.traer_al_frente_ventana_modulo(clave)
        else:
            self.minimizar_ventana(clave)

    def maximizar_ventana_modulo(self, clave):
        """Maximiza la ventana del módulo."""
        self._maximizar_ventana_modulo(clave)

    def _abrir_modulo_maximizado(self, clave):
        """Compatibilidad: maximiza la ventana del módulo."""
        self._maximizar_ventana_modulo(clave)
        info = self.ventanas_modulos.get(clave) or {}
        try:
            if info.get("btn_max") is not None:
                info["btn_max"].configure(text="🗗 Restaurar")
        except Exception:
            pass

    def alternar_maximizar_ventana(self, clave):
        """Expande la ventana del módulo o la devuelve a su tamaño anterior.

        Funciona igual en Windows y en macOS (allí no se usa state("zoomed")).
        """
        info = self.ventanas_modulos.get(clave)
        if not info:
            return
        ventana = info.get("ventana")
        if not self._ventana_viva(ventana):
            return
        if getattr(ventana, "_modulo_maximizado", False):
            # 🔽 Restaurar: se vuelve al tamaño y posición que tenía antes
            try:
                if sys.platform == "win32":
                    ventana.state("normal")
            except Exception:
                pass
            geometria = getattr(ventana, "_modulo_geometria_previa", None)
            if geometria:
                try:
                    ventana.geometry(geometria)
                except Exception:
                    pass
            ventana._modulo_maximizado = False
            info["maximizada"] = False
            texto = "🗖 Expandir"
        else:
            try:
                if not getattr(ventana, "_modulo_geometria_previa", None):
                    ventana._modulo_geometria_previa = ventana.geometry()
            except Exception:
                pass
            try:
                maximizar_ventana_seguro(ventana)
            except Exception as error:
                print("Aviso - maximizar ventana del módulo:", error)
            ventana._modulo_maximizado = True
            info["maximizada"] = True
            texto = "🗗 Restaurar"
        try:
            if info.get("btn_max") is not None:
                info["btn_max"].configure(text=texto)
        except Exception:
            pass
        try:
            ventana.deiconify()
            ventana.lift()
        except Exception:
            pass

    def cerrar_ventana(self, clave):
        """Cierra la ventana del módulo."""
        info = self.ventanas_modulos.pop(clave, None)
        if not info:
            return
        # Se anulan los temporizadores del módulo antes de destruirlo
        for marco in (info.get("contenedor"), info.get("cuerpo")):
            if marco is None:
                continue
            try:
                marco.after = lambda *a, **k: None
                marco.after_cancel = lambda *a, **k: None
            except Exception:
                pass
        try:
            if info.get("btn_tarea") is not None:
                info["btn_tarea"].destroy()
        except Exception:
            pass
        ventana = info.get("ventana")
        try:
            if ventana is not None and ventana.winfo_exists():
                ventana.destroy()
        except Exception:
            pass
        try:
            info["contenedor"].destroy()
        except Exception:
            pass
        if self._clave_activa == clave:
            self._clave_activa = None
        self._actualizar_bienvenida()
        self._refrescar_barra_tareas()
        # 🔄 Al cerrar el último módulo, el dashboard se reconstruye con datos frescos
        self._programar_refresco_dashboard()

    def cerrar_todas_las_ventanas(self):
        for clave in list(getattr(self, "ventanas_modulos", {}).keys()):
            self.cerrar_ventana(clave)

    def _etiqueta_corta(self, titulo):
        """Nombre corto del módulo para la pestaña inferior."""
        texto = str(titulo or "").strip()
        if texto and not texto[0].isalnum():
            partes = texto.split(" ", 1)
            if len(partes) == 2:
                texto = partes[1]
        if "(" in texto:
            texto = texto.split("(")[0].strip()
        if len(texto) > 20:
            texto = texto[:19].rstrip() + "…"
        return texto or "Módulo"

    def _resaltar_pestana(self):
        """Pinta la pestaña del módulo que está activo."""
        for clave, boton in (getattr(self, "pestanas_modulos", {}) or {}).items():
            try:
                boton.configure(fg_color="#1f538d" if clave == self._clave_activa else "#34495e")
            except Exception:
                pass

    def _refrescar_barra_tareas(self):
        """Redibuja las pestañas de los módulos abiertos en la barra inferior."""
        marco = getattr(self, "frame_botones_tareas", None)
        if marco is None:
            return
        # 🛡️ Al cerrar el programa la barra ya puede estar destruida:
        #    no se intenta dibujar nada sobre una ventana que ya no existe.
        try:
            if not marco.winfo_exists():
                return
        except Exception:
            return
        try:
            for hijo in marco.winfo_children():
                hijo.destroy()
        except Exception:
            pass
        self.pestanas_modulos = {}
        abiertos = []
        for clave, info in (getattr(self, "ventanas_modulos", {}) or {}).items():
            if info and self._ventana_viva(info.get("ventana")):
                abiertos.append((clave, info))
        if not abiertos:
            try:
                self._lbl_sin_ventanas = ctk.CTkLabel(
                    marco, text="(ninguno abierto)", font=("Arial", 10, "italic"),
                    text_color="#7f8c8d")
                self._lbl_sin_ventanas.pack(side="left", padx=6)
            except Exception:
                pass
            return
        try:
            disponible = int(marco.winfo_width())
        except Exception:
            disponible = 0
        if disponible < 120:
            disponible = 900
        ancho = max(70, min(170, int(disponible / max(1, len(abiertos))) - 28))
        for clave, info in abiertos:
            titulo = self._etiqueta_corta(info.get("titulo") or self._titulo_modulo(clave))
            activa = (clave == self._clave_activa)
            fila = ctk.CTkFrame(marco, fg_color="transparent")
            fila.pack(side="left", padx=2)
            boton = ctk.CTkButton(
                fila, text=titulo, width=ancho, height=24, corner_radius=6,
                font=("Arial", 10, "bold"),
                fg_color="#1f538d" if activa else "#34495e",
                hover_color="#163b65",
                command=lambda c=clave: self.traer_al_frente_ventana_modulo(c))
            boton.pack(side="left")
            ctk.CTkButton(
                fila, text="✕", width=22, height=24, corner_radius=6,
                font=("Arial", 10, "bold"), fg_color="#7f8c8d", hover_color="#c0392b",
                command=lambda c=clave: self.cerrar_ventana(c)).pack(side="left", padx=(2, 0))
            self.pestanas_modulos[clave] = boton

    def _actualizar_bienvenida(self):
        """El dashboard queda siempre visible en la ventana principal.

        Los módulos son ventanas aparte, así que el escritorio de atrás nunca
        debe quedar en blanco: se muestra la pantalla de bienvenida.
        """
        bienvenida = getattr(self, "frame_bienvenida", None)
        if bienvenida is None:
            return
        try:
            if not bienvenida.winfo_exists():
                return
            if not bienvenida.winfo_ismapped():
                bienvenida.pack(fill="both", expand=True, padx=20, pady=20)
        except Exception:
            pass

    def _pedir_refresco_dashboard(self):
        """Pide reconstruir el dashboard fuera del clic del botón (evita destruirlo en su callback)."""
        try:
            self.root.after(50, self.refrescar_dashboard)
        except Exception:
            self.refrescar_dashboard()

    def refrescar_dashboard(self):
        """Vuelve a leer la base y reconstruye el panel de notificaciones y alertas."""
        posicion_y = None
        try:
            posicion_y = self.frame_bienvenida._parent_canvas.yview()[0]
        except Exception:
            posicion_y = None
        try:
            self.mostrar_pantalla_bienvenida()
            if posicion_y is not None:
                try:
                    self.frame_bienvenida._parent_canvas.yview_moveto(posicion_y)
                except Exception:
                    pass
        except Exception as e:
            print("Aviso - refrescar dashboard:", e)

    def _auto_refrescar_dashboard(self):
        """Cada 10 minutos reconstruye el dashboard con datos frescos.

        Solo se refresca cuando no hay módulos abiertos. Reconstruir el
        dashboard mientras el usuario trabaja bloquea la interfaz durante
        varios segundos (medido: ~8-17 s), por eso se difiere al cerrar todos
        los módulos.
        """
        try:
            try:
                hay_modal = self.root.grab_current() is not None
            except Exception:
                hay_modal = False
            if not hay_modal and not getattr(self, "ventanas_modulos", {}):
                self.refrescar_dashboard()
        except Exception as e:
            print("Aviso - auto-refresco del dashboard:", e)
        finally:
            try:
                self.root.after(600000, self._auto_refrescar_dashboard)
            except Exception:
                pass

    def _programar_refresco_dashboard(self, forzar=False):
        """Programa la recarga del panel de alertas del dashboard.

        Sin argumentos: recarga cuando ya no queda ningún módulo abierto
        (comportamiento histórico).
        El parámetro forzar se conserva por compatibilidad, pero el refresco
        se difiere hasta que no quede ningún módulo abierto: reconstruir el
        dashboard bloquea la interfaz varios segundos.
        """
        if forzar:
            self._refresco_dashboard_forzado = True
        if getattr(self, "_refresco_dashboard_pendiente", False):
            return
        self._refresco_dashboard_pendiente = True
        intentos = [0]

        def _hacer():
            try:
                hay_modal = self.root.grab_current() is not None
            except Exception:
                hay_modal = False
            if hay_modal and intentos[0] < 20:
                intentos[0] += 1
                try:
                    self.root.after(400, _hacer)
                    return
                except Exception:
                    pass
            self._refresco_dashboard_pendiente = False
            forzado = bool(getattr(self, "_refresco_dashboard_forzado", False))
            self._refresco_dashboard_forzado = False
            try:
                if not getattr(self, "ventanas_modulos", {}):
                    self.refrescar_dashboard()
            except Exception as e:
                print("Aviso - refresco automático del dashboard:", e)

        try:
            self.root.after(250, _hacer)
        except Exception:
            _hacer()

    def _al_redimensionar_escritorio(self, evento=None):
        """Ya no se usa: los módulos son ventanas reales (las maneja Windows)."""
        return None

    def _iniciar_arrastre(self, evento, clave):
        info = self.ventanas_modulos.get(clave)
        if not info or info["minimizada"] or info["maximizada"]: return
        geo = self._geometria_actual(info) or {"x": 0, "y": 0, "ancho": 800, "alto": 600}
        self._arrastre = {"clave": clave, "modo": "mover", "x0": evento.x_root, "y0": evento.y_root,
                          "x": geo["x"], "y": geo["y"], "ancho": geo["ancho"], "alto": geo["alto"]}
        try: info["contenedor"].lift()
        except Exception: pass
        self._clave_activa = clave
        self._refrescar_barra_tareas()

    def _arrastrar_ventana(self, evento):
        est = self._arrastre
        if not est or est.get("modo") != "mover": return
        info = self.ventanas_modulos.get(est["clave"])
        if not info: return
        try:
            ancho_total = self.escritorio.winfo_width()
            alto_total = self.escritorio.winfo_height()
            nuevo_x = est["x"] + (evento.x_root - est["x0"])
            nuevo_y = est["y"] + (evento.y_root - est["y0"])
            nuevo_x = max(120 - est["ancho"], min(nuevo_x, max(0, ancho_total - 120)))
            nuevo_y = max(0, min(nuevo_y, max(0, alto_total - 40)))
            info["contenedor"].place(x=nuevo_x, y=nuevo_y)
        except Exception:
            pass

    def _iniciar_redimension(self, evento, clave):
        info = self.ventanas_modulos.get(clave)
        if not info or info["minimizada"]: return
        geo = self._geometria_actual(info) or {"x": 0, "y": 0, "ancho": 800, "alto": 600}
        self._arrastre = {"clave": clave, "modo": "redimensionar", "x0": evento.x_root, "y0": evento.y_root,
                          "x": geo["x"], "y": geo["y"], "ancho": geo["ancho"], "alto": geo["alto"]}
        try: info["contenedor"].lift()
        except Exception: pass

    def _redimensionar_ventana(self, evento):
        est = self._arrastre
        if not est or est.get("modo") != "redimensionar": return
        info = self.ventanas_modulos.get(est["clave"])
        if not info: return
        try:
            ancho_total = self.escritorio.winfo_width()
            alto_total = self.escritorio.winfo_height()
            nuevo_ancho = est["ancho"] + (evento.x_root - est["x0"])
            nuevo_alto = est["alto"] + (evento.y_root - est["y0"])
            nuevo_ancho = max(460, min(nuevo_ancho, max(460, ancho_total - est["x"])))
            nuevo_alto = max(340, min(nuevo_alto, max(340, alto_total - est["y"])))
            info["contenedor"].configure(width=int(nuevo_ancho), height=int(nuevo_alto))
        except Exception:
            pass

    def _terminar_arrastre(self, evento=None):
        est = self._arrastre
        self._arrastre = None
        if not est: return
        info = self.ventanas_modulos.get(est["clave"])
        if not info: return
        geo = self._geometria_actual(info)
        if geo: info["geometria"] = geo

    def mostrar_pantalla_bienvenida(self):
        anterior = getattr(self, "frame_bienvenida", None)
        if anterior is not None:
            try: anterior.destroy()
            except Exception: pass
        self.frame_bienvenida = ctk.CTkScrollableFrame(self.escritorio, fg_color="transparent")
        f_dashboard = self.frame_bienvenida
        f_dashboard.pack(fill="both", expand=True, padx=20, pady=20)
        self._actualizar_bienvenida()
        
        f_header = ctk.CTkFrame(f_dashboard, fg_color="transparent")
        f_header.pack(fill="x", pady=(0, 20))
        ctk.CTkLabel(f_header, text=f"👋 Hola, {self.usuario_activo.upper()}", font=("Arial", 24, "bold"), text_color="#1f538d").pack(side="left")
        ctk.CTkLabel(f_header, text=f"{datetime.now().strftime('%d/%m/%Y')}", font=("Arial", 16, "bold"), text_color="gray").pack(side="right")
        ctk.CTkLabel(f_header, text=f"🕒 {datetime.now().strftime('%H:%M')}",
                     font=("Arial", 10, "bold"), text_color="gray").pack(side="right", padx=(0, 8))
        ctk.CTkButton(f_header, text="🔄 Actualizar", width=120, height=28,
                      font=("Arial", 11, "bold"), fg_color="#1f538d",
                      hover_color="#163b65",
                      command=self._pedir_refresco_dashboard).pack(side="right", padx=(0, 10))
        
        ctk.CTkLabel(f_dashboard, text="🔔 PANEL DE NOTIFICACIONES Y ALERTAS", font=("Arial", 14, "bold"), text_color="#d35400").pack(anchor="w", pady=(0, 10))
        
        config = cargar_configuracion_general()
        try:
            dias_alerta = int(config.get("dias_alerta_vencimiento", "30"))
        except ValueError:
            dias_alerta = 30
            
        conn = conectar_db(silencioso=True)
        if not conn:
            ctk.CTkLabel(f_dashboard, text="📡 MODO LECTURA OFFLINE: Mostrando información desde el respaldo local.", font=("Arial", 12, "bold"), text_color="#d35400").pack(anchor="w", pady=5)
            return

        hoy = datetime.now()
        alertas = []

        try:
            with conn.cursor() as cursor:
                if self.tiene_permiso("flota"):
                    try:
                        try:
                            cursor.execute("""
                                SELECT placa, vencimiento_soat, vencimiento_seguro, vencimiento_rt, 
                                       fec_rev_gas, fec_venc_bat, fec_venc_extintor, fec_aceite, 
                                       km_prox_correa, kilometraje, fecha_ultimo_general,
                                       km_ultimo_general, km_ultimo_aceite,
                                       emision_mant_gas, km_mant_gas, neu_fecha, neu_km,
                                       fecha_ultimo_aceite, COALESCE(km_ultimo_aceite_caja, 0)
                                FROM flota_vehiculos 
                                WHERE estado = 'Operativo'
                            """)
                            vehiculos = cursor.fetchall()
                        except Exception:
                            conn.rollback()
                            cursor.execute("SELECT placa, vencimiento_soat, vencimiento_seguro, vencimiento_rt FROM flota_vehiculos WHERE estado = 'Operativo'")
                            vehiculos = [tuple(r) + (None,) * (19 - len(r))
                                         for r in cursor.fetchall()]

                        for v in vehiculos:
                            placa = v[0]
                            docs = {
                                "SOAT": v[1],
                                "Seguro": v[2],
                                "Revisión Técnica": v[3],
                                "Rev. Sist. Gas": (_sumar_meses_fecha(v[4], 12) if str(v[4] or "").strip() else ""),
                                "Garantía Batería": v[5],
                                "Extintor": v[6]
                            }
                            for doc_nombre, doc_fecha in docs.items():
                                if doc_fecha and str(doc_fecha).strip():
                                    try:
                                        dt_venc = datetime.strptime(str(doc_fecha), "%d/%m/%Y").date()
                                        dias_restantes = (dt_venc - hoy.date()).days
                                        if dias_restantes < 0:
                                            alertas.append({"tipo": "peligro", "icono": "🚨", "titulo": f"{doc_nombre} Vencido ({placa})", "mensaje": f"Venció hace {abs(dias_restantes)} días ({doc_fecha})."})
                                        elif 0 <= dias_restantes <= dias_alerta:
                                            alertas.append({"tipo": "alerta", "icono": "⚠️", "titulo": f"{doc_nombre} por Vencer ({placa})", "mensaje": f"Vencerá en {dias_restantes} días ({doc_fecha})."})
                                    except Exception:
                                        pass

                            # 🛢️ El último cambio de aceite se guarda en dos
                            #    columnas (fec_aceite y fecha_ultimo_aceite).
                            #    Si una quedó vieja, se toma la más reciente.
                            fec_aceite = _ultima_fecha_valida(
                                v[7], v[17] if len(v) > 17 else "")
                            if fec_aceite and str(fec_aceite).strip():
                                try:
                                    meses_aceite = int(config.get("alerta_aceite_meses", "6"))
                                    dt_prox_aceite = datetime.strptime(
                                        _sumar_meses_fecha(fec_aceite, meses_aceite), "%d/%m/%Y").date()
                                    dias_restantes = (dt_prox_aceite - hoy.date()).days
                                    if dias_restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "🛢️", "titulo": f"Cambio de Aceite Vencido ({placa})", "mensaje": f"Venció hace {abs(dias_restantes)} días (por tiempo)."})
                                    elif 0 <= dias_restantes <= dias_alerta:
                                        alertas.append({"tipo": "alerta", "icono": "🛢️", "titulo": f"Próximo Cambio de Aceite ({placa})", "mensaje": f"Vence en {dias_restantes} días (por tiempo)."})
                                except Exception:
                                    pass

                            # 🛠️ Mantenimiento Preventivo / General: se registra desde Compras
                            #    (ventana "Resetear Mantenimientos") y aquí se controla por
                            #    TIEMPO (fecha del último) y por KILOMETRAJE (último km + límite).
                            fec_general = v[10] if len(v) > 10 else None
                            if fec_general and str(fec_general).strip():
                                try:
                                    meses_prev = int(config.get("alerta_mantenimiento_general_meses", "6"))
                                    # 📅 Meses de calendario (igual que el Cronograma)
                                    dt_prox_prev = datetime.strptime(
                                        _sumar_meses_fecha(fec_general, meses_prev),
                                        "%d/%m/%Y").date()
                                    dias_restantes = (dt_prox_prev - hoy.date()).days
                                    if dias_restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "🛠️", "titulo": f"Mantenimiento Preventivo Vencido ({placa})", "mensaje": f"Toca mantenimiento hace {abs(dias_restantes)} días (último: {fec_general})."})
                                    elif 0 <= dias_restantes <= dias_alerta:
                                        alertas.append({"tipo": "alerta", "icono": "🛠️", "titulo": f"Mantenimiento Preventivo Próximo ({placa})", "mensaje": f"Toca en {dias_restantes} días (último: {fec_general})."})
                                except Exception:
                                    pass

                            km_ultimo_gral = v[11] if len(v) > 11 else None
                            if km_ultimo_gral and str(km_ultimo_gral).strip() and v[9] and str(v[9]).strip():
                                try:
                                    lim_gral = float(config.get("alerta_mantenimiento_general_km", "10000"))
                                    km_objetivo = float(str(km_ultimo_gral).replace(",", "")) + lim_gral
                                    k_act = float(str(v[9]).replace(",", ""))
                                    km_restantes = km_objetivo - k_act
                                    if km_restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "🛠️", "titulo": f"Mantenimiento General Vencido ({placa})", "mensaje": f"Excedido por {abs(km_restantes):g} KM."})
                                    elif 0 <= km_restantes <= 1000:
                                        alertas.append({"tipo": "alerta", "icono": "🛠️", "titulo": f"Mantenimiento General Próximo ({placa})", "mensaje": f"Faltan {km_restantes:g} KM para el servicio."})
                                except Exception:
                                    pass

                            # ⚙️ Correa/Cadena de distribución (por kilometraje)
                            km_prox = v[8]
                            km_actual = v[9]
                            if km_prox and str(km_prox).strip() and km_actual and str(km_actual).strip():
                                try:
                                    k_p = float(str(km_prox).replace(",", ""))
                                    k_a = float(str(km_actual).replace(",", ""))
                                    km_restantes = k_p - k_a
                                    if km_restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "⚙️", "titulo": f"Correa de Distribución Vencida ({placa})", "mensaje": f"Excedido por {abs(km_restantes):,.0f} KM."})
                                    elif 0 <= km_restantes <= 1000:
                                        alertas.append({"tipo": "alerta", "icono": "⚙️", "titulo": f"Correa de Distribución Próxima ({placa})", "mensaje": f"Faltan {km_restantes:,.0f} KM."})
                                except Exception:
                                    pass

                            # 🛢️ Aceite por KILOMETRAJE (igual que el cronograma)
                            # 🛢️ Cambio de Aceite Vencido
                            km_aceite = v[12] if len(v) > 12 else None
                            if km_aceite and str(km_aceite).strip() and v[9] and str(v[9]).strip():
                                try:
                                    lim = float(str(config.get("alerta_aceite_km", "5000")).replace(",", "."))
                                    objetivo = float(str(km_aceite).replace(",", "")) + lim
                                    actual = float(str(v[9]).replace(",", ""))
                                    restantes = objetivo - actual
                                    if restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "🛢️", "titulo": f"Cambio de Aceite Vencido ({placa})", "mensaje": f"Excedido por {abs(restantes):,.0f} KM (cada {lim:,.0f} km)."})
                                    elif restantes <= 500:
                                        alertas.append({"tipo": "alerta", "icono": "🛢️", "titulo": f"Próximo Cambio de Aceite ({placa})", "mensaje": f"Faltan {restantes:,.0f} KM."})
                                except Exception:
                                    pass

                            # ⚙️ Aceite de caja (transmisión): solo por kilometraje.
                            #    El intervalo es global (config_general en Supabase).
                            km_aceite_caja = v[18] if len(v) > 18 else None
                            if km_aceite_caja and str(km_aceite_caja).strip() and v[9] and str(v[9]).strip():
                                try:
                                    lim_caja = float(str(config.get("alerta_aceite_caja_km", "40000")).replace(",", "."))
                                    if lim_caja <= 0:
                                        lim_caja = 40000.0
                                    objetivo = float(str(km_aceite_caja).replace(",", "")) + lim_caja
                                    actual = float(str(v[9]).replace(",", ""))
                                    restantes = objetivo - actual
                                    if restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "⚙️", "titulo": f"Cambio de Aceite de Caja Vencido ({placa})", "mensaje": f"Excedido por {abs(restantes):,.0f} KM (cada {lim_caja:,.0f} km)."})
                                    elif restantes <= 1000:
                                        alertas.append({"tipo": "alerta", "icono": "⚙️", "titulo": f"Próximo Cambio de Aceite de Caja ({placa})", "mensaje": f"Faltan {restantes:,.0f} KM."})
                                except Exception:
                                    pass

                            # 💨 Mantenimiento del Sistema de Gas (por kilometraje)
                            # 💨 Mantenimiento de Gas Vencido
                            km_gas = v[14] if len(v) > 14 else None
                            if km_gas and str(km_gas).strip() and v[9] and str(v[9]).strip():
                                try:
                                    lim = float(str(config.get("alerta_gas_km", "10000")).replace(",", "."))
                                    objetivo = float(str(km_gas).replace(",", "")) + lim
                                    actual = float(str(v[9]).replace(",", ""))
                                    restantes = objetivo - actual
                                    if restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "💨", "titulo": f"Mantenimiento de Gas Vencido ({placa})", "mensaje": f"Excedido por {abs(restantes):,.0f} KM (cada {lim:,.0f} km)."})
                                    elif restantes <= 1000:
                                        alertas.append({"tipo": "alerta", "icono": "💨", "titulo": f"Mantenimiento de Gas Próximo ({placa})", "mensaje": f"Faltan {restantes:,.0f} KM."})
                                except Exception:
                                    pass

                            # 🛞 Neumáticos (por kilometraje)
                            # 🛞 Cambio de Neumáticos Vencido
                            km_neu = v[16] if len(v) > 16 else None
                            if km_neu and str(km_neu).strip() and v[9] and str(v[9]).strip():
                                try:
                                    lim = float(str(config.get("alerta_neumaticos_km", "50000")).replace(",", "."))
                                    objetivo = float(str(km_neu).replace(",", "")) + lim
                                    actual = float(str(v[9]).replace(",", ""))
                                    restantes = objetivo - actual
                                    if restantes < 0:
                                        alertas.append({"tipo": "peligro", "icono": "🛞", "titulo": f"Cambio de Neumáticos Vencido ({placa})", "mensaje": f"Excedido por {abs(restantes):,.0f} KM (cada {lim:,.0f} km)."})
                                    elif restantes <= 2000:
                                        alertas.append({"tipo": "alerta", "icono": "🛞", "titulo": f"Próximo Cambio de Neumáticos ({placa})", "mensaje": f"Faltan {restantes:,.0f} KM."})
                                except Exception:
                                    pass

                    except Exception as e:
                        print("Error alertas flota:", e)

                if self.tiene_permiso("choferes") or self.tiene_permiso("flota"):
                    try:
                        cursor.execute("SELECT EXISTS (SELECT FROM information_schema.tables WHERE table_name = 'choferes')")
                        if cursor.fetchone()[0]:
                            try:
                                cursor.execute("SELECT nombres, vencimiento_licencia, seguro_salud_venc, seguro_vida_venc, fecha_nacimiento, carnet_sanidad_venc, vencimiento_licencia2, fecha_fin_contrato FROM choferes WHERE estado = 'Activo'")
                                choferes = cursor.fetchall()
                            except Exception:
                                conn.rollback()
                                cursor.execute("SELECT nombres, vencimiento_licencia FROM choferes WHERE estado = 'Activo'")
                                choferes = [(r[0], r[1], None, None, None, None, None, None) for r in cursor.fetchall()]

                            for c in choferes:
                                nombre, v_lic, v_salud, v_vida, f_nac = c[:5]
                                v_sanidad = c[5] if len(c) > 5 else None
                                v_lic2 = c[6] if len(c) > 6 else None
                                v_contrato = c[7] if len(c) > 7 else None
                                docs = {
                                    "Licencia": v_lic,
                                    "Segunda Licencia": v_lic2,
                                    "Seguro de Salud": v_salud,
                                    "Seguro Vida Ley": v_vida,
                                    "Carné de Sanidad": v_sanidad,
                                    "Fin de Contrato": v_contrato
                                }
                                for doc_nombre, doc_fecha in docs.items():
                                    if doc_fecha and str(doc_fecha).strip():
                                        try:
                                            dt_venc = datetime.strptime(str(doc_fecha), "%d/%m/%Y").date()
                                            dias_restantes = (dt_venc - hoy.date()).days
                                            if dias_restantes < 0:
                                                alertas.append({"tipo": "peligro", "icono": "🚨", "titulo": f"{doc_nombre} Vencida ({nombre})", "mensaje": f"Venció hace {abs(dias_restantes)} días ({doc_fecha})."})
                                            elif 0 <= dias_restantes <= dias_alerta:
                                                alertas.append({"tipo": "alerta", "icono": "⚠️", "titulo": f"{doc_nombre} por Vencer ({nombre})", "mensaje": f"Vencerá en {dias_restantes} días ({doc_fecha})."})
                                        except Exception:
                                            pass

                                if f_nac and str(f_nac).strip():
                                    try:
                                        dt_nac = datetime.strptime(str(f_nac), "%d/%m/%Y").date()
                                        dt_prox = dt_nac.replace(year=hoy.year)
                                        if dt_prox < hoy.date():
                                            dt_prox = dt_prox.replace(year=hoy.year + 1)
                                        dias_restantes = (dt_prox - hoy.date()).days
                                        if 0 <= dias_restantes <= dias_alerta:
                                            if dias_restantes == 0:
                                                alertas.append({"tipo": "peligro", "icono": "🎉", "titulo": f"¡Cumpleaños de {nombre}!", "mensaje": "Hoy es su cumpleaños."})
                                            else:
                                                alertas.append({"tipo": "alerta", "icono": "🎂", "titulo": f"Cumpleaños de {nombre}", "mensaje": f"Es en {dias_restantes} días ({dt_prox.strftime('%d/%m')})."})
                                    except Exception:
                                        pass
                    except Exception as e:
                        print("Error alertas choferes:", e)

                if self.tiene_permiso("ventas"):
                    try:
                        cursor.execute("SELECT id, fecha, dias_credito, total, COALESCE(det_monto, 0) FROM facturas_emitidas")
                        facturas_ventas = cursor.fetchall()
                        cursor.execute("SELECT id_factura, SUM(monto_pagado) FROM pagos_clientes GROUP BY id_factura")
                        pagos_ventas = {row[0]: float(row[1]) for row in cursor.fetchall()}
                        ventas_vencidas, deuda_ventas = 0, 0.0
                        for f in facturas_ventas:
                            try:
                                f_dt = datetime.strptime(f[1], "%d/%m/%Y")
                                vencimiento = f_dt + timedelta(days=f[2])
                                neto = float(f[3] if f[3] else 0) - float(f[4] if f[4] else 0)
                                saldo = round(neto - pagos_ventas.get(f[0], 0.0), 2)
                                # 🪙 Residuo de redondeo ≤ S/ 0.01: se considera cancelado
                                if saldo <= 0.01:
                                    continue
                                if saldo > 0.01 and hoy.date() > vencimiento.date():
                                    ventas_vencidas += 1
                                    deuda_ventas += saldo
                            except Exception:
                                pass
                        if ventas_vencidas > 0:
                            alertas.append({"tipo": "peligro", "icono": "⚠️", "titulo": "Cobros Vencidos", "mensaje": f"Tienes {ventas_vencidas} factura(s) de clientes atrasada(s) (S/. {formatear_numero(deuda_ventas)})"})
                    except Exception:
                        pass

                if not alertas:
                    f_ok = ctk.CTkFrame(f_dashboard, fg_color="#d4edda", corner_radius=6, border_width=1, border_color="#c3e6cb", height=40)
                    f_ok.pack(fill="x", pady=5)
                    ctk.CTkLabel(f_ok, text="✅ Todo está al día. No hay notificaciones pendientes.", font=("Arial", 12, "bold"), text_color="#155724").pack(pady=8)
                else:
                    for al in alertas:
                        if al["tipo"] == "peligro":
                            c_fondo_al, c_borde_al, c_texto_al = "#f8d7da", "#f5c6cb", "#721c24"
                        elif al["tipo"] == "alerta":
                            c_fondo_al, c_borde_al, c_texto_al = "#fff3cd", "#ffeeba", "#856404"
                        else:
                            c_fondo_al, c_borde_al, c_texto_al = "#d1ecf1", "#bee5eb", "#0c5460"
                        f_al = ctk.CTkFrame(f_dashboard, fg_color=c_fondo_al, corner_radius=6, border_width=1, border_color=c_borde_al)
                        f_al.pack(fill="x", pady=4)
                        ctk.CTkLabel(f_al, text=f"{al['icono']} {al['titulo']}:", font=("Arial", 12, "bold"), text_color=c_texto_al).pack(side="left", padx=(10, 5), pady=6)
                        ctk.CTkLabel(f_al, text=al["mensaje"], font=("Arial", 12), text_color=c_texto_al).pack(side="left", padx=(0, 10), pady=6)

                ctk.CTkLabel(f_dashboard, text="📅 TAREAS PENDIENTES DEL CRONOGRAMA", font=("Arial", 14, "bold"), text_color="#27ae60").pack(anchor="w", pady=(25, 10))
                f_agenda = ctk.CTkFrame(f_dashboard, fg_color="#f8f9fa", corner_radius=6, border_width=1, border_color="#e0e0e0")
                f_agenda.pack(fill="x", pady=0)
                try:
                    cursor.execute("SELECT nombre_tarea, evento_asociado, fecha_limite FROM tareas_evento WHERE estado = 'Pendiente' ORDER BY fecha_limite ASC LIMIT 20")
                    tareas_agenda = cursor.fetchall()
                    tareas_mostradas = 0
                    for tar in tareas_agenda:
                        nom_tar, ev, fec_str = tar
                        try:
                            f_dt = datetime.strptime(fec_str, "%d/%m/%Y").date()
                            dias_faltan = (f_dt - hoy.date()).days
                            if dias_faltan < 0:
                                texto_dias = f"¡VENCIDA HACE {abs(dias_faltan)} DÍAS!"
                                color_t = "#c0392b"
                            elif dias_faltan == 0:
                                texto_dias = "¡ES HOY!"
                                color_t = "#d35400"
                            elif dias_faltan <= dias_alerta:
                                texto_dias = f"Faltan {dias_faltan} días"
                                color_t = "#e67e22"
                            else:
                                continue
                            lbl_text = f"📍 {f_dt.strftime('%d/%m/%Y')} | {nom_tar} ({ev.split(' | ')[0]}) - {texto_dias}"
                            ctk.CTkLabel(f_agenda, text=lbl_text, font=("Arial", 12, "bold"), text_color=color_t).pack(anchor="w", padx=15, pady=8)
                            tareas_mostradas += 1
                        except Exception:
                            pass
                    if tareas_mostradas == 0:
                        ctk.CTkLabel(f_agenda, text="No hay tareas críticas pendientes en el cronograma.", font=("Arial", 12, "italic"), text_color="gray").pack(pady=15)
                except Exception:
                    ctk.CTkLabel(f_agenda, text="No se pudo cargar la agenda.", font=("Arial", 12, "italic"), text_color="gray").pack(pady=15)

        except Exception as e:
            print("Error cargando dashboard:", e)
        finally:
            liberar_conexion(conn)

        f_pie = ctk.CTkFrame(f_dashboard, fg_color="transparent")
        f_pie.pack(fill="x", pady=(40, 20))
        ctk.CTkLabel(f_pie, text="Bienvenido", font=("Arial", 14, "bold"), text_color="gray").pack()
        ctk.CTkLabel(f_pie, text="Este es el resumen automático de tu operación para el día de hoy.\nSeleccione un módulo en el menú lateral para gestionar sus operaciones.", font=("Arial", 12, "italic"), text_color="gray", justify="center").pack(pady=(5, 0))            

    # =======================================================
    # FUNCIONES DE APERTURA DE MÓDULOS
    # =======================================================
    def abrir_modulo_ventas(self):
        if not self.tiene_permiso("ventas"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import modulo_ventas
            importlib.reload(modulo_ventas)
            app = modulo_ventas.ModuloVentasApp(cuerpo)
            app.usuario_activo = self.usuario_activo
            return app
        self.abrir_ventana_modulo("ventas", self._titulo_modulo("ventas"), construir)

    def abrir_modulo_compras(self):
        if not self.tiene_permiso("compras"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import modulo_compras
            importlib.reload(modulo_compras)
            app = modulo_compras.ModuloComprasApp(cuerpo)
            app.usuario_activo = self.usuario_activo
            return app
        self.abrir_ventana_modulo("compras", self._titulo_modulo("compras"), construir)

    def abrir_modulo_ordenes(self):
        if not self.tiene_permiso("ordenes"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import ordenes_compra
            importlib.reload(ordenes_compra)
            return ordenes_compra.OrdenesCompraApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("ordenes", self._titulo_modulo("ordenes"), construir)

    def abrir_modulo_ordenes_cliente(self):
        if not self.tiene_permiso("ordenes_cliente"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import ordenes_compra_cliente
            importlib.reload(ordenes_compra_cliente)
            return ordenes_compra_cliente.OrdenesCompraClienteApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("ordenes_cliente", self._titulo_modulo("ordenes_cliente"), construir)

    def abrir_estadisticas_financiera(self):
        if not self.tiene_permiso("dashboard"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import estadisticas_financiera
            importlib.reload(estadisticas_financiera)
            return estadisticas_financiera.EstadisticasFinancieraApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("dashboard", self._titulo_modulo("dashboard"), construir)

    def abrir_modulo_banco(self):
        if not self.tiene_permiso("banco"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import modulo_banco
            importlib.reload(modulo_banco)
            return modulo_banco.ModuloBancoApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("banco", self._titulo_modulo("banco"), construir)

    def abrir_modulo_cuentas(self):
        if not self.tiene_permiso("banco"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import modulo_cuentas
            importlib.reload(modulo_cuentas)
            return modulo_cuentas.ModuloCuentasApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("cuentas", self._titulo_modulo("cuentas"), construir)

    def abrir_modulo_nomina(self):
        if not self.tiene_permiso("nomina"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import modulo_nomina
            importlib.reload(modulo_nomina)
            return modulo_nomina.ModuloNominaApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("nomina", self._titulo_modulo("nomina"), construir)

    def abrir_calculo_impuestos(self):
        if not self.tiene_permiso("impuestos"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import calculo_impuestos
            importlib.reload(calculo_impuestos)
            return calculo_impuestos.CalculoImpuestosApp(cuerpo)
        self.abrir_ventana_modulo("impuestos", self._titulo_modulo("impuestos"), construir)

    def abrir_modulo_cobranza(self):
        if not self.tiene_permiso("cobranza"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import calculo_cobranza
            importlib.reload(calculo_cobranza)
            app = calculo_cobranza.CalculoCobranzaApp(cuerpo)
            app.usuario_activo = self.usuario_activo
            return app
        self.abrir_ventana_modulo("cobranza", self._titulo_modulo("cobranza"), construir)

    def abrir_modulo_proveedores(self):
        if not self.tiene_permiso("proveedores"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import proveedores
            importlib.reload(proveedores)
            app = proveedores.SistemaProveedores(cuerpo)
            app.usuario_activo = self.usuario_activo
            return app
        self.abrir_ventana_modulo("proveedores", self._titulo_modulo("proveedores"), construir)

    def abrir_modulo_libro_diario(self):
        if not self.tiene_permiso("libro_diario"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import libro_diario
            importlib.reload(libro_diario)
            return libro_diario.LibroDiarioApp(cuerpo)
        self.abrir_ventana_modulo("libro_diario", self._titulo_modulo("libro_diario"), construir)

    def abrir_modulo_libro_mayor(self):
        if not self.tiene_permiso("libro_mayor"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import libro_mayor
            importlib.reload(libro_mayor)
            return libro_mayor.LibroMayorApp(cuerpo)
        self.abrir_ventana_modulo("libro_mayor", self._titulo_modulo("libro_mayor"), construir)

    def abrir_modulo_clientes(self):
        if not self.tiene_permiso("clientes"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import clientes
            importlib.reload(clientes)
            app = clientes.SistemaClientes(cuerpo)
            app.usuario_activo = self.usuario_activo
            return app
        self.abrir_ventana_modulo("clientes", self._titulo_modulo("clientes"), construir)

    def abrir_modulo_cronograma(self):
        if not self.tiene_permiso("cronograma"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import cronograma_tareas
            importlib.reload(cronograma_tareas)
            app = cronograma_tareas.CronogramaApp(cuerpo)
            app.usuario_activo = self.usuario_activo
            return app
        self.abrir_ventana_modulo("cronograma", self._titulo_modulo("cronograma"), construir)

    def abrir_modulo_bitacora(self):
        if not self.tiene_permiso("bitacora"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import bitacora
            importlib.reload(bitacora)
            app = bitacora.BitacoraApp(cuerpo)
            registrar_auditoria(self.usuario_activo, "Bitácora", "Accedió a revisar el historial de auditoría")
            return app
        self.abrir_ventana_modulo("bitacora", self._titulo_modulo("bitacora"), construir)

    def abrir_modulo_flota(self):
        if not self.tiene_permiso("flota"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import flota_automotriz
            importlib.reload(flota_automotriz)
            return flota_automotriz.FlotaAutomotrizApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("flota", self._titulo_modulo("flota"), construir)

    def abrir_modulo_planificacion_despacho(self):
        if not self.tiene_permiso("planificacion_despacho"):
            return messagebox.showerror("Denegado", "No tiene permisos para Planificación de Despacho.")
        def construir(cuerpo):
            # Recargar también las dependencias: al actualizar el módulo en el
            # disco, Python conservaba en memoria una versión vieja de
            # despacho_db/despacho_excel y faltaban funciones nuevas.
            try:
                import ia_gemini
                importlib.reload(ia_gemini)
            except Exception:
                pass
            import despacho_excel
            import despacho_db
            import despacho_maps
            importlib.reload(despacho_excel)
            importlib.reload(despacho_db)
            importlib.reload(despacho_maps)
            import planificacion_despacho
            importlib.reload(planificacion_despacho)
            app = planificacion_despacho.PlanificacionDespachoApp(cuerpo, self.usuario_activo)
            registrar_auditoria(self.usuario_activo, "Planificación de Despacho",
                                "Accedió al módulo de Planificación de Despacho")
            return app
        self.abrir_ventana_modulo("planificacion_despacho",
                                  self._titulo_modulo("planificacion_despacho"), construir)

    def abrir_modulo_choferes(self):
        if not self.tiene_permiso("choferes"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import choferes
            importlib.reload(choferes)
            return choferes.ChoferesApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("choferes", self._titulo_modulo("choferes"), construir)

    def abrir_modulo_asistencia_gps(self):
        """📍 Reporte de marcas de la app Asistencia GPS (llegada / salida)."""
        if not self.tiene_permiso("asistencia_gps"):
            return messagebox.showerror("Denegado", "No tiene permisos para Asistencia GPS.")
        def construir(cuerpo):
            import asistencia_gps_core
            import modulo_asistencia_gps
            importlib.reload(asistencia_gps_core)
            importlib.reload(modulo_asistencia_gps)
            app = modulo_asistencia_gps.AsistenciaGPSApp(
                cuerpo, self.usuario_activo, rol=getattr(self, "rol_activo", ""))
            registrar_auditoria(self.usuario_activo, "Asistencia GPS",
                                "Accedió al módulo de Asistencia GPS (App)")
            return app
        self.abrir_ventana_modulo("asistencia_gps",
                                  self._titulo_modulo("asistencia_gps"), construir)

    def abrir_modulo_inspeccion_vehicular(self):
        if not self.tiene_permiso("inspeccion_vehicular"): return messagebox.showerror("Denegado", "No tiene permisos.")
        def construir(cuerpo):
            import inspeccion_vehicular
            importlib.reload(inspeccion_vehicular)
            app = inspeccion_vehicular.InspeccionVehicularApp(cuerpo, self.usuario_activo)
            registrar_auditoria(self.usuario_activo, "Inspección Vehicular",
                                "Accedió al módulo de Inspección Vehicular")
            return app
        self.abrir_ventana_modulo("inspeccion_vehicular", self._titulo_modulo("inspeccion_vehicular"), construir)

    def abrir_modulo_contratos_actas(self):
        """📄 Contratos y Actas (contratos laborales, renovaciones y actas)."""
        if not self.tiene_permiso("contratos_actas"):
            return messagebox.showerror("Denegado", "No tiene permiso para Contratos y Actas.")
        def construir(cuerpo):
            import contratos_actas
            importlib.reload(contratos_actas)
            return contratos_actas.ContratosActasApp(cuerpo, self.usuario_activo)
        self.abrir_ventana_modulo("contratos_actas",
                                  self._titulo_modulo("contratos_actas"), construir)

    def abrir_modulo_amonestaciones(self):
        """📋 Amonestaciones y Suspensiones del personal de conducción."""
        if not self.tiene_permiso("amonestaciones"):
            return messagebox.showerror("Denegado", "No tiene permisos para este módulo.")
        def construir(cuerpo):
            import modulo_amonestaciones
            importlib.reload(modulo_amonestaciones)
            app = modulo_amonestaciones.AmonestacionesApp(cuerpo, self.usuario_activo)
            registrar_auditoria(self.usuario_activo, "Amonestaciones",
                                "Accedió al módulo de Amonestaciones y Suspensiones")
            return app
        self.abrir_ventana_modulo("amonestaciones",
                                  self._titulo_modulo("amonestaciones"),
                                  construir)

    # =======================================================
    # CONFIGURACIÓN GENERAL (CROSS-PLATFORM)
    # =======================================================
    def abrir_configuracion_general(self):
        if not self.tiene_permiso("configuracion"):
            return messagebox.showerror("Acceso Denegado", "No tiene permisos para modificar la configuración.")
            
        v_conf = ctk.CTkToplevel(self.root)
        v_conf.title("Configuración General del Sistema")
        v_conf.geometry("1000x750")
        v_conf.after(50, lambda: maximizar_ventana(v_conf))
        try:
            v_conf.attributes("-topmost", True)
        except Exception:
            pass
        v_conf.grab_set()
        
        archivo_config = str(CONFIG_FILE)
        config_actual = cargar_configuracion_general()
        device_id = obtener_device_id()
        
        f_header = ctk.CTkFrame(v_conf, fg_color="transparent")
        f_header.pack(fill="x", padx=25, pady=(20, 10))
        ctk.CTkLabel(f_header, text="⚙️ Configuración General del Sistema", font=("Arial", 22, "bold"), text_color="#1f538d").pack(side="left")
        ctk.CTkButton(f_header, text="❌ Cerrar Configuración", font=("Arial", 12, "bold"), fg_color="#e74c3c", hover_color="#c0392b", command=v_conf.destroy).pack(side="right")
        
        f_scroll = ctk.CTkScrollableFrame(v_conf, fg_color="transparent")
        f_scroll.pack(fill="both", expand=True, padx=20, pady=10)
        ctk.CTkLabel(f_scroll, text="Ajustes locales guardados específicamente para este equipo.", font=("Arial", 12, "italic"), text_color="gray").pack(anchor="w", padx=10, pady=(0, 15))
        
        f_empresa = ctk.CTkFrame(f_scroll, corner_radius=10)
        f_empresa.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_empresa, text="🏢 Datos de tu Empresa y Tributación", font=("Arial", 14, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(10, 10))
        
        f_row1 = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_row1.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_row1, text="RUC Empresa:\n(Enter para SUNAT)", font=("Arial", 11, "bold"), width=120, anchor="w").pack(side="left")
        ent_ruc_empresa = ctk.CTkEntry(f_row1, width=150)
        ent_ruc_empresa.pack(side="left", padx=5)
        ent_ruc_empresa.insert(0, config_actual.get("ruc_empresa", ""))
        
        ctk.CTkLabel(f_row1, text="Razón Social:", font=("Arial", 11, "bold"), width=100, anchor="w").pack(side="left", padx=(15, 5))
        ent_razon_social = ctk.CTkEntry(f_row1, width=280)
        ent_razon_social.pack(side="left", padx=5, fill="x", expand=True)
        ent_razon_social.insert(0, config_actual.get("razon_social_empresa", ""))
        
        f_row1_5 = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_row1_5.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_row1_5, text="Régimen Tributario:", font=("Arial", 11, "bold"), width=120, anchor="w").pack(side="left")
        regimenes_peru = ["NRUS - Nuevo Régimen Único Simplificado", "RER - Régimen Especial de Renta", "MYPE Tributario", "Régimen General"]
        cmb_regimen = ctk.CTkOptionMenu(f_row1_5, values=regimenes_peru, width=300)
        cmb_regimen.pack(side="left", padx=5)
        reg_guardado = config_actual.get("regimen_empresa", "MYPE Tributario")
        cmb_regimen.set(reg_guardado if reg_guardado in regimenes_peru else regimenes_peru[2])
        
        f_row_domicilio = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_row_domicilio.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_row_domicilio, text="Domicilio Fiscal:", font=("Arial", 11, "bold"),
                     width=120, anchor="w").pack(side="left")
        ent_domicilio_empresa = ctk.CTkEntry(f_row_domicilio, width=520)
        ent_domicilio_empresa.pack(side="left", padx=5, fill="x", expand=True)
        ent_domicilio_empresa.insert(0, config_actual.get("domicilio_fiscal_empresa", ""))

        f_row2 = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_row2.pack(fill="x", padx=15, pady=10)
        ctk.CTkLabel(f_row2, text="IGV (%):", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        ent_igv = ctk.CTkEntry(f_row2, width=60); ent_igv.pack(side="left", padx=5); ent_igv.insert(0, config_actual.get("igv_porcentaje", "0"))
        ctk.CTkLabel(f_row2, text="Renta Mensual (%):", font=("Arial", 11, "bold")).pack(side="left", padx=(15, 5))
        ent_renta_m = ctk.CTkEntry(f_row2, width=60); ent_renta_m.pack(side="left", padx=5); ent_renta_m.insert(0, config_actual.get("renta_mensual_porcentaje", "0"))
        ctk.CTkLabel(f_row2, text="Renta Anual (%):", font=("Arial", 11, "bold")).pack(side="left", padx=(15, 5))
        ent_renta_a = ctk.CTkEntry(f_row2, width=60); ent_renta_a.pack(side="left", padx=5); ent_renta_a.insert(0, config_actual.get("renta_anual_porcentaje", "0"))
        ctk.CTkLabel(f_row2, text="Detracción (%):", font=("Arial", 11, "bold")).pack(side="left", padx=(15, 5))
        ent_detraccion_cfg = ctk.CTkEntry(f_row2, width=60); ent_detraccion_cfg.pack(side="left", padx=5); ent_detraccion_cfg.insert(0, config_actual.get("detraccion_porcentaje", "12"))
        ctk.CTkLabel(f_row2, text="No aplica hasta (con IGV): S/", font=("Arial", 11, "bold")).pack(side="left", padx=(15, 5))
        ent_det_umbral = ctk.CTkEntry(f_row2, width=90); ent_det_umbral.pack(side="left", padx=5); ent_det_umbral.insert(0, str(config_actual.get("detraccion_umbral", "400")))
        
        ctk.CTkLabel(f_row2, text=("El porcentaje de detracción se aplica SOLO si el total con IGV SUPERA ese monto (si es igual o menor, no hay detracción)."), font=("Arial", 9), text_color="#7a7a7a", justify="left", wraplength=820).pack(anchor="w", padx=15)
        f_row3 = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_row3.pack(fill="x", padx=15, pady=10)
        ctk.CTkLabel(f_row3, text="Última Factura SUNAT:", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        ent_ult_fac = ctk.CTkEntry(f_row3, width=90, placeholder_text="F001-0"); ent_ult_fac.pack(side="left", padx=5); ent_ult_fac.insert(0, config_actual.get("ultimo_factura", "F001-0"))
        ctk.CTkLabel(f_row3, text="Última Boleta:", font=("Arial", 11, "bold")).pack(side="left", padx=(15, 5))
        ent_ult_bol = ctk.CTkEntry(f_row3, width=90, placeholder_text="B001-0"); ent_ult_bol.pack(side="left", padx=5); ent_ult_bol.insert(0, config_actual.get("ultimo_boleta", "B001-0"))
        ctk.CTkLabel(f_row3, text="Último Recibo (RH):", font=("Arial", 11, "bold")).pack(side="left", padx=(15, 5))
        ent_ult_rec = ctk.CTkEntry(f_row3, width=90, placeholder_text="E001-0"); ent_ult_rec.pack(side="left", padx=5); ent_ult_rec.insert(0, config_actual.get("ultimo_recibo", "E001-0"))

        # ---------- 1.2 INTELIGENCIA ARTIFICIAL (GOOGLE GEMINI) ----------
        f_ia = ctk.CTkFrame(f_scroll, corner_radius=10, fg_color="#eef7ff",
                            border_width=1, border_color="#9bc7ef")
        f_ia.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_ia, text="🤖 Lectura de facturas con IA (Google Gemini)",
                     font=("Arial", 14, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(10, 2))
        ctk.CTkLabel(
            f_ia,
            text=("Se usa para leer facturas, boletas y recibos escaneados (foto del teléfono, PDF o "
                  "multifuncional). La IA se autentica con la sesión segura de Flota: la clave la "
                  "administra la API en el servidor y no se guarda en este equipo."),
            font=("Arial", 10, "italic"), text_color="#5d6d7e",
            justify="left", wraplength=820).pack(anchor="w", padx=15, pady=(0, 8))
        f_ia_row = ctk.CTkFrame(f_ia, fg_color="transparent")
        f_ia_row.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_ia_row, text="Estado de la clave IA:", font=("Arial", 11, "bold"),
                     width=190, anchor="w").pack(side="left")
        ent_gemini_key = ctk.CTkEntry(f_ia_row, width=420)
        ent_gemini_key.pack(side="left", padx=5)
        ent_gemini_key.insert(0, "Administrada por la API de Flota")
        ent_gemini_key.configure(state="disabled")

        def _ver_clave_ia():
            try:
                ent_gemini_key.configure(show="" if str(ent_gemini_key.cget("show")) else "•")
            except Exception:
                pass

        def _probar_ia():
            lbl_ia_estado.configure(text="⏳ Probando la conexión con Google Gemini...", text_color="#1f538d")
            try:
                v_conf.update_idletasks()
            except Exception:
                pass

            def tarea():
                try:
                    import ia_gemini as _ia
                    ok, detalle = _ia.probar_conexion()
                except Exception as e:
                    ok, detalle = False, str(e)

                def mostrar():
                    try:
                        lbl_ia_estado.configure(text=("✅ " if ok else "❌ ") + detalle,
                                                text_color=("#1e8449" if ok else "#c0392b"))
                    except Exception:
                        pass
                    if not ok:
                        messagebox.showerror("IA Gemini", detalle, parent=v_conf)

                try:
                    v_conf.after(0, mostrar)
                except Exception:
                    mostrar()

            threading.Thread(target=tarea, daemon=True).start()

        ctk.CTkButton(f_ia_row, text="👁", width=40, fg_color="#7f8c8d", hover_color="#606b6b",
                      command=_ver_clave_ia).pack(side="left", padx=4)
        ctk.CTkButton(f_ia_row, text="🔌 Probar", width=100, fg_color="#1f538d",
                      hover_color="#163b65", command=_probar_ia).pack(side="left", padx=4)
        f_ia_modelo = ctk.CTkFrame(f_ia, fg_color="transparent")
        f_ia_modelo.pack(fill="x", padx=15, pady=(4, 0))
        ctk.CTkLabel(f_ia_modelo, text="Modelo:", font=("Arial", 11, "bold"),
                     width=190, anchor="w").pack(side="left")
        cmb_gemini_modelo = ctk.CTkOptionMenu(
            f_ia_modelo, width=260,
            values=["gemini-3.5-flash-lite", "gemini-flash-latest",
                    "gemini-3.6-flash"])
        cmb_gemini_modelo.pack(side="left", padx=5)
        _modelo_guardado = str(config_actual.get("gemini_modelo") or "gemini-3.5-flash-lite").strip()
        cmb_gemini_modelo.set(_modelo_guardado or "gemini-3.5-flash-lite")
        ctk.CTkLabel(f_ia_modelo,
                     text="3.5-flash-lite = más rápido · flash-latest = más preciso",
                     font=("Arial", 9, "italic"), text_color="#5d6d7e").pack(side="left", padx=8)
        lbl_ia_estado = ctk.CTkLabel(f_ia, text="", font=("Arial", 10, "bold"),
                                     text_color="gray", justify="left", wraplength=820, anchor="w")
        lbl_ia_estado.pack(anchor="w", padx=15, pady=(2, 0))

        # ---------- MOTOR DE MAPAS (TOKEN EN EL LLAVERO DEL SISTEMA) ----------
        try:
            import despacho_maps as _dm_maps
            _maps_configurada, _maps_origen = _dm_maps.clave_configurada()
        except Exception:
            _dm_maps = None
            _maps_configurada, _maps_origen = False, ""
        f_maps = ctk.CTkFrame(
            f_scroll, corner_radius=10, fg_color="#f1f8f1",
            border_width=1, border_color="#9ccf9c")
        f_maps.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(
            f_maps, text="🗺 Motor de mapas (Planificación de Despacho)",
            font=("Arial", 14, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=15, pady=(10, 2))
        ctk.CTkLabel(
            f_maps,
            text="Token para geocodificar direcciones y calcular rutas con "
                 "OpenRouteService a través de la API en Render. Se guarda "
                 "cifrada en el llavero del sistema operativo (Windows Credential "
                 "Manager / macOS Keychain); no se escribe en config_local.json ni "
                 "en el código y no se muestra por seguridad. Déjala vacía para "
                 "conservar el token actual.",
            font=("Arial", 10, "italic"), text_color="#5d6d7e",
            justify="left", wraplength=820).pack(anchor="w", padx=15, pady=(0, 8))
        f_maps_row = ctk.CTkFrame(f_maps, fg_color="transparent")
        f_maps_row.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(
            f_maps_row, text="Token de la API de mapas (MAPAS_API_TOKEN):",
            font=("Arial", 11, "bold"), width=220, anchor="w"
        ).pack(side="left")
        ent_google_maps_key = ctk.CTkEntry(
            f_maps_row, width=420, show="•",
            placeholder_text="Escribe una nueva clave solo si deseas cambiarla")
        ent_google_maps_key.pack(side="left", padx=5)

        def _ver_maps_key():
            try:
                ent_google_maps_key.configure(
                    show="" if str(ent_google_maps_key.cget("show")) else "•")
            except Exception:
                pass

        ctk.CTkButton(
            f_maps_row, text="👁", width=40, fg_color="#7f8c8d",
            hover_color="#606b6b", command=_ver_maps_key
        ).pack(side="left", padx=4)

        def _probar_maps():
            if _dm_maps is None:
                messagebox.showerror(
                    "Motor de mapas",
                    "No se pudo cargar el módulo de mapas.",
                    parent=v_conf)
                return
            clave = ent_google_maps_key.get().strip()
            if not clave:
                clave, _origen = _dm_maps.obtener_clave()
            if not clave:
                messagebox.showwarning(
                    "Motor de mapas",
                    "Escriba el token de la API de mapas o configure uno primero.",
                    parent=v_conf)
                return
            lbl_maps_estado.configure(
                text="⏳ Probando el token de la API de mapas...",
                text_color="#1f538d")
            try:
                v_conf.update_idletasks()
            except Exception:
                pass

            def tarea():
                try:
                    r = _dm_maps.geocodificar(
                        "Av. Del Ejército 1324", "Magdalena del Mar", clave,
                        _permitir_fallback=False)
                    ok = r.get("estado") == "validada"
                    e = r.get("elegido") or {}
                    if ok:
                        detalle = "Token válido. El motor respondió: %s" % (
                            e.get("direccion_normalizada") or "dirección encontrada")
                    else:
                        detalle = "El motor respondió: %s. %s" % (
                            r.get("estado") or "sin resultado",
                            r.get("mensaje") or "")
                except Exception as e:
                    ok = False
                    detalle = str(e)

                def mostrar():
                    try:
                        lbl_maps_estado.configure(
                            text=("✅ " if ok else "❌ ") + detalle,
                            text_color="#1e7c2b" if ok else "#c0392b")
                    except Exception:
                        pass
                    if not ok:
                        messagebox.showerror(
                            "Motor de mapas", detalle, parent=v_conf)

                try:
                    v_conf.after(0, mostrar)
                except Exception:
                    mostrar()

            threading.Thread(target=tarea, daemon=True).start()

        ctk.CTkButton(
            f_maps_row, text="🔌 Probar", width=105, fg_color="#1f538d",
            hover_color="#163b65", command=_probar_maps
        ).pack(side="left", padx=4)
        lbl_maps_estado = ctk.CTkLabel(
            f_maps,
            text=("✅ Token configurado en el llavero del sistema"
                  if _maps_configurada else
                  "No hay token de la API de mapas configurado."),
            font=("Arial", 10, "bold"),
            text_color="#1e7c2b" if _maps_configurada else "#c0392b",
            justify="left", wraplength=820, anchor="w")
        lbl_maps_estado.pack(anchor="w", padx=15, pady=(2, 0))

        # -------- CENTRAL / PUNTO DE PARTIDA DE LA DISTRIBUCIÓN --------
        try:
            import despacho_db as _dm_db_central
            _puntos_central = _dm_db_central.listar_puntos_partida()
        except Exception:
            _dm_db_central = None
            _puntos_central = []
        _punto_central = None
        for _pt_central in _puntos_central:
            if _punto_central is None or _pt_central.get("es_principal"):
                _punto_central = _pt_central
        _central_dir_orig = str(
            (_punto_central or {}).get("direccion") or "").strip()
        _central_dist_orig = str(
            (_punto_central or {}).get("distrito") or "").strip()
        _central_tiene_coords = bool(
            _punto_central
            and _punto_central.get("latitud") is not None
            and _punto_central.get("longitud") is not None)

        f_central = ctk.CTkFrame(
            f_scroll, corner_radius=10, fg_color="#eef6ff",
            border_width=1, border_color="#9bc7ef")
        f_central.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(
            f_central,
            text="📍 Central / punto de partida de la distribución",
            font=("Arial", 14, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=15, pady=(10, 2))
        ctk.CTkLabel(
            f_central,
            text="Es la dirección desde la que salen y regresan las rutas y "
                 "desde la que se mide la cercanía a la central. La usan "
                 "AutoAsignar, la planificación y el recálculo de rutas. Se "
                 "guarda en la base de despacho; no cambia el domicilio fiscal. "
                 "Para cambiarla, pulsa «Comprobar dirección» y después "
                 "«Guardar Todos los Cambios».",
            font=("Arial", 10, "italic"), text_color="#5d6d7e",
            justify="left", wraplength=820
        ).pack(anchor="w", padx=15, pady=(0, 8))
        f_central_dir = ctk.CTkFrame(f_central, fg_color="transparent")
        f_central_dir.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(
            f_central_dir, text="Dirección de la central:",
            font=("Arial", 11, "bold"), width=160, anchor="w"
        ).pack(side="left")
        ent_central_dir = ctk.CTkEntry(f_central_dir, width=640)
        ent_central_dir.pack(side="left", padx=5, fill="x", expand=True)
        ent_central_dir.insert(0, _central_dir_orig)
        f_central_dist = ctk.CTkFrame(f_central, fg_color="transparent")
        f_central_dist.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(
            f_central_dist, text="Distrito:",
            font=("Arial", 11, "bold"), width=160, anchor="w"
        ).pack(side="left")
        ent_central_dist = ctk.CTkEntry(f_central_dist, width=330)
        ent_central_dist.pack(side="left", padx=5)
        ent_central_dist.insert(0, _central_dist_orig)

        estado_central = {"resultado": None, "comprobando": False}
        if _punto_central and _central_tiene_coords:
            try:
                _lat_c = float(_punto_central.get("latitud"))
                _lng_c = float(_punto_central.get("longitud"))
                _texto_central_ini = (
                    "✅ Central actual: %s — %s. Coordenadas: %.6f, %.6f"
                    % (_central_dir_orig, _central_dist_orig, _lat_c, _lng_c))
                _color_central_ini = "#1e7c2b"
            except Exception:
                _texto_central_ini = (
                    "⚠ La central actual no tiene coordenadas válidas. "
                    "Comprueba la dirección antes de guardar.")
                _color_central_ini = "#a04000"
        elif _punto_central:
            _texto_central_ini = (
                "⚠ La central actual no tiene coordenadas comprobadas. "
                "Pulsa «Comprobar dirección» antes de guardar.")
            _color_central_ini = "#a04000"
        else:
            _texto_central_ini = (
                "⚠ No se encontró una central activa. Ingresa la dirección y "
                "el distrito; se creará al guardar.")
            _color_central_ini = "#a04000"
        lbl_central_estado = ctk.CTkLabel(
            f_central, text=_texto_central_ini,
            font=("Arial", 10, "bold"), text_color=_color_central_ini,
            justify="left", wraplength=820, anchor="w")
        lbl_central_estado.pack(anchor="w", padx=15, pady=(4, 2))

        def _invalidar_central(_evento=None):
            resultado = estado_central.get("resultado")
            if not resultado:
                return
            if (resultado.get("direccion") != ent_central_dir.get().strip()
                    or resultado.get("distrito")
                    != ent_central_dist.get().strip()):
                estado_central["resultado"] = None
                if not estado_central.get("comprobando"):
                    lbl_central_estado.configure(
                        text="⚠ La dirección cambió. Pulsa «Comprobar dirección» "
                             "antes de guardar.",
                        text_color="#a04000")

        ent_central_dir.bind("<KeyRelease>", _invalidar_central)
        ent_central_dist.bind("<KeyRelease>", _invalidar_central)

        def _comprobar_central():
            if estado_central.get("comprobando"):
                return
            direccion = ent_central_dir.get().strip()
            distrito = ent_central_dist.get().strip()
            if not direccion or not distrito:
                messagebox.showwarning(
                    "Central / punto de partida",
                    "Escribe la dirección y el distrito de la central.",
                    parent=v_conf)
                return
            if _dm_maps is None:
                messagebox.showerror(
                    "Central / punto de partida",
                    "No se pudo cargar el módulo de mapas.",
                    parent=v_conf)
                return
            clave = ent_google_maps_key.get().strip()
            if not clave:
                clave, _origen = _dm_maps.obtener_clave()
            if not clave:
                messagebox.showwarning(
                    "Central / punto de partida",
                    "No hay token de la API de mapas. Escríbelo en la sección "
                    "«Motor de mapas» o guárdalo primero.",
                    parent=v_conf)
                return
            estado_central["resultado"] = None
            estado_central["comprobando"] = True
            btn_central_check.configure(
                state="disabled", text="⏳ Comprobando...")
            lbl_central_estado.configure(
                text="⏳ Comprobando la dirección con el motor de mapas...",
                text_color="#1f538d")
            try:
                v_conf.update_idletasks()
            except Exception:
                pass

            def tarea():
                try:
                    respuesta = _dm_maps.geocodificar(
                        direccion, distrito, clave=clave,
                        _permitir_fallback=False, permitir_aproximada=False)
                    error = ""
                except Exception as e:
                    respuesta = None
                    error = str(e)

                def mostrar():
                    estado_central["comprobando"] = False
                    try:
                        if not v_conf.winfo_exists():
                            return
                    except Exception:
                        return
                    try:
                        btn_central_check.configure(
                            state="normal", text="🔎 Comprobar dirección")
                    except Exception:
                        pass
                    if error:
                        lbl_central_estado.configure(
                            text="❌ No se pudo comprobar la dirección: %s" % error,
                            text_color="#c0392b")
                        messagebox.showerror(
                            "Central / punto de partida",
                            "No se pudo comprobar la dirección:\n%s" % error,
                            parent=v_conf)
                        return
                    if (ent_central_dir.get().strip() != direccion
                            or ent_central_dist.get().strip() != distrito):
                        lbl_central_estado.configure(
                            text="⚠ La dirección cambió mientras se comprobaba. "
                                 "Pulsa «Comprobar dirección» otra vez.",
                            text_color="#a04000")
                        return
                    estado = str(respuesta.get("estado") or "")
                    elegido = respuesta.get("elegido") or {}
                    if estado == "validada":
                        try:
                            lat = float(elegido.get("lat"))
                            lng = float(elegido.get("lng"))
                        except Exception:
                            estado = "sin_coordenadas"
                        else:
                            normalizada = str(
                                elegido.get("direccion_normalizada") or
                                direccion).strip()
                            estado_central["resultado"] = {
                                "direccion": direccion,
                                "distrito": distrito,
                                "lat": lat,
                                "lng": lng,
                                "normalizada": normalizada,
                            }
                            lbl_central_estado.configure(
                                text="✅ Dirección validada: %s · Coordenadas: "
                                     "%.6f, %.6f. Pulsa «Guardar Todos los "
                                     "Cambios» para aplicar." % (
                                         normalizada, lat, lng),
                                text_color="#1e7c2b")
                            return
                    if estado == "revisar":
                        candidatos = respuesta.get("candidatos") or []
                        candidato = (candidatos[0].get("direccion_normalizada")
                                     or "") if candidatos else ""
                        detalle = ("Photon devolvió una coincidencia que "
                                   "requiere revisión manual.")
                        if candidato:
                            detalle += " Candidato: %s." % candidato
                        lbl_central_estado.configure(
                            text="⚠ Dirección no confirmada: " + detalle,
                            text_color="#a04000")
                    elif estado == "sin_coordenadas":
                        lbl_central_estado.configure(
                            text="❌ El motor marcó la dirección como validada, "
                                 "pero no devolvió coordenadas. Prueba otra vez.",
                            text_color="#c0392b")
                    else:
                        lbl_central_estado.configure(
                            text="❌ No se encontró la dirección: %s. Escribe "
                                 "una dirección y distrito más exactos." % (
                                     respuesta.get("mensaje") or
                                     "sin resultado"),
                            text_color="#c0392b")

                try:
                    v_conf.after(0, mostrar)
                except Exception:
                    mostrar()

            threading.Thread(target=tarea, daemon=True).start()

        btn_central_check = ctk.CTkButton(
            f_central_dist, text="🔎 Comprobar dirección", width=180, height=30,
            font=("Arial", 10, "bold"), fg_color="#2980b9",
            hover_color="#1f618d", command=_comprobar_central)
        btn_central_check.pack(side="left", padx=(10, 0))

        def actualizar_tasas_regimen(choice):
            ent_igv.delete(0, tk.END); ent_renta_m.delete(0, tk.END); ent_renta_a.delete(0, tk.END)
            if "NRUS" in choice:
                ent_igv.insert(0, "0"); ent_renta_m.insert(0, "0"); ent_renta_a.insert(0, "0")
            elif "RER" in choice:
                ent_igv.insert(0, "18"); ent_renta_m.insert(0, "1.5"); ent_renta_a.insert(0, "0")
            elif "MYPE" in choice:
                ent_igv.insert(0, "18"); ent_renta_m.insert(0, "1.0"); ent_renta_a.insert(0, "29.5")
            elif "General" in choice:
                ent_igv.insert(0, "18"); ent_renta_m.insert(0, "1.5"); ent_renta_a.insert(0, "29.5")
        cmb_regimen.configure(command=actualizar_tasas_regimen)

        def buscar_ruc_empresa(event=None):
            ruc = ent_ruc_empresa.get().strip()
            if len(ruc) != 11 or not ruc.isdigit():
                messagebox.showwarning("RUC Inválido", "Por favor, ingrese un RUC válido de 11 dígitos.", parent=v_conf)
                return
            try:
                # Contexto SSL seguro y compatible con macOS (ver _contexto_ssl_seguro)
                ctx = _contexto_ssl_seguro()

                url = f"https://api.apis.net.pe/v1/ruc?numero={ruc}"
                req = urllib.request.Request(url, headers={'User-Agent': 'Mozilla/5.0'})
                with urllib.request.urlopen(req, context=ctx, timeout=8) as response:
                    if response.status == 200:
                        data = json.loads(response.read().decode())
                        ent_razon_social.delete(0, tk.END)
                        ent_razon_social.insert(0, data.get("nombre", ""))
                        messagebox.showinfo("Éxito", "Datos recuperados correctamente.", parent=v_conf)
                    else:
                        messagebox.showwarning("Sin Resultados", "No se encontró información para este RUC.", parent=v_conf)
            except urllib.error.HTTPError as e:
                if e.code in (404, 422):
                    messagebox.showwarning("RUC Inválido", "El RUC ingresado no existe en SUNAT o no es válido.", parent=v_conf)
                elif e.code in (401, 403):
                    messagebox.showwarning("API Restringida", "Se requiere un Token de API válido o el servicio está bloqueado.", parent=v_conf)
                else:
                    messagebox.showwarning("Error de Servidor", f"El servidor de SUNAT devolvió un error (Código {e.code}).", parent=v_conf)
            except Exception as e:
                messagebox.showwarning("Error", f"Problema al consultar RUC:\n{e}", parent=v_conf)
        ent_ruc_empresa.bind("<Return>", buscar_ruc_empresa)
        
        ctk.CTkLabel(f_empresa, text="🏦 Cuentas Bancarias de la Empresa", font=("Arial", 12, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(15, 5))
        f_bancos_container = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_bancos_container.pack(fill="x", padx=15, pady=0)
        bancos_peru = ["BCP", "BBVA", "Interbank", "Scotiabank", "Banco de la Nación", "BanBif", "Banco Pichincha", "Banco Falabella", "Banco Ripley", "Mibanco", "Caja Arequipa", "Caja Huancayo", "Caja Piura", "Caja Cusco", "Yape / Plin", "Otro"]
        filas_bancos = []

        f_header_bancos = ctk.CTkFrame(f_bancos_container, fg_color="transparent")
        f_header_bancos.pack(fill="x", pady=(0, 2))
        ctk.CTkLabel(f_header_bancos, text="Banco", width=180, anchor="w", font=("Arial", 9, "bold"), text_color="gray").pack(side="left", padx=(0, 5))
        ctk.CTkLabel(f_header_bancos, text="N° de Cuenta / CCI", width=280, anchor="w", font=("Arial", 9, "bold"), text_color="gray").pack(side="left", padx=5)
        ctk.CTkLabel(f_header_bancos, text="Fecha", width=100, anchor="w", font=("Arial", 9, "bold"), text_color="gray").pack(side="left", padx=5)
        ctk.CTkLabel(f_header_bancos, text="Saldo Inicial", width=110, anchor="w", font=("Arial", 9, "bold"), text_color="gray").pack(side="left", padx=5)

        def _parsear_monto(valor):
            """Convierte lo escrito por el usuario a un número (o None).

            Acepta los dos formatos habituales y los símbolos de moneda:
            «1.500,00» y «1,500.00» valen 1500; «11,25» y «11.25» valen 11,25.
            Así el saldo inicial no se deforma al mostrarlo ni al guardarlo.
            """
            if isinstance(valor, (int, float)):
                return float(valor)
            s = str(valor or "").strip()
            if not s:
                return None
            # Quita símbolos de moneda y cualquier letra o espacio.
            s = s.replace("S/.", "").replace("S/", "").replace("$", "")
            s = re.sub(r"[^\d.,+-]", "", s)
            if not re.search(r"\d", s):
                return None
            negativo = s.startswith("-")
            s = s.lstrip("+-")
            if "," in s and "." in s:
                # El separador que está MÁS A LA DERECHA es el decimal.
                if s.rfind(",") > s.rfind("."):
                    s = s.replace(".", "").replace(",", ".")
                else:
                    s = s.replace(",", "")
            elif "," in s or "." in s:
                separador = "," if "," in s else "."
                partes = s.split(separador)
                if len(partes) > 2:
                    s = "".join(partes)              # 1.234.567 / 1,234,567
                elif len(partes[1]) == 3 and 1 <= len(partes[0]) <= 3:
                    s = "".join(partes)              # 1.500 / 1,500 = mil quinientos
                else:
                    s = partes[0] + "." + partes[1]  # separador decimal
            try:
                numero = float(s)
            except ValueError:
                return None
            return -numero if negativo else numero

        def _formatear_monto(valor_str):
            """Muestra el monto con el formato_numero configurado (2 decimales)."""
            numero = _parsear_monto(valor_str)
            if numero is None:
                return str(valor_str or "").strip()
            texto = f"{numero:,.2f}"
            if config_actual.get("formato_numero", "1,000.00") == "1.000,00":
                texto = texto.replace(",", "X").replace(".", ",").replace("X", ".")
            return texto

        # --- Cuenta asignada para pagos de facturas del App Grifo ---
        f_grifo = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_grifo.pack(fill="x", padx=15, pady=(12, 0))
        ctk.CTkLabel(f_grifo, text="💳 Cuenta para pagos del App Grifo:", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        cmb_cuenta_grifo = ctk.CTkOptionMenu(f_grifo, values=["Ninguna"], width=320)
        cmb_cuenta_grifo.pack(side="left", padx=5)
        cmb_cuenta_grifo.set("Ninguna")
        ctk.CTkLabel(f_grifo, text="(se asigna automáticamente al llegar facturas del App Grifo)", font=("Arial", 9, "italic"), text_color="gray").pack(side="left", padx=5)

        # ⚙️ Desfase y tolerancia de App Grifo (solo Flota)
        f_grifo_dias = ctk.CTkFrame(f_empresa, fg_color="transparent")
        f_grifo_dias.pack(fill="x", padx=15, pady=(4, 0))
        ctk.CTkLabel(f_grifo_dias, text="Días de desfase App Grifo:", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        try:
            from config_nube import (cargar_desfase_app_grifo,
                                     cargar_tolerancia_app_grifo)
            _dias_grifo_cfg = cargar_desfase_app_grifo()
            _tol_grifo_cfg = cargar_tolerancia_app_grifo()
        except Exception:
            _dias_grifo_cfg, _tol_grifo_cfg = 3, 1
        ent_desfase_grifo = ctk.CTkEntry(f_grifo_dias, width=60)
        ent_desfase_grifo.pack(side="left", padx=5)
        ent_desfase_grifo.insert(0, str(_dias_grifo_cfg))
        ctk.CTkLabel(f_grifo_dias, text="Tolerancia ± (días):", font=("Arial", 11, "bold")).pack(side="left", padx=(16, 5))
        ent_tol_grifo = ctk.CTkEntry(f_grifo_dias, width=60)
        ent_tol_grifo.pack(side="left", padx=5)
        ent_tol_grifo.insert(0, str(_tol_grifo_cfg))
        ctk.CTkLabel(f_grifo_dias, text="(el desfase se suma a la fecha del asiento; la tolerancia solo sugiere)",
                     font=("Arial", 9, "italic"), text_color="gray").pack(side="left", padx=5)

        def _opciones_cuentas_grifo():
            opciones = ["Ninguna"]
            for _f, _cb, _ec, _ef, _es in filas_bancos:
                b = _cb.get().strip()
                c = _ec.get().strip()
                etiqueta = f"{b} - {c}".strip(" -")
                if etiqueta and etiqueta not in opciones:
                    opciones.append(etiqueta)
            return opciones

        def actualizar_cmb_grifo(preservar=True):
            actual = cmb_cuenta_grifo.get()
            opciones = _opciones_cuentas_grifo()
            cmb_cuenta_grifo.configure(values=opciones)
            if preservar and actual in opciones:
                cmb_cuenta_grifo.set(actual)
            else:
                cmb_cuenta_grifo.set("Ninguna")

        def agregar_fila_banco(banco="", cuenta="", fecha="", saldo_inicial=""):
            fila = ctk.CTkFrame(f_bancos_container, fg_color="transparent")
            fila.pack(fill="x", pady=2)
            cmb_banco = ctk.CTkComboBox(fila, values=bancos_peru, width=180)
            cmb_banco.pack(side="left", padx=(0, 5))
            cmb_banco.set(banco if banco else "BCP")
            ent_cuenta = ctk.CTkEntry(fila, width=280, placeholder_text="N° de Cuenta / CCI")
            ent_cuenta.pack(side="left", padx=5)
            ent_cuenta.insert(0, cuenta)
            ent_fecha = ctk.CTkEntry(fila, width=100, placeholder_text="DD/MM/AAAA")
            ent_fecha.pack(side="left", padx=5)
            ent_fecha.insert(0, fecha if fecha else datetime.now().strftime("%d/%m/%Y"))
            ent_saldo_inicial = ctk.CTkEntry(fila, width=110, placeholder_text="Saldo Inicial")
            ent_saldo_inicial.pack(side="left", padx=5)
            ent_saldo_inicial.insert(0, _formatear_monto(saldo_inicial) if saldo_inicial else "")

            def _formatear_saldo(event=None, entrada=ent_saldo_inicial):
                txt = entrada.get()
                formateado = _formatear_monto(txt)
                if formateado != txt:
                    entrada.delete(0, tk.END)
                    entrada.insert(0, formateado)
            ent_saldo_inicial.bind("<FocusOut>", _formatear_saldo)
            ent_saldo_inicial.bind("<Return>", _formatear_saldo)

            def remover_fila(f_eliminar=fila):
                f_eliminar.destroy()
                for item in filas_bancos:
                    if item[0] == f_eliminar:
                        filas_bancos.remove(item)
                        break
                actualizar_cmb_grifo()
            ctk.CTkButton(fila, text="❌", width=30, fg_color="#e74c3c", hover_color="#c0392b", command=remover_fila).pack(side="left", padx=5)
            filas_bancos.append((fila, cmb_banco, ent_cuenta, ent_fecha, ent_saldo_inicial))
            actualizar_cmb_grifo()
            
        ctk.CTkButton(f_empresa, text="➕ Agregar Banco", font=("Arial", 11, "bold"), width=120, fg_color="#27ae60", hover_color="#1e8449", command=agregar_fila_banco).pack(anchor="w", padx=15, pady=(5, 10))
        bancos_guardados = config_actual.get("cuentas_bancarias", [])
        if bancos_guardados:
            for b in bancos_guardados:
                agregar_fila_banco(b.get("banco", ""), b.get("cuenta", ""), b.get("fecha", ""), b.get("saldo_inicial", ""))
        else:
            agregar_fila_banco()

        # ==================================================
        # 🗑️ BORRAR FACTURAS DE COMPRA Y VENTA HASTA EL SALDO INICIAL
        # ==================================================
        def _fecha_de_config(texto):
            """Convierte la fecha escrita en la configuración a date (o None)."""
            texto = str(texto or "").strip()
            for fmt in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%Y/%m/%d"):
                try:
                    return datetime.strptime(texto, fmt).date()
                except Exception:
                    continue
            return None

        def borrar_facturas_hasta_saldo_inicial():
            """Elimina las facturas de COMPRA y VENTA anteriores a la fecha del saldo inicial."""
            _nl = chr(10)
            fechas = []
            for b in (cargar_bancos() or []):
                f = _fecha_de_config(b.get("fecha", ""))
                if f:
                    fechas.append(f)
            if not fechas:
                return messagebox.showwarning(
                    "Saldo inicial",
                    "Primero indique la FECHA del saldo inicial en las cuentas bancarias.",
                    parent=v_conf)
            corte = min(fechas)
            corte_txt = corte.strftime("%d/%m/%Y")

            conn = conectar_db(silencioso=True)
            if not conn:
                return messagebox.showerror("Sin conexión",
                                            "No se pudo conectar a la base de datos.", parent=v_conf)
            compras, ventas = [], []
            try:
                with conn.cursor() as c:
                    for tabla, lista in (("facturas_recibidas", compras), ("facturas_emitidas", ventas)):
                        try:
                            c.execute('SELECT id, COALESCE(fecha, \'\') FROM "%s"' % tabla)
                            for idf, f_txt in c.fetchall():
                                f = _fecha_de_config(f_txt)
                                if f and f < corte:
                                    lista.append(int(idf))
                        except Exception:
                            conn.rollback()
            finally:
                liberar_conexion(conn)

            if not compras and not ventas:
                return messagebox.showinfo(
                    "Sin facturas",
                    "No hay facturas de compra ni de venta con fecha hasta el %s." % corte_txt,
                    parent=v_conf)

            if not messagebox.askyesno(
                    "Eliminar facturas",
                    _nl.join([
                        "Se eliminarán DEFINITIVAMENTE las facturas con fecha ANTERIOR al %s "
                        "(fecha del saldo inicial):" % corte_txt,
                        "",
                        "  • Facturas de COMPRA: %d" % len(compras),
                        "  • Facturas de VENTA:  %d" % len(ventas),
                        "",
                        "También se borrarán sus pagos y cobros vinculados.",
                        "",
                        "¿Desea continuar?",
                    ]),
                    parent=v_conf):
                return

            borradas_c = borradas_v = 0
            conn = conectar_db(silencioso=True)
            if not conn:
                return
            try:
                with conn.cursor() as c:
                    if compras:
                        try:
                            c.execute("DELETE FROM pagos_comprobantes WHERE id_factura = ANY(%s)", (compras,))
                        except Exception:
                            conn.rollback()
                        try:
                            c.execute("DELETE FROM conciliacion_bancaria WHERE id_gasto_compras = ANY(%s)",
                                      (compras,))
                        except Exception:
                            conn.rollback()
                        c.execute("DELETE FROM facturas_recibidas WHERE id = ANY(%s)", (compras,))
                        borradas_c = c.rowcount
                        conn.commit()
                    if ventas:
                        try:
                            c.execute("DELETE FROM pagos_clientes WHERE id_factura = ANY(%s)", (ventas,))
                        except Exception:
                            conn.rollback()
                        c.execute("DELETE FROM facturas_emitidas WHERE id = ANY(%s)", (ventas,))
                        borradas_v = c.rowcount
                        conn.commit()
            except Exception as e:
                conn.rollback()
                return messagebox.showerror("Error",
                                            "No se pudieron eliminar las facturas:" + _nl + str(e),
                                            parent=v_conf)
            finally:
                liberar_conexion(conn)

            try:
                cache_sistema.invalidar()
            except Exception:
                pass
            try:
                registrar_auditoria(self.usuario_activo, "Configuración",
                                    "Eliminó facturas hasta el %s (compras %d, ventas %d)"
                                    % (corte_txt, borradas_c, borradas_v))
            except Exception:
                pass
            messagebox.showinfo(
                "Listo",
                _nl.join([
                    "Facturas eliminadas hasta el %s:" % corte_txt,
                    "",
                    "  • Compras: %d" % borradas_c,
                    "  • Ventas:  %d" % borradas_v,
                ]),
                parent=v_conf)

        ctk.CTkButton(f_empresa, text="🗑️ Borrar facturas de compra y venta hasta el saldo inicial",
                      font=("Arial", 11, "bold"), width=440, fg_color="#c0392b", hover_color="#922b21",
                      command=borrar_facturas_hasta_saldo_inicial).pack(anchor="w", padx=15, pady=(12, 2))
        ctk.CTkLabel(f_empresa, text="Elimina las facturas de COMPRA y VENTA con fecha ANTERIOR a la "
                                     "fecha del saldo inicial de las cuentas bancarias.",
                     font=("Arial", 9, "italic"), text_color="#7f8c8d",
                     wraplength=620, justify="left").pack(anchor="w", padx=15, pady=(0, 8))

        cuenta_grifo_guardada = config_actual.get("cuenta_grifo_pagos", "")
        actualizar_cmb_grifo(preservar=False)
        if cuenta_grifo_guardada and cuenta_grifo_guardada in _opciones_cuentas_grifo():
            cmb_cuenta_grifo.set(cuenta_grifo_guardada)
            
        f_sire = ctk.CTkFrame(f_scroll, corner_radius=10, fg_color="#f0fdf4", border_width=1, border_color="#bbf7d0")
        f_sire.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_sire, text="🔐 Credenciales de Acceso a SUNAT SIRE (Descarga de Compras)", font=("Arial", 14, "bold"), text_color="#166534").pack(anchor="w", padx=15, pady=(10, 5))
        f_sire_r1 = ctk.CTkFrame(f_sire, fg_color="transparent"); f_sire_r1.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_sire_r1, text="Usuario SOL:", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        ent_user_sol = ctk.CTkEntry(f_sire_r1, placeholder_text="Ej: MODDATOS"); ent_user_sol.pack(side="left", fill="x", expand=True, padx=5); ent_user_sol.insert(0, config_actual.get("usuario_sol", ""))
        ctk.CTkLabel(f_sire_r1, text="Clave SOL:", font=("Arial", 11, "bold"), width=100, anchor="w").pack(side="left", padx=(15, 5))
        ent_clave_sol = ctk.CTkEntry(f_sire_r1, show="*", placeholder_text="••••••••"); ent_clave_sol.pack(side="left", fill="x", expand=True, padx=5); ent_clave_sol.insert(0, config_actual.get("clave_sol", ""))
        f_sire_r2 = ctk.CTkFrame(f_sire, fg_color="transparent"); f_sire_r2.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_sire_r2, text="Client ID (API SIRE):", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        ent_client_id = ctk.CTkEntry(f_sire_r2); ent_client_id.pack(side="left", fill="x", expand=True, padx=5); ent_client_id.insert(0, config_actual.get("client_id_sire", ""))
        ctk.CTkLabel(f_sire_r2, text="Client Secret:", font=("Arial", 11, "bold"), width=100, anchor="w").pack(side="left", padx=(15, 5))
        ent_client_secret = ctk.CTkEntry(f_sire_r2, show="*"); ent_client_secret.pack(side="left", fill="x", expand=True, padx=5); ent_client_secret.insert(0, config_actual.get("client_secret_sire", ""))
        
        # ==================================================
        # 🖨️ ESCÁNER DE COMPROBANTES (OCR) — lo usa el módulo de Compras
        # ==================================================
        try:
            import escaner as mod_escaner
        except Exception:
            mod_escaner = None

        f_escaner = ctk.CTkFrame(f_scroll, corner_radius=10, fg_color="#ecfeff",
                                 border_width=1, border_color="#a5f3fc")
        f_escaner.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_escaner, text="🖨️ Escáner de Comprobantes de Compras (OCR)",
                     font=("Arial", 14, "bold"), text_color="#0e7490").pack(anchor="w", padx=15, pady=(10, 2))
        ctk.CTkLabel(f_escaner,
                     text="Lo usa el botón '🖨️ Escanear factura (OCR)' del módulo de Compras. "
                          "El equipo elegido se guarda solo para esta computadora.",
                     font=("Arial", 10, "italic"), text_color="gray").pack(anchor="w", padx=15)

        opciones_escaner = {
            "dpi": ["200", "300", "400", "600"],
            "color": ["Escala de grises", "Color", "Blanco y negro"],
            "origen": ["Cristal (una página a la vez)", "Alimentador (varias páginas)", "Automático"],
            "paginas": ["1", "2", "3", "5", "10", "20"],
            "ocr": ["Sí", "No"],
            "idioma": ["Automático", "Español", "Inglés", "Español + Inglés"],
            "optimizar": ["Sí", "No"],
            "modo": ["Automático (sin ventanas)", "Con la ventana de Windows"],
        }
        if mod_escaner is not None:
            opciones_escaner = {
                "dpi": mod_escaner.OPCIONES_DPI, "color": mod_escaner.OPCIONES_COLOR,
                "origen": mod_escaner.OPCIONES_ORIGEN, "paginas": mod_escaner.OPCIONES_PAGINAS,
                "ocr": mod_escaner.OPCIONES_OCR, "idioma": mod_escaner.OPCIONES_IDIOMA_OCR,
                "optimizar": mod_escaner.OPCIONES_OPTIMIZAR, "modo": mod_escaner.OPCIONES_MODO,
            }
        if mod_escaner is not None:
            cfg_escaner = mod_escaner.config_escaner(config_actual)
        else:
            cfg_escaner = {k: config_actual.get(k, "") for k in
                           ("escaner_dispositivo", "escaner_dpi", "escaner_color", "escaner_origen",
                            "escaner_paginas", "escaner_ocr", "escaner_idioma_ocr", "escaner_optimizar",
                            "escaner_modo", "escaner_carpeta")}
        cfg_escaner.setdefault("escaner_dpi", "300")
        cfg_escaner.setdefault("escaner_color", "Escala de grises")
        cfg_escaner.setdefault("escaner_origen", "Cristal (una página a la vez)")
        cfg_escaner.setdefault("escaner_paginas", "1")
        cfg_escaner.setdefault("escaner_ocr", "Sí")
        cfg_escaner.setdefault("escaner_idioma_ocr", "Automático")
        cfg_escaner.setdefault("escaner_optimizar", "Sí")
        cfg_escaner.setdefault("escaner_modo", "Automático (sin ventanas)")
        mapa_escaneres = {}          # nombre visible -> id de WIA

        f_esc_r0 = ctk.CTkFrame(f_escaner, fg_color="transparent")
        f_esc_r0.pack(fill="x", padx=15, pady=6)
        ctk.CTkLabel(f_esc_r0, text="Escáner:", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        cmb_escaner = ctk.CTkComboBox(f_esc_r0, values=["(pulse Detectar)"], width=330)
        cmb_escaner.pack(side="left", padx=(0, 8))
        lbl_esc_estado = ctk.CTkLabel(f_esc_r0, text="", font=("Arial", 10, "italic"), text_color="gray")
        lbl_esc_estado.pack(side="left")

        def detectar_escaneres():
            if mod_escaner is None:
                return lbl_esc_estado.configure(text="⚠️ No se pudo cargar escaner.py", text_color="#c0392b")
            lbl_esc_estado.configure(text="⏳ Buscando escáneres...", text_color="gray")

            def tarea():
                lista = mod_escaner.listar_escaneres()

                def pintar():
                    mapa_escaneres.clear()
                    for equipo in lista:
                        mapa_escaneres[equipo["nombre"]] = equipo["id"]
                    nombres = list(mapa_escaneres) or ["(no se detectó ningún escáner)"]
                    try:
                        cmb_escaner.configure(values=nombres)
                        actual = ""
                        for nombre_eq, ident in mapa_escaneres.items():
                            if ident and ident == cfg_escaner.get("escaner_dispositivo"):
                                actual = nombre_eq
                        if not actual and nombres and nombres[0].startswith("("):
                            actual = nombres[0]
                        cmb_escaner.set(actual or nombres[0])
                        en_mac = bool(mod_escaner is not None and
                                      getattr(mod_escaner, "es_mac", lambda: False)())
                        if lista:
                            texto_estado = "✅ %d equipo(s)" % len(lista)
                        elif en_mac:
                            texto_estado = ("⚠️ Ninguno por red: revise la wifi y el permiso de "
                                            "«Red local», o escriba la URL del escáner. (Ver ayuda)")
                        else:
                            texto_estado = ("⚠️ Ninguno: revise que la impresora esté encendida "
                                            "y conectada")
                        lbl_esc_estado.configure(text=texto_estado,
                                                 text_color=("#1e8449" if lista else "#c0392b"))
                        if not lista and en_mac:
                            try:
                                messagebox.showinfo(
                                    "No se encontro el escaner",
                                    "Se buscó la multifuncional por la red (AirScan) y no respondió." + chr(10) + chr(10) +
                                    "1) La impresora debe estar encendida y en la MISMA red wifi que la Mac "
                                    "(no en la red de invitados)." + chr(10) + chr(10) +
                                    "2) Autorice el acceso a la red local: Ajustes del Sistema → "
                                    "Privacidad y seguridad → Red local → active este programa." + chr(10) + chr(10) +
                                    "3) Si la impresora está por USB, use el modo «Con Image Capture» y luego "
                                    "«📄 Desde PDF»." + chr(10) + chr(10) +
                                    "4) O escriba su dirección en el campo «URL del escáner (Mac)», "
                                    "por ejemplo: http://192.168.1.50/eSCL",
                                    parent=getattr(self, "root", None))
                            except Exception as e_aviso:
                                print("Aviso - ayuda del escaner en Mac:", e_aviso)
                    except Exception:
                        pass
                try:
                    self.root.after(0, pintar)
                except Exception:
                    pass
            threading.Thread(target=tarea, daemon=True).start()

        ctk.CTkButton(f_esc_r0, text="🔄 Detectar", width=110, font=("Arial", 11, "bold"),
                      fg_color="#0e7490", hover_color="#155e75", command=detectar_escaneres).pack(side="left", padx=6)
        if cfg_escaner.get("escaner_dispositivo"):
            cmb_escaner.set("(el guardado: se usará al escanear)")
            mapa_escaneres["(el guardado: se usará al escanear)"] = cfg_escaner["escaner_dispositivo"]

        # 🖥️ En macOS el escaneo va por red (AirScan/eSCL): se puede indicar la URL
        f_esc_url = ctk.CTkFrame(f_escaner, fg_color="transparent")
        ent_esc_url = ctk.CTkEntry(f_esc_url,
                                   placeholder_text="(opcional) URL del escáner, ej: http://192.168.1.50/eSCL")
        ent_esc_url.insert(0, cfg_escaner.get("escaner_url", ""))
        lbl_esc_mac = ctk.CTkLabel(f_escaner,
                                   text="🖥️ En Mac (M1/M2) el escaneo va por red (AirScan): la impresora se "
                                        "detecta sola si está en la misma red; si no aparece, escriba aquí su URL.",
                                   font=("Arial", 9, "italic"), text_color="gray",
                                   wraplength=820, justify="left")
        try:
            if mod_escaner is not None and mod_escaner.es_mac():
                ctk.CTkLabel(f_esc_url, text="URL del escáner (Mac):", font=("Arial", 11, "bold"),
                             width=140, anchor="w").pack(side="left")
                ent_esc_url.pack(side="left", fill="x", expand=True, padx=(0, 8))
                f_esc_url.pack(fill="x", padx=15, pady=4)
                lbl_esc_mac.pack(anchor="w", padx=15)
        except Exception:
            pass

        f_esc_r1 = ctk.CTkFrame(f_escaner, fg_color="transparent")
        f_esc_r1.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_esc_r1, text="Resolución (ppp):", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        cmb_esc_dpi = ctk.CTkOptionMenu(f_esc_r1, values=opciones_escaner["dpi"], width=100)
        cmb_esc_dpi.set(cfg_escaner.get("escaner_dpi", "300")); cmb_esc_dpi.pack(side="left")
        ctk.CTkLabel(f_esc_r1, text="Color:", font=("Arial", 11, "bold"), width=60, anchor="e").pack(side="left", padx=(15, 5))
        cmb_esc_color = ctk.CTkOptionMenu(f_esc_r1, values=opciones_escaner["color"], width=170)
        cmb_esc_color.set(cfg_escaner.get("escaner_color", "Escala de grises")); cmb_esc_color.pack(side="left")

        f_esc_r2 = ctk.CTkFrame(f_escaner, fg_color="transparent")
        f_esc_r2.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_esc_r2, text="Origen del papel:", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        cmb_esc_origen = ctk.CTkOptionMenu(f_esc_r2, values=opciones_escaner["origen"], width=250)
        cmb_esc_origen.set(cfg_escaner.get("escaner_origen", "Cristal (una página a la vez)")); cmb_esc_origen.pack(side="left")
        ctk.CTkLabel(f_esc_r2, text="Páginas:", font=("Arial", 11, "bold"), width=60, anchor="e").pack(side="left", padx=(15, 5))
        cmb_esc_paginas = ctk.CTkOptionMenu(f_esc_r2, values=opciones_escaner["paginas"], width=80)
        cmb_esc_paginas.set(cfg_escaner.get("escaner_paginas", "1")); cmb_esc_paginas.pack(side="left")

        f_esc_r3 = ctk.CTkFrame(f_escaner, fg_color="transparent")
        f_esc_r3.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_esc_r3, text="Leer con OCR:", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        cmb_esc_ocr = ctk.CTkOptionMenu(f_esc_r3, values=opciones_escaner["ocr"], width=90)
        cmb_esc_ocr.set(cfg_escaner.get("escaner_ocr", "Sí")); cmb_esc_ocr.pack(side="left")
        ctk.CTkLabel(f_esc_r3, text="Idioma OCR:", font=("Arial", 11, "bold"), width=90, anchor="e").pack(side="left", padx=(15, 5))
        cmb_esc_idioma = ctk.CTkOptionMenu(f_esc_r3, values=opciones_escaner["idioma"], width=160)
        cmb_esc_idioma.set(cfg_escaner.get("escaner_idioma_ocr", "Automático")); cmb_esc_idioma.pack(side="left")
        ctk.CTkLabel(f_esc_r3, text="Reducir peso:", font=("Arial", 11, "bold"), width=100, anchor="e").pack(side="left", padx=(15, 5))
        cmb_esc_optimizar = ctk.CTkOptionMenu(f_esc_r3, values=opciones_escaner["optimizar"], width=80)
        cmb_esc_optimizar.set(cfg_escaner.get("escaner_optimizar", "Sí")); cmb_esc_optimizar.pack(side="left")

        f_esc_r4 = ctk.CTkFrame(f_escaner, fg_color="transparent")
        f_esc_r4.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_esc_r4, text="Modo de escaneo:", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        cmb_esc_modo = ctk.CTkOptionMenu(f_esc_r4, values=opciones_escaner["modo"], width=250)
        cmb_esc_modo.set(cfg_escaner.get("escaner_modo", "Automático (sin ventanas)")); cmb_esc_modo.pack(side="left")
        ctk.CTkLabel(f_esc_r4, text="(el 2° abre el cuadro del sistema para elegir el equipo)",
                     font=("Arial", 9, "italic"), text_color="gray").pack(side="left", padx=8)

        f_esc_r5 = ctk.CTkFrame(f_escaner, fg_color="transparent")
        f_esc_r5.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_esc_r5, text="Carpeta de escaneos:", font=("Arial", 11, "bold"), width=140, anchor="w").pack(side="left")
        ent_esc_carpeta = ctk.CTkEntry(f_esc_r5, placeholder_text="(vacío = carpeta de la nube del sistema)")
        ent_esc_carpeta.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ent_esc_carpeta.insert(0, cfg_escaner.get("escaner_carpeta", "") or config_actual.get("escaner_carpeta", ""))

        def _config_escaner_formulario():
            nombre_eq = cmb_escaner.get().strip()
            ident = mapa_escaneres.get(nombre_eq, "")
            if not ident and nombre_eq and not nombre_eq.startswith("("):
                ident = cfg_escaner.get("escaner_dispositivo", "")
            return {"escaner_dispositivo": ident,
                    "escaner_dpi": cmb_esc_dpi.get(), "escaner_color": cmb_esc_color.get(),
                    "escaner_origen": cmb_esc_origen.get(), "escaner_paginas": cmb_esc_paginas.get(),
                    "escaner_ocr": cmb_esc_ocr.get(), "escaner_idioma_ocr": cmb_esc_idioma.get(),
                    "escaner_optimizar": cmb_esc_optimizar.get(), "escaner_modo": cmb_esc_modo.get(),
                    "escaner_carpeta": ent_esc_carpeta.get().strip(),
                "escaner_url": ent_esc_url.get().strip(),
                    "ruta_drive": ent_drive.get().strip() or config_actual.get("ruta_drive", "")}

        def probar_escaneo():
            if mod_escaner is None:
                return messagebox.showerror("Escáner", "No se pudo cargar el módulo escaner.py.", parent=v_conf)
            if not mod_escaner.sistema_soportado():
                return messagebox.showinfo("Escáner", "El escaneo está disponible en Windows y en macOS (M1/M2).", parent=v_conf)
            prog = ctk.CTkToplevel(v_conf)
            prog.title("Prueba de escaneo")
            prog.geometry("430x150"); prog.transient(v_conf); prog.grab_set()
            ctk.CTkLabel(prog, text="🖨️ Escaneando una página de prueba...", font=("Arial", 12, "bold"),
                         text_color="#1f538d").pack(pady=(22, 6))
            ctk.CTkLabel(prog, text="Coloque una hoja en el escáner.", font=("Arial", 10),
                         text_color="gray").pack()
            barra_p = ctk.CTkProgressBar(prog, width=330, mode="indeterminate"); barra_p.pack(pady=10); barra_p.start()

            def tarea():
                cfg = _config_escaner_formulario()
                cfg["escaner_paginas"] = "1"
                res = mod_escaner.procesar_factura(cfg)

                def mostrar():
                    try:
                        prog.grab_release(); prog.destroy()
                    except Exception:
                        pass
                    if not res.get("ok"):
                        return messagebox.showerror("Prueba de escaneo",
                                                    str(res.get("error") or "No se pudo escanear."), parent=v_conf)
                    texto = (res.get("texto") or "").strip()
                    resumen = (f"✅ Escaneo correcto.\n\nPáginas: {len(res.get('paginas') or [])}\n"
                               f"PDF: {res.get('pdf')}\n\n"
                               f"OCR ({res.get('ocr', {}).get('motor', 'Windows OCR')}):\n"
                               f"{(texto[:400] + '...') if len(texto) > 400 else (texto or '(no reconoció texto)')}")
                    if res.get("aviso"):
                        resumen += f"\n\nAviso: {res['aviso']}"
                    messagebox.showinfo("Prueba de escaneo", resumen, parent=v_conf)
                try:
                    self.root.after(0, mostrar)
                except Exception:
                    pass
            threading.Thread(target=tarea, daemon=True).start()

        f_esc_r6 = ctk.CTkFrame(f_escaner, fg_color="transparent")
        f_esc_r6.pack(fill="x", padx=15, pady=(6, 10))
        ctk.CTkButton(f_esc_r6, text="🧪 Probar escaneo (1 página)", width=200, font=("Arial", 11, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449", command=probar_escaneo).pack(side="left")
        ctk.CTkLabel(f_esc_r6, text="Guarde la configuración para que Compras use estos ajustes.",
                     font=("Arial", 9, "italic"), text_color="gray").pack(side="left", padx=10)

        f_fe = ctk.CTkFrame(f_scroll, corner_radius=10, fg_color="#f0f4f8", border_width=1, border_color="#d0d7de")
        f_fe.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_fe, text="⚡ Facturación Electrónica Directa (Emisión de Ventas)", font=("Arial", 14, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(10, 5))
        f_fe_row1 = ctk.CTkFrame(f_fe, fg_color="transparent"); f_fe_row1.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_fe_row1, text="Proveedor Servicio PSE:", font=("Arial", 11, "bold"), width=150, anchor="w").pack(side="left")
        cmb_pse = ctk.CTkOptionMenu(f_fe_row1, values=["Nubefact", "Facturactiva", "Efact", "Bsale"], width=220); cmb_pse.pack(side="left", padx=5); cmb_pse.set(config_actual.get("proveedor_fe", "Nubefact"))
        f_fe_row2 = ctk.CTkFrame(f_fe, fg_color="transparent"); f_fe_row2.pack(fill="x", padx=15, pady=4)
        ctk.CTkLabel(f_fe_row2, text="Ruta API (Endpoint):", font=("Arial", 11, "bold"), width=150, anchor="w").pack(side="left")
        ent_url_api = ctk.CTkEntry(f_fe_row2); ent_url_api.pack(side="left", fill="x", expand=True, padx=5); ent_url_api.insert(0, config_actual.get("url_api_fe", ""))
        f_fe_row3 = ctk.CTkFrame(f_fe, fg_color="transparent"); f_fe_row3.pack(fill="x", padx=15, pady=(4, 8))
        ctk.CTkLabel(f_fe_row3, text="Token de Autorización:", font=("Arial", 11, "bold"), width=150, anchor="w").pack(side="left")
        ent_token_api = ctk.CTkEntry(f_fe_row3, show="*"); ent_token_api.pack(side="left", fill="x", expand=True, padx=5); ent_token_api.insert(0, config_actual.get("token_api_fe", ""))
        
        f_2fa = ctk.CTkFrame(f_scroll, corner_radius=10, fg_color="#fff3cd", border_width=1, border_color="#ffeeba")
        f_2fa.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_2fa, text="🛡️ Seguridad: Clave Dinámica (OTP) para SUNAT", font=("Arial", 14, "bold"), text_color="#856404").pack(anchor="w", padx=15, pady=(10, 5))
        f_2fa_m = ctk.CTkFrame(f_2fa, fg_color="transparent"); f_2fa_m.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_2fa_m, text="Método de Envío OTP:", font=("Arial", 11, "bold"), width=150, anchor="w").pack(side="left")
        cmb_2fa = ctk.CTkOptionMenu(f_2fa_m, values=["Inactivo", "Telegram (Gratis)", "Correo Electrónico (Gratis)", "SMS Twilio (De Pago)"], width=250); cmb_2fa.pack(side="left", padx=5); cmb_2fa.set(config_actual.get("2fa_metodo", "Inactivo"))
        
        f_tel = ctk.CTkFrame(f_2fa, fg_color="transparent")
        ctk.CTkLabel(f_tel, text="Bot Token:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=0, column=0, sticky="w", pady=4)
        ent_tel_token = ctk.CTkEntry(f_tel, width=350); ent_tel_token.grid(row=0, column=1, sticky="w", pady=4); ent_tel_token.insert(0, config_actual.get("tel_bot_token", ""))
        ctk.CTkLabel(f_tel, text="Chat ID:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=1, column=0, sticky="w", pady=4)
        ent_tel_chat = ctk.CTkEntry(f_tel, width=350); ent_tel_chat.grid(row=1, column=1, sticky="w", pady=4); ent_tel_chat.insert(0, config_actual.get("tel_chat_id", ""))
        
        f_mail = ctk.CTkFrame(f_2fa, fg_color="transparent")
        ctk.CTkLabel(f_mail, text="Servidor SMTP:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=0, column=0, sticky="w", pady=4)
        ent_mail_smtp = ctk.CTkEntry(f_mail, width=200); ent_mail_smtp.grid(row=0, column=1, sticky="w", pady=4); ent_mail_smtp.insert(0, config_actual.get("email_smtp", "smtp.gmail.com"))
        ctk.CTkLabel(f_mail, text="Puerto:", font=("Arial", 11, "bold"), width=60, anchor="w").grid(row=0, column=2, sticky="w", padx=(10, 0), pady=4)
        ent_mail_port = ctk.CTkEntry(f_mail, width=80); ent_mail_port.grid(row=0, column=3, sticky="w", pady=4); ent_mail_port.insert(0, config_actual.get("email_port", "587"))
        ctk.CTkLabel(f_mail, text="Tu Correo:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=1, column=0, sticky="w", pady=4)
        ent_mail_user = ctk.CTkEntry(f_mail, width=350); ent_mail_user.grid(row=1, column=1, columnspan=3, sticky="w", pady=4); ent_mail_user.insert(0, config_actual.get("email_user", ""))
        ctk.CTkLabel(f_mail, text="Clave de App:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=2, column=0, sticky="w", pady=4)
        ent_mail_pass = ctk.CTkEntry(f_mail, width=350, show="*"); ent_mail_pass.grid(row=2, column=1, columnspan=3, sticky="w", pady=4); ent_mail_pass.insert(0, config_actual.get("email_pass", ""))
        ctk.CTkLabel(f_mail, text="Enviar a:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=3, column=0, sticky="w", pady=4)
        ent_mail_dest = ctk.CTkEntry(f_mail, width=350); ent_mail_dest.grid(row=3, column=1, columnspan=3, sticky="w", pady=4); ent_mail_dest.insert(0, config_actual.get("email_dest", ""))
        
        f_sms = ctk.CTkFrame(f_2fa, fg_color="transparent")
        ctk.CTkLabel(f_sms, text="Account SID:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=0, column=0, sticky="w", pady=4)
        ent_twi_sid = ctk.CTkEntry(f_sms, width=350); ent_twi_sid.grid(row=0, column=1, sticky="w", pady=4); ent_twi_sid.insert(0, config_actual.get("twi_sid", ""))
        ctk.CTkLabel(f_sms, text="Auth Token:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=1, column=0, sticky="w", pady=4)
        ent_twi_token = ctk.CTkEntry(f_sms, width=350, show="*"); ent_twi_token.grid(row=1, column=1, sticky="w", pady=4); ent_twi_token.insert(0, config_actual.get("twi_token", ""))
        ctk.CTkLabel(f_sms, text="N° Twilio:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=2, column=0, sticky="w", pady=4)
        ent_twi_from = ctk.CTkEntry(f_sms, width=350); ent_twi_from.grid(row=2, column=1, sticky="w", pady=4); ent_twi_from.insert(0, config_actual.get("twi_from", ""))
        ctk.CTkLabel(f_sms, text="N° Destino:", font=("Arial", 11, "bold"), width=100, anchor="w").grid(row=3, column=0, sticky="w", pady=4)
        ent_twi_to = ctk.CTkEntry(f_sms, width=350); ent_twi_to.grid(row=3, column=1, sticky="w", pady=4); ent_twi_to.insert(0, config_actual.get("twi_to", ""))

        def actualizar_ui_2fa(choice):
            f_tel.pack_forget(); f_mail.pack_forget(); f_sms.pack_forget()
            if "Telegram" in choice: f_tel.pack(fill="x", padx=15, pady=5)
            elif "Correo" in choice: f_mail.pack(fill="x", padx=15, pady=5)
            elif "SMS" in choice: f_sms.pack(fill="x", padx=15, pady=5)
        cmb_2fa.configure(command=actualizar_ui_2fa)
        actualizar_ui_2fa(cmb_2fa.get())
        
        f_logo_docs = ctk.CTkFrame(f_scroll, corner_radius=10)
        f_logo_docs.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_logo_docs, text="🖼️ Logo del Encabezado (Cálculo de Cobranza y Órdenes de Compra)", font=("Arial", 14, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(10, 10))
        f_ruta_logo = ctk.CTkFrame(f_logo_docs, fg_color="transparent")
        f_ruta_logo.pack(fill="x", padx=15, pady=(0, 10))
        ent_logo = ctk.CTkEntry(f_ruta_logo, placeholder_text="Ruta de la imagen (JPG/PNG)")
        ent_logo.pack(side="left", fill="x", expand=True, padx=(0, 10))
        ent_logo.insert(0, config_actual.get("ruta_logo_cotizacion", ""))

        f_logo_preview = ctk.CTkFrame(f_logo_docs, fg_color="transparent")
        f_logo_preview.pack(fill="x", padx=15, pady=(0, 10))
        lbl_logo_preview = ctk.CTkLabel(f_logo_preview, text="Sin vista previa", width=150, height=40, fg_color="#eef2f7", corner_radius=8, anchor="center")
        lbl_logo_preview.pack(side="left", padx=(0, 10))

        def _actualizar_vista_previa(ruta):
            try:
                if PIL_DISPONIBLE and ruta and os.path.exists(ruta):
                    img = Image.open(ruta).convert("RGBA")
                    ancho, alto = img.width, img.height
                    # Muestra el logo a su tamaño real; solo se limita si es muy
                    # grande para no romper la ventana de configuración.
                    max_ancho = 900
                    if ancho > max_ancho:
                        alto = int(alto * (max_ancho / ancho))
                        ancho = max_ancho
                    ctk_img = ctk.CTkImage(light_image=img, dark_image=img, size=(ancho, alto))
                    lbl_logo_preview.configure(image=ctk_img, text="", width=ancho, height=alto)
                    lbl_logo_preview._img = ctk_img
                else:
                    _quitar_imagen_label(lbl_logo_preview)
                    lbl_logo_preview.configure(image=None, text="Sin vista previa", width=150, height=40)
            except Exception:
                _quitar_imagen_label(lbl_logo_preview)
                lbl_logo_preview.configure(image=None, text="No se pudo cargar", width=150, height=40)

        _actualizar_vista_previa(config_actual.get("ruta_logo_cotizacion", ""))

        def abrir_dialogo_nativo(crear_dialogo, al_seleccionar):
            # 🚀 FIX macOS: libera el grab modal y DIFIERE la apertura del diálogo
            # nativo con after(). Abrir el panel en el mismo callback con un grab
            # activo (Toplevel con grab_set) puede cerrar abruptamente la app
            # (segfault de Tk/Aqua). El after() deja que Tk procese la liberación
            # del grab antes de que el panel nativo tome el foco. Tampoco se pasa
            # 'parent' al selector por el mismo motivo.
            try:
                v_conf.grab_release()
            except Exception:
                pass
            # Desactiva temporalmente el "siempre al frente" para que el
            # selector nativo de archivos/carpetas pueda abrirse POR DELANTE
            # de la ventana de configuración (si no, -topmost lo tapa).
            try:
                v_conf.attributes("-topmost", False)
            except Exception:
                pass

            def _abrir():
                try:
                    ruta = crear_dialogo()
                except Exception as e:
                    messagebox.showerror("Error", f"No se pudo abrir el selector de archivos:\n{e}", parent=v_conf)
                    ruta = None
                finally:
                    try:
                        # Restaura el "siempre al frente" y trae la ventana de
                        # configuración de vuelta al frente tras cerrar el selector.
                        v_conf.attributes("-topmost", True)
                    except Exception:
                        pass
                    try:
                        v_conf.lift()
                        v_conf.focus_force()
                    except Exception:
                        pass
                    try:
                        v_conf.grab_set()
                    except Exception:
                        pass
                if ruta and al_seleccionar:
                    al_seleccionar(ruta)

            v_conf.after(150, _abrir)

        def buscar_logo_docs():
            def _poner_ruta(ruta):
                if not ruta:
                    return
                ruta_final = guardar_logo_en_programa(ruta, ent_drive.get().strip())
                ent_logo.delete(0, tk.END)
                ent_logo.insert(0, ruta_final)
                _actualizar_vista_previa(ruta_final)
            abrir_dialogo_nativo(
                lambda: seleccionar_archivo_dialogo(
                    titulo="Seleccionar Logo",
                    tipos=[("Imágenes", "*.png *.jpg *.jpeg")]),
                _poner_ruta)

        def quitar_logo():
            ent_logo.delete(0, tk.END)
            _actualizar_vista_previa("")
        ctk.CTkButton(f_ruta_logo, text="📂 Buscar Imagen", width=140, command=buscar_logo_docs).pack(side="right")
        ctk.CTkButton(f_ruta_logo, text="🗑️ Quitar", width=90, fg_color="#e74c3c", hover_color="#c0392b", command=quitar_logo).pack(side="right", padx=(0, 5))

        f_region = ctk.CTkFrame(f_scroll, corner_radius=10)
        f_region.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_region, text="🌍 Preferencias Regionales y Sincronización", font=("Arial", 14, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(10, 10))
        
        f_mon = ctk.CTkFrame(f_region, fg_color="transparent")
        f_mon.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_mon, text="Símbolo de Moneda:", font=("Arial", 11, "bold"), width=180, anchor="w").pack(side="left")
        cmb_moneda = ctk.CTkOptionMenu(f_mon, values=["S/.", "$", "€", "Bs.", "CLP$", "COP$", "MXN$"], width=180)
        cmb_moneda.pack(side="left")
        cmb_moneda.set(config_actual.get("simbolo_moneda", "S/."))
        
        f_num = ctk.CTkFrame(f_region, fg_color="transparent")
        f_num.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_num, text="Formato Decimal:", font=("Arial", 11, "bold"), width=180, anchor="w").pack(side="left")
        cmb_num = ctk.CTkOptionMenu(f_num, values=["1,000.00", "1.000,00"], width=180)
        cmb_num.pack(side="left")
        cmb_num.set(config_actual.get("formato_numero", "1,000.00"))
        
        f_fec = ctk.CTkFrame(f_region, fg_color="transparent")
        f_fec.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_fec, text="Formato de Fecha:", font=("Arial", 11, "bold"), width=180, anchor="w").pack(side="left")
        cmb_fecha = ctk.CTkOptionMenu(f_fec, values=["DD/MM/AAAA", "MM/DD/AAAA"], width=180)
        cmb_fecha.pack(side="left")
        cmb_fecha.set(config_actual.get("formato_fecha", "DD/MM/AAAA"))


        ctk.CTkLabel(f_region, text="☁️ Sincronización en la Nube (Rclone - Google Drive)", font=("Arial", 12, "bold")).pack(anchor="w", padx=15, pady=(15, 5))

        f_rclone_1 = ctk.CTkFrame(f_region, fg_color="transparent")
        f_rclone_1.pack(fill="x", padx=15, pady=2)
        ctk.CTkLabel(f_rclone_1, text="Carpeta Local:", font=("Arial", 11, "bold"), width=120, anchor="w").pack(side="left")
        ent_drive = ctk.CTkEntry(f_rclone_1, placeholder_text="Ej: ~/Documents/ArchivosFlota")
        ent_drive.pack(side="left", fill="x", expand=True, padx=(0, 5))
        ent_drive.insert(0, config_actual.get("ruta_drive", ""))

        def buscar_carpeta_drive():
            def _poner_carpeta(carpeta):
                ent_drive.delete(0, tk.END)
                ent_drive.insert(0, carpeta)
            abrir_dialogo_nativo(
                lambda: seleccionar_carpeta_dialogo(titulo="Seleccionar Carpeta Local"),
                _poner_carpeta)

        ctk.CTkButton(f_rclone_1, text="📁 Buscar", width=100, command=buscar_carpeta_drive).pack(side="right")

        f_rclone_2 = ctk.CTkFrame(f_region, fg_color="transparent")
        f_rclone_2.pack(fill="x", padx=15, pady=2)

        ctk.CTkLabel(f_rclone_2, text="Nombre Remote:", font=("Arial", 11, "bold"), width=120, anchor="w").pack(side="left")
        ent_rclone_remote = ctk.CTkEntry(f_rclone_2, placeholder_text="Ej: gdrive:")
        ent_rclone_remote.pack(side="left", fill="x", expand=True, padx=(0, 15))
        ent_rclone_remote.insert(0, config_actual.get("rclone_remote", "gdrive:"))

        ctk.CTkLabel(f_rclone_2, text="Carpeta Nube:", font=("Arial", 11, "bold"), width=90, anchor="w").pack(side="left")
        ent_rclone_nube = ctk.CTkEntry(f_rclone_2, placeholder_text="Ej: BLACK RIDERS - SISTEMA")
        ent_rclone_nube.pack(side="left", fill="x", expand=True, padx=(0, 5))
        ent_rclone_nube.insert(0, config_actual.get("rclone_ruta_nube", "BLACK RIDERS - SISTEMA"))

        # Registro en Supabase (first-write-wins) de la sincronización en la nube.
        rclone_reg = cargar_rclone_sync() or {}
        es_propietario = (rclone_reg.get("linked_by_device") or "") == device_id

        def _datos_sync_actual():
            return {
                "rclone_remote": ent_rclone_remote.get().strip(),
                "rclone_ruta_nube": ent_rclone_nube.get().strip(),
            }

        def _refrescar_estado_sync():
            reg = cargar_rclone_sync() or {}
            es_prop = (reg.get("linked_by_device") or "") == device_id
            btn_borrar.configure(state="normal" if es_prop else "disabled")
            if es_prop:
                lbl_propietario.configure(text="☁️ Registro Nube: este equipo (propietario)", text_color="#27ae60")
            elif reg:
                lbl_propietario.configure(text="☁️ Registro Nube: registrado por OTRO equipo (solo lectura)", text_color="#d35400")
            else:
                lbl_propietario.configure(text="☁️ Registro Nube: aún sin registrar", text_color="gray")

        def registrar_sync_nube():
            """Registra en Supabase SOLO si aún no existe (el primero gana) y
            refresca el botón de borrado según quién sea el propietario."""
            datos = _datos_sync_actual()
            datos["linked_by_device"] = device_id
            datos["linked_at"] = datetime.now().strftime("%d/%m/%Y %H:%M:%S")
            registrar_rclone_sync(datos)
            _refrescar_estado_sync()

        def borrar_registro_rclone():
            reg = cargar_rclone_sync() or {}
            if (reg.get("linked_by_device") or "") != device_id:
                messagebox.showwarning(
                    "Acción no permitida",
                    "Solo el equipo que realizó el enlace con Rclone puede borrar este registro.",
                    parent=v_conf)
                return
            if not messagebox.askyesno(
                "Borrar Registro de Nube",
                "Se eliminará la configuración de sincronización en la nube registrada por este equipo.\n\n"
                "Después, cualquier equipo podrá registrar una nueva configuración.\n\n"
                "¿Deseas continuar?",
                parent=v_conf):
                return
            if borrar_rclone_sync():
                # También se elimina el token compartido: así ningún equipo
                # esclavo seguirá usando la cuenta anterior.
                borrar_rclone_token()
                messagebox.showinfo(
                    "Registro Borrado",
                    "El registro de sincronización y su token compartido fueron eliminados.\n\n"
                    "Guarda los cambios si deseas registrar una nueva configuración desde este equipo.",
                    parent=v_conf)
                _refrescar_estado_sync()
            else:
                messagebox.showerror(
                    "Error",
                    "No se pudo borrar el registro de la nube. Revisa la conexión a Internet.",
                    parent=v_conf)

        def vincular_drive_automatico():
            # 🔒 Si ya existe una cuenta registrada por el EQUIPO PRINCIPAL y este
            # equipo no es el dueño, no se permite vincular OTRA cuenta: la
            # información podría guardarse en otro lugar.
            try:
                from politica_almacenamiento import estado_almacenamiento, reparar_cuenta_principal
                est = estado_almacenamiento(forzar=True)
                if est.get("principal_definido") and not est.get("es_principal"):
                    if messagebox.askyesno(
                            "Cuenta del equipo principal",
                            "Este sistema ya tiene una cuenta de Rclone registrada por el EQUIPO PRINCIPAL, "
                            "y todos los equipos deben usar ESA MISMA cuenta para que la información no se "
                            "guarde en otro lugar.\n\n"
                            "No está permitido vincular otra cuenta en este equipo.\n\n"
                            "¿Deseas usar la cuenta del equipo principal en este equipo ahora?",
                            parent=v_conf):
                        ok, msg = reparar_cuenta_principal()
                        (messagebox.showinfo if ok else messagebox.showwarning)(
                            "Cuenta del equipo principal", msg, parent=v_conf)
                    return
            except ImportError:
                pass

            remote = ent_rclone_remote.get().strip().replace(":", "")
            if not remote:
                remote = "gdrive"
            # Mantener el campo consistente con el remote que se va a vincular.
            if not ent_rclone_remote.get().strip():
                ent_rclone_remote.delete(0, tk.END)
                ent_rclone_remote.insert(0, remote + ":")
            cmd_rclone = obtener_comando_rclone()
            args_cfg = _argumentos_config_rclone()

            msg = ("Se abrirá el navegador web automáticamente.\n\n"
                   "1. Selecciona tu cuenta de Google.\n"
                   "2. Concede todos los permisos que solicite.\n"
                   "3. Cuando veas el mensaje de 'Success!', cierra el navegador y presiona Aceptar aquí.")
            messagebox.showinfo("Vincular Google Drive", msg, parent=v_conf)

            try:
                kwargs = {}
                if sys.platform == "win32":
                    kwargs["creationflags"] = 0x08000000
                # 300 s: el inicio de sesión de Google en el navegador puede tardar
                # más de un minuto y antes se cortaba la vinculación a los 60 s.
                result = vincular_rclone_drive(cmd_rclone, args_cfg, remote, kwargs)
                if result.returncode == 0:
                    # Este equipo queda registrado como propietario de la
                    # sincronización (el primero que lo registra es "el de siempre").
                    registrar_sync_nube()
                    # Sube el token cifrado a Supabase solo si quedó como propietario.
                    reg = cargar_rclone_sync() or {}
                    if (reg.get("linked_by_device") or "") == device_id:
                        subir_token_rclone_nube()
                    messagebox.showinfo("Éxito", "¡Google Drive vinculado correctamente!\n\nEste equipo quedó registrado como propietario de la sincronización y su token fue compartido (cifrado) con los demás equipos.\nYa puedes realizar la prueba de conexión.", parent=v_conf)
                else:
                    detalle = result.stderr or ""
                    if _rclone_puerto_ocupado(detalle):
                        detalle += ("\n\n\U0001F4A1 El puerto " + str(PUERTO_AUTH_RCLONE) +
                                    " estaba ocupado por otro rclone. La aplicacion ya lo libero: "
                                    "vuelva a pulsar \u00ab\U0001F517 Vincular Cuenta Auto\u00bb.")
                    messagebox.showerror("Error", f"Falló la vinculación:\n{detalle}", parent=v_conf)
            except Exception as e:
                messagebox.showerror("Error Crítico", f"No se pudo ejecutar Rclone:\n{e}", parent=v_conf)

        def probar_rclone():
            remote = ent_rclone_remote.get().strip()
            nube = ent_rclone_nube.get().strip()
            local = os.path.expanduser(normalizar_ruta_local(ent_drive.get().strip()))
            
            if not remote:
                messagebox.showwarning("Aviso", "Ingresa el nombre del remote primero.", parent=v_conf)
                return
                
            if not local:
                default_local = os.path.join(os.path.expanduser("~"), "BlackRiders_Archivos")
                ent_drive.delete(0, tk.END)
                ent_drive.insert(0, default_local)
                local = default_local
                os.makedirs(local, exist_ok=True)
                messagebox.showinfo("Atención: Carpeta Local Automática", 
                                    f"Para sincronizar, el sistema necesita una carpeta local válida.\n\n"
                                    f"Hemos creado y asignado por defecto:\n{local}\n\n"
                                    "Los archivos se guardarán aquí y luego se enviarán a la nube.", parent=v_conf)
                
            cmd_rclone = obtener_comando_rclone()
            args_cfg = _argumentos_config_rclone()

            # Asegura que el token compartido esté en el rclone.conf local.
            sincronizar_token_rclone_local()

            kwargs = {}
            if sys.platform == "win32":
                kwargs["creationflags"] = 0x08000000

            try:
                subprocess.run([cmd_rclone, *args_cfg, "version"], check=True, capture_output=True, timeout=10, **kwargs)
                result = subprocess.run([cmd_rclone, *args_cfg, "about", remote], capture_output=True, text=True,
                                        encoding="utf-8", errors="replace", timeout=60, **kwargs)
                
                if result.returncode == 0:
                    msg_adicional = ""
                    if nube:
                        ruta_remota = f"{remote}{nube}" if remote.endswith(":") else f"{remote}:{nube}"
                        res_mkdir = subprocess.run([cmd_rclone, *args_cfg, "mkdir", ruta_remota], capture_output=True, text=True,
                                                   encoding="utf-8", errors="replace", timeout=180, **kwargs)
                        if res_mkdir.returncode == 0:
                            msg_adicional = f"\n\n📁 Se verificó/creó la carpeta en la nube: '{nube}'"
                            lanzar_sync_background()
                        else:
                            msg_adicional = f"\n\n⚠️ No se pudo crear la carpeta en la nube. Detalle:\n{res_mkdir.stderr}"

                    messagebox.showinfo("Conexión Exitosa", f"¡Rclone detectado y conectado correctamente a '{remote}'!\n\nInfo de tu Google Drive:\n{result.stdout}{msg_adicional}", parent=v_conf)
                else:
                    messagebox.showerror("Error Rclone", f"Rclone falló al conectar a '{remote}'.\n¿Configuraste bien el remote?\n\nDetalle:\n{result.stderr}", parent=v_conf)
            except FileNotFoundError:
                messagebox.showerror("No encontrado", "Rclone no está instalado o no fue incluido en el paquete.\nDescárgalo de rclone.org o asegúrate de que el archivo exista.", parent=v_conf)
            except Exception as e:
                messagebox.showerror("Error", f"Error al ejecutar Rclone:\n{e}", parent=v_conf)

        f_rclone_3 = ctk.CTkFrame(f_region, fg_color="transparent")
        f_rclone_3.pack(fill="x", padx=15, pady=(5, 0))

        lbl_propietario = ctk.CTkLabel(f_rclone_3, text="", font=("Arial", 10, "bold"))
        lbl_propietario.pack(side="left")
        btn_borrar = ctk.CTkButton(
            f_rclone_3, text="🗑️ Borrar Registro Nube", font=("Arial", 11, "bold"),
            fg_color="#c0392b", hover_color="#922b21",
            command=borrar_registro_rclone,
            state="normal" if es_propietario else "disabled")
        btn_borrar.pack(side="left", padx=(10, 0))

        ctk.CTkButton(f_rclone_3, text="🚀 Probar Rclone", font=("Arial", 11, "bold"), fg_color="#27ae60", hover_color="#1e8449", command=probar_rclone).pack(side="right")
        ctk.CTkButton(f_rclone_3, text="🔗 Vincular Cuenta Auto", font=("Arial", 11, "bold"), fg_color="#8e44ad", hover_color="#732d91", command=vincular_drive_automatico).pack(side="right", padx=(0, 10))

        # Estado inicial del registro en la nube.
        _refrescar_estado_sync()

        # =========================================================
        # 🔒 ESTADO DE ALMACENAMIENTO (MONOUSUARIO / MULTIUSUARIO)
        # =========================================================
        f_politica = ctk.CTkFrame(f_region, fg_color="#fff8e1", border_width=1, border_color="#f0c36d", corner_radius=8)
        f_politica.pack(fill="x", padx=15, pady=(10, 2), ipady=6)

        lbl_politica = ctk.CTkLabel(f_politica, text="Verificando…", font=("Arial", 11, "bold"),
                                    justify="left", anchor="w", wraplength=760)
        lbl_politica.pack(fill="x", padx=10, pady=(4, 6))

        f_pol_btns = ctk.CTkFrame(f_politica, fg_color="transparent")
        f_pol_btns.pack(fill="x", padx=10, pady=(0, 4))

        def _refrescar_politica():
            try:
                from politica_almacenamiento import estado_almacenamiento
                est = estado_almacenamiento(forzar=True)
            except Exception as e:
                lbl_politica.configure(text=f"⚠️ No se pudo verificar el almacenamiento: {e}", text_color="#c0392b")
                return
            codigo = est.get("codigo", "")
            remoto_txt = (est.get("remoto") or "").strip()
            nube_txt = (est.get("carpeta_nube") or "").strip()
            destino_txt = (f"{remoto_txt}{nube_txt}" if remoto_txt.endswith(":")
                           else f"{remoto_txt}:{nube_txt}" if nube_txt else remoto_txt) or "—"
            if est.get("autorizado") and codigo == "OK_MONOUSUARIO":
                lbl_politica.configure(
                    text=("🖥️ MODO MONOUSUARIO (local): todavía no hay una cuenta Rclone del equipo principal asignada.\n"
                          "Este equipo puede guardar archivos en su carpeta local. Cuando exista un equipo principal, "
                          "todos los equipos deberán usar SU MISMA cuenta."),
                    text_color="#1e6b3a")
                btn_usar_principal.configure(state="disabled")
                btn_compartir.configure(state="disabled")
            elif est.get("autorizado") and codigo == "OK_PRINCIPAL":
                lbl_politica.configure(
                    text=("☁️ MODO MULTIUSUARIO — Este equipo es el PRINCIPAL (dueño de la cuenta Rclone).\n"
                          f"Cuenta en uso: {destino_txt}\n"
                          "Comparte su cuenta con los demás equipos para que todos usen la misma y la información "
                          "no se guarde en otro lugar."),
                    text_color="#1e6b3a")
                btn_usar_principal.configure(state="disabled")
                btn_compartir.configure(state="normal")
            elif est.get("autorizado"):
                lbl_politica.configure(
                    text=("☁️ MODO MULTIUSUARIO — Este equipo usa la MISMA cuenta Rclone del equipo principal.\n"
                          f"Cuenta en uso: {destino_txt} (verificada por identidad de cuenta)\n"
                          "Puede guardar archivos con normalidad."),
                    text_color="#1e6b3a")
                btn_usar_principal.configure(state="disabled")
                btn_compartir.configure(state="disabled")
            else:
                lbl_politica.configure(
                    text=("🔒 GUARDADO DE ARCHIVOS BLOQUEADO\n" + str(est.get("motivo", "")) +
                          "\nMientras no se corrija, NINGÚN módulo podrá guardar archivos (ni en local ni en la nube)."),
                    text_color="#c0392b")
                btn_usar_principal.configure(state="normal")
                btn_compartir.configure(state="disabled")

        def _usar_cuenta_principal():
            try:
                from politica_almacenamiento import reparar_cuenta_principal
                ok, msg = reparar_cuenta_principal()
            except Exception as e:
                ok, msg = False, f"Error: {e}"
            (messagebox.showinfo if ok else messagebox.showwarning)("Cuenta del equipo principal", msg, parent=v_conf)
            _refrescar_politica()

        def _compartir_cuenta_principal():
            try:
                compartido = subir_token_rclone_nube()
            except Exception:
                compartido = False
            if compartido:
                messagebox.showinfo("Cuenta compartida",
                                    "La cuenta de Rclone de este equipo (principal) fue compartida (cifrada) con los demás equipos.\n\n"
                                    "Los equipos secundarios deberán pulsar \"Usar la cuenta del equipo principal\".",
                                    parent=v_conf)
            else:
                messagebox.showwarning("No se pudo compartir",
                                       "No se pudo compartir la cuenta. Verifica que este equipo ya tenga su Rclone vinculado "
                                       "(botón \"Vincular Cuenta Auto\") y que haya conexión a Internet.",
                                       parent=v_conf)
            _refrescar_politica()

        def _verificar_sync():
            """Comprueba con Rclone que la carpeta local vea la nube del principal."""
            lbl_sync.configure(text="⏳ Verificando con Rclone… (puede tardar unos segundos)", text_color="#555555")

            def tarea(estado):
                # Hilo secundario: solo la verificación con Rclone
                try:
                    ok, msg = verificar_sincronizacion_carpeta()
                except Exception as e:
                    ok, msg = False, f"No se pudo verificar: {e}"
                estado["ok"] = ok
                estado["msg"] = msg

            def pintar(estado):
                # Hilo principal: se actualiza la etiqueta de estado
                lbl_sync.configure(text=estado.get("msg", ""),
                                   text_color="#1e6b3a" if estado.get("ok") else "#c0392b")

            ejecutar_en_hilo(v_conf, tarea, al_terminar=pintar)

        btn_usar_principal = ctk.CTkButton(f_pol_btns, text="🔗 Usar la cuenta del equipo principal",
                                           font=("Arial", 11, "bold"), fg_color="#1f538d", hover_color="#163b65",
                                           command=_usar_cuenta_principal)
        btn_usar_principal.pack(side="left", padx=(0, 8))

        btn_compartir = ctk.CTkButton(f_pol_btns, text="☁️ Compartir cuenta con los demás equipos",
                                      font=("Arial", 11, "bold"), fg_color="#166534", hover_color="#14532d",
                                      command=_compartir_cuenta_principal)
        btn_compartir.pack(side="left")

        def _limpiar_basura():
            """Borra los .DS_Store de la carpeta local y de la nube."""
            lbl_sync.configure(text="⏳ Limpiando archivos .DS_Store (local y nube)… puede tardar unos minutos",
                               text_color="#555555")

            def tarea(estado):
                # Hilo secundario: solo el borrado de archivos .DS_Store
                try:
                    ok, msg = limpiar_basura_macos()
                except Exception as e:
                    ok, msg = False, f"No se pudo limpiar: {e}"
                estado["ok"] = ok
                estado["msg"] = msg

            def pintar(estado):
                # Hilo principal: se actualiza la etiqueta de estado
                lbl_sync.configure(text=estado.get("msg", ""),
                                   text_color="#1e6b3a" if estado.get("ok") else "#c0392b")

            ejecutar_en_hilo(v_conf, tarea, al_terminar=pintar)

        btn_verificar_sync = ctk.CTkButton(f_pol_btns, text="🔍 Verificar sincronización de la carpeta",
                                           font=("Arial", 11, "bold"), fg_color="#2c3e50", hover_color="#1f2d3a",
                                           command=_verificar_sync)
        btn_verificar_sync.pack(side="left", padx=(8, 0))

        btn_limpiar = ctk.CTkButton(f_pol_btns, text="🧹 Limpiar .DS_Store (local y nube)",
                                    font=("Arial", 11, "bold"), fg_color="#7f8c8d", hover_color="#606b6b",
                                    command=_limpiar_basura)
        btn_limpiar.pack(side="left", padx=(8, 0))

        lbl_sync = ctk.CTkLabel(f_politica, text="", font=("Arial", 10), justify="left",
                                anchor="w", wraplength=760)
        lbl_sync.pack(fill="x", padx=10, pady=(4, 2))

        _refrescar_politica()

        ctk.CTkLabel(f_region, text="🖨️ Impresora por Defecto", font=("Arial", 12, "bold")).pack(anchor="w", padx=15, pady=(15, 5))
        ent_impresora = ctk.CTkEntry(f_region, placeholder_text="Ej: Epson L3150 Series")
        ent_impresora.pack(fill="x", padx=15)
        ent_impresora.insert(0, config_actual.get("impresora", ""))

        # 📍 Geocercas de la app «Asistencia GPS»: lista de una o varias ubicaciones
        # (tabla configuracion_geocerca de Supabase) + sincronización de fotos.
        from panel_geocercas_asistencia import PanelGeocercasAsistencia
        self._panel_geocercas_conf = PanelGeocercasAsistencia(f_scroll, v_conf)
        self._panel_geocercas_conf.pack(fill="x", padx=10, pady=10)
        
        f_flota = ctk.CTkFrame(f_scroll, corner_radius=10)
        f_flota.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_flota, text="🚙 Ajustes de Flota Automotriz", font=("Arial", 14, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(10, 5))
        f_flota_row1 = ctk.CTkFrame(f_flota, fg_color="transparent"); f_flota_row1.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_flota_row1, text="Días de anticipación para alertas de vencimiento (SOAT, Licencias, etc):", font=("Arial", 11, "bold")).pack(side="left")
        ent_dias_alerta = ctk.CTkEntry(f_flota_row1, width=80); ent_dias_alerta.pack(side="left", padx=10); ent_dias_alerta.insert(0, config_actual.get("dias_alerta_vencimiento", "30"))
        
        f_flota_row2 = ctk.CTkFrame(f_flota, fg_color="transparent"); f_flota_row2.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_flota_row2, text="Alerta Cambio Aceite (Kilómetros):", font=("Arial", 11, "bold")).pack(side="left")
        ent_km_aceite = ctk.CTkEntry(f_flota_row2, width=80); ent_km_aceite.pack(side="left", padx=10); ent_km_aceite.insert(0, config_actual.get("alerta_aceite_km", "5000"))
        ctk.CTkLabel(f_flota_row2, text="o Meses:", font=("Arial", 11, "bold")).pack(side="left", padx=(10, 5))
        ent_meses_aceite = ctk.CTkEntry(f_flota_row2, width=80); ent_meses_aceite.pack(side="left", padx=10); ent_meses_aceite.insert(0, config_actual.get("alerta_aceite_meses", "6"))
        
        f_flota_row3 = ctk.CTkFrame(f_flota, fg_color="transparent"); f_flota_row3.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_flota_row3, text="Alerta Mantenimiento General (Kilómetros):", font=("Arial", 11, "bold")).pack(side="left")
        ent_km_general = ctk.CTkEntry(f_flota_row3, width=80); ent_km_general.pack(side="left", padx=10); ent_km_general.insert(0, config_actual.get("alerta_mantenimiento_general_km", "10000"))
        ctk.CTkLabel(f_flota_row3, text="o Meses:", font=("Arial", 11, "bold")).pack(side="left", padx=(10, 5))
        ent_meses_general = ctk.CTkEntry(f_flota_row3, width=80); ent_meses_general.pack(side="left", padx=10); ent_meses_general.insert(0, config_actual.get("alerta_mantenimiento_general_meses", "6"))
        
        f_flota_row4 = ctk.CTkFrame(f_flota, fg_color="transparent"); f_flota_row4.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_flota_row4, text="Alerta Mantenimiento Sistema de Gas (Kilómetros):", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        ent_km_gas = ctk.CTkEntry(f_flota_row4, width=80); ent_km_gas.pack(side="left", padx=10); ent_km_gas.insert(0, config_actual.get("alerta_gas_km", "5000"))
        f_flota_row5 = ctk.CTkFrame(f_flota, fg_color="transparent"); f_flota_row5.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_flota_row5, text="Próximo Cambio de Aceite de Caja (Kilómetros):", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        ent_km_aceite_caja = ctk.CTkEntry(f_flota_row5, width=80); ent_km_aceite_caja.pack(side="left", padx=10); ent_km_aceite_caja.insert(0, config_actual.get("alerta_aceite_caja_km", "40000"))
        ctk.CTkLabel(f_flota_row5, text="(aplica a todos los usuarios)", font=("Arial", 9, "italic"), text_color="#7f8c8d").pack(side="left", padx=5)
        f_ia = ctk.CTkFrame(f_scroll, corner_radius=10, fg_color="#f4ecf7", border_width=1, border_color="#d7bde2")
        f_ia.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_ia, text="🤖 Inteligencia Artificial (IA)", font=("Arial", 14, "bold"),
                     text_color="#6c3483").pack(anchor="w", padx=15, pady=(10, 5))
        f_ia_row = ctk.CTkFrame(f_ia, fg_color="transparent")
        f_ia_row.pack(fill="x", padx=15, pady=5)
        ctk.CTkLabel(f_ia_row, text="Clave IA Qwen (opcional, reemplaza la interna):",
                     font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        ent_ia_key = ctk.CTkEntry(f_ia_row, width=80)
        ent_ia_key.pack(side="left", padx=10)
        ent_ia_key.insert(0, str(config_actual.get("ia_qwen_api_key", "") or ""))
        ctk.CTkLabel(f_ia_row, text="Modelo IA (opcional):",
                     font=("Arial", 11, "bold")).pack(side="left", padx=(15, 5))
        ent_ia_modelo = ctk.CTkEntry(f_ia_row, width=140)
        ent_ia_modelo.pack(side="left", padx=10)
        ent_ia_modelo.insert(0, str(config_actual.get("ia_qwen_modelo", "") or ""))
        f_menu = ctk.CTkFrame(f_scroll, corner_radius=10, fg_color="#eef2f3", border_width=1, border_color="#ccd1d9")
        f_menu.pack(fill="x", padx=10, pady=10, ipady=10)
        ctk.CTkLabel(f_menu, text="🎨 Apariencia y Orden del Menú Principal", font=("Arial", 14, "bold"), text_color="#1f538d").pack(anchor="w", padx=15, pady=(10, 5))
        f_menu_colors = ctk.CTkFrame(f_menu, fg_color="transparent"); f_menu_colors.pack(fill="x", padx=15, pady=5)

        def crear_selector_color_grid(padre, fila, col, texto, key_config, default):
            f_c = ctk.CTkFrame(padre, fg_color="transparent")
            f_c.grid(row=fila, column=col, padx=10, pady=5, sticky="w")
            ctk.CTkLabel(f_c, text=texto, font=("Arial", 11, "bold"), width=150, anchor="w").pack(side="left")
            ent_c = ctk.CTkEntry(f_c, width=80); ent_c.pack(side="left", padx=5)
            val = str(config_actual.get(key_config, default)).strip()
            ent_c.insert(0, val)
            color_prev = val if val.startswith("#") else default
            f_p = ctk.CTkFrame(f_c, width=25, height=25, fg_color=color_prev, corner_radius=5); f_p.pack(side="left", padx=5)

            def elegir():
                curr = ent_c.get().strip()
                if not curr.startswith("#"): curr = default
                try: color = colorchooser.askcolor(title=f"Elegir {texto}", color=curr)[1]
                except Exception: color = colorchooser.askcolor(title=f"Elegir {texto}")[1]
                if color:
                    ent_c.delete(0, tk.END); ent_c.insert(0, color); f_p.configure(fg_color=color)
            ctk.CTkButton(f_c, text="🎨", width=35, command=elegir).pack(side="left")
            return ent_c
            
        ent_m_fondo = crear_selector_color_grid(f_menu_colors, 0, 0, "Fondo Lateral:", "color_menu_fondo", "#1a252c")
        ent_m_btn = crear_selector_color_grid(f_menu_colors, 0, 1, "Color del Botón:", "color_menu_btn", "#1f538d")
        ent_m_hov = crear_selector_color_grid(f_menu_colors, 1, 0, "Al pasar el Mouse:", "color_menu_hover", "#163b65")
        ent_m_txt = crear_selector_color_grid(f_menu_colors, 1, 1, "Color del Texto:", "color_menu_texto", "#ffffff")
        
        f_menu_order = ctk.CTkFrame(f_menu, fg_color="transparent"); f_menu_order.pack(fill="both", expand=True, padx=15, pady=(15, 0))
        ctk.CTkLabel(f_menu_order, text="Orden de los Módulos por Grupo:", font=("Arial", 11, "bold")).pack(anchor="w")
        f_listas = ctk.CTkFrame(f_menu_order, fg_color="transparent"); f_listas.pack(fill="both", expand=True, pady=5)
        nombres_a_keys = {v: k for k, v in self.modulos_sistema.items()}

        def crear_columna_orden(padre, titulo, lista_keys):
            f_col = ctk.CTkFrame(padre, fg_color="transparent")
            f_col.pack(side="left", fill="both", expand=True, padx=5)
            ctk.CTkLabel(f_col, text=titulo, font=("Arial", 10, "bold")).pack()
            lb = tk.Listbox(f_col, selectmode=tk.SINGLE, font=("Arial", 9), height=7)
            lb.pack(fill="both", expand=True, pady=2)
            for k in lista_keys:
                if k in self.modulos_sistema:
                    lb.insert(tk.END, self.modulos_sistema[k])
            f_btns = ctk.CTkFrame(f_col, fg_color="transparent"); f_btns.pack(fill="x")

            def subir():
                sel = lb.curselection()
                if not sel or sel[0] == 0: return
                idx = sel[0]; val = lb.get(idx); lb.delete(idx); lb.insert(idx - 1, val); lb.selection_set(idx - 1)
            def bajar():
                sel = lb.curselection()
                if not sel or sel[0] == lb.size() - 1: return
                idx = sel[0]; val = lb.get(idx); lb.delete(idx); lb.insert(idx + 1, val); lb.selection_set(idx + 1)
            ctk.CTkButton(f_btns, text="⬆️", width=30, command=subir).pack(side="left", expand=True, padx=1)
            ctk.CTkButton(f_btns, text="⬇️", width=30, command=bajar).pack(side="left", expand=True, padx=1)
            return lb
            
        default_ops = ["clientes", "ordenes_cliente", "cronograma", "ordenes", "proveedores", "flota", "choferes"]
        default_fin = ["ventas", "compras", "libro_diario", "libro_mayor", "impuestos", "dashboard", "banco", "cuentas", "nomina"]
        default_aju = ["configuracion", "usuarios", "bitacora"]
        ops = config_actual.get("orden_operativos", default_ops)
        fin = config_actual.get("orden_finanzas", default_fin)
        aju = config_actual.get("orden_ajustes", default_aju)
        # Los módulos Banco y Nómina siempre se ubican en Finanzas y Reportes
        ops = [m for m in ops if m not in ("banco", "nomina", "cuentas")]
        for modulo_fin in ("banco", "nomina", "cuentas"):
            if modulo_fin not in fin:
                fin.append(modulo_fin)
        todas = ops + fin + aju
        for k in self.modulos_sistema:
            if k not in todas:
                ops.append(k)
        lb_ops = crear_columna_orden(f_listas, "Módulos Operativos", ops)
        lb_fin = crear_columna_orden(f_listas, "Finanzas y Reportes", fin)
        lb_aju = crear_columna_orden(f_listas, "Ajustes de Sistema", aju)

        def guardar_configuracion():
            # 📦 Si cambió la carpeta local de archivos, primero se MUDA todo el
            #    contenido a la nueva ubicación; solo después se guarda y se reinicia.
            estado_mudanza = mudar_carpeta_archivos(
                config_actual.get("ruta_drive", ""), ent_drive.get().strip(), v_conf)
            if estado_mudanza is None:
                return                      # canceló o falló: no se guarda nada
            clave_maps_nueva = ent_google_maps_key.get().strip()
            if clave_maps_nueva:
                try:
                    import despacho_maps as _dm_maps_guardar
                    _dm_maps_guardar.guardar_clave(clave_maps_nueva)
                except Exception as e:
                    messagebox.showerror(
                        "Motor de mapas",
                        "No se pudo guardar el token en el llavero del sistema:\n%s" % e,
                        parent=v_conf)
                    return

            # La central se valida con el motor de mapas y se guarda en la
            # base de despacho, no en config_local.json.
            dir_central = ent_central_dir.get().strip()
            distrito_central = ent_central_dist.get().strip()
            if not dir_central or not distrito_central:
                messagebox.showwarning(
                    "Central / punto de partida",
                    "Completa la dirección y el distrito de la central antes "
                    "de guardar.",
                    parent=v_conf)
                return
            cambio_central = (
                dir_central != _central_dir_orig
                or distrito_central != _central_dist_orig)
            res_central = estado_central.get("resultado")
            coincide_central = bool(
                res_central
                and res_central.get("direccion") == dir_central
                and res_central.get("distrito") == distrito_central)
            if (cambio_central or not _central_tiene_coords) and not coincide_central:
                messagebox.showwarning(
                    "Central / punto de partida",
                    "Antes de guardar debes comprobar la dirección de la central "
                    "con el botón «Comprobar dirección». Esto es obligatorio si "
                    "la dirección cambió o si la central todavía no tiene "
                    "coordenadas validadas.",
                    parent=v_conf)
                return
            if coincide_central:
                try:
                    import despacho_db as _dm_db_guardar_central
                    _dm_db_guardar_central.guardar_punto_partida_principal(
                        dir_central, distrito_central,
                        res_central.get("lat"), res_central.get("lng"))
                except Exception as e:
                    messagebox.showerror(
                        "Central / punto de partida",
                        "No se pudo guardar la dirección de la central; no se "
                        "guardó ningún cambio de configuración:\n%s" % e,
                        parent=v_conf)
                    return

            def ext_ord(lb):
                return [nombres_a_keys[lb.get(i)] for i in range(lb.size())]
                
            lista_bancos = []
            for f_widget, cmb_b, ent_c, ent_f, ent_s in filas_bancos:
                b_val = cmb_b.get().strip(); c_val = ent_c.get().strip()
                f_val = ent_f.get().strip()
                s_txt = ent_s.get().strip()
                s_num = _parsear_monto(s_txt)
                if s_txt and s_num is None:
                    return messagebox.showwarning(
                        "Saldo inicial inválido",
                        "El saldo inicial «%s» no es un número válido.\n\n"
                        "Escríbalo como 1500, 1.500,00 o 1,500.00." % s_txt,
                        parent=v_conf)
                if b_val or c_val or f_val or s_txt:
                    # Se guarda en formato numérico simple (punto decimal) para
                    # que Bancos, Estadísticas y el Libro Diario lo lean igual.
                    lista_bancos.append({"banco": b_val, "cuenta": c_val, "fecha": f_val,
                                         "saldo_inicial": (f"{s_num:.2f}" if s_num is not None else "")})

            cuenta_grifo_sel = cmb_cuenta_grifo.get().strip()
            if cuenta_grifo_sel in ("", "Ninguna"):
                cuenta_grifo_sel = ""
                    
            # Las geocercas de la app «Asistencia GPS» se guardan al instante desde
            # su panel (agregar/editar/eliminar); no dependen de este botón.

            # La sincronización en la nube (remote y carpeta de la nube) se
            # guarda en Supabase con regla "first-write-wins": el primer equipo
            # que la registra es la fuente de verdad para todos los demás.
            remote_val = ent_rclone_remote.get().strip()
            nube_val = ent_rclone_nube.get().strip()
            if remote_val or nube_val:
                try:
                    registrar_rclone_sync({
                        "rclone_remote": remote_val,
                        "rclone_ruta_nube": nube_val,
                        "linked_by_device": device_id,
                        "linked_at": datetime.now().strftime("%d/%m/%Y %H:%M:%S"),
                    })
                except Exception as e:
                    print("Error registrando sync nube:", e)
            sync_final = cargar_rclone_sync() or {}
            remote_final = (sync_final.get("rclone_remote") or remote_val).strip()
            nube_final = (sync_final.get("rclone_ruta_nube") or nube_val).strip()

            # Solo el equipo propietario comparte su token de Rclone (cifrado).
            if (sync_final.get("linked_by_device") or "") == device_id:
                try:
                    subir_token_rclone_nube()
                except Exception as e:
                    print("Error subiendo token rclone:", e)

            nueva_config = config_actual.copy()
            nueva_config.update({
                "ruta_drive": ent_drive.get().strip(),
                "rclone_remote": remote_final,
                "rclone_ruta_nube": nube_final,
                "impresora": ent_impresora.get().strip(),
                "simbolo_moneda": cmb_moneda.get().strip() or "S/.",
                "formato_numero": cmb_num.get(),
            "detraccion_umbral": (ent_det_umbral.get().strip() or "400"),
                "formato_fecha": cmb_fecha.get(),
                "detraccion_porcentaje": ent_detraccion_cfg.get().strip(),
                "ruc_empresa": ent_ruc_empresa.get().strip(),
                "razon_social_empresa": ent_razon_social.get().strip(),
                "domicilio_fiscal_empresa": ent_domicilio_empresa.get().strip(),
                "igv_porcentaje": ent_igv.get().strip(),
                "renta_mensual_porcentaje": ent_renta_m.get().strip(),
                "renta_anual_porcentaje": ent_renta_a.get().strip(),
                "regimen_empresa": cmb_regimen.get().strip(),
                "proveedor_fe": cmb_pse.get().strip(),
                "url_api_fe": ent_url_api.get().strip(),
                "token_api_fe": ent_token_api.get().strip(),
                "ultimo_factura": ent_ult_fac.get().strip() or "F001-0",
                "ultimo_boleta": ent_ult_bol.get().strip() or "B001-0",
                "ultimo_recibo": ent_ult_rec.get().strip() or "E001-0",
                "gemini_api_key": "",
                "gemini_modelo": cmb_gemini_modelo.get().strip(),
                "usuario_sol": ent_user_sol.get().strip(),
                "clave_sol": ent_clave_sol.get().strip(),
                "client_id_sire": ent_client_id.get().strip(),
                "client_secret_sire": ent_client_secret.get().strip(),
                "2fa_metodo": cmb_2fa.get().strip(),
                "tel_bot_token": ent_tel_token.get().strip(),
                "tel_chat_id": ent_tel_chat.get().strip(),
                "email_smtp": ent_mail_smtp.get().strip(),
                "email_port": ent_mail_port.get().strip(),
                "email_user": ent_mail_user.get().strip(),
                "email_pass": ent_mail_pass.get().strip(),
                "email_dest": ent_mail_dest.get().strip(),
                "twi_sid": ent_twi_sid.get().strip(),
                "twi_token": ent_twi_token.get().strip(),
                "twi_from": ent_twi_from.get().strip(),
                "twi_to": ent_twi_to.get().strip(),
                "dias_alerta_vencimiento": ent_dias_alerta.get().strip() or "30",
                "alerta_aceite_km": ent_km_aceite.get().strip() or "5000",
                "alerta_aceite_meses": ent_meses_aceite.get().strip() or "6",
                "alerta_aceite_caja_km": ent_km_aceite_caja.get().strip() or "40000",
                "alerta_mantenimiento_general_km": ent_km_general.get().strip() or "10000",
                "alerta_mantenimiento_general_meses": ent_meses_general.get().strip() or "6",
                "alerta_gas_km": ent_km_gas.get().strip() or "10000",
        "ia_qwen_api_key": "",
        "ia_qwen_modelo": ent_ia_modelo.get().strip(),
                "color_menu_fondo": ent_m_fondo.get().strip(),
                "color_menu_btn": ent_m_btn.get().strip(),
                "color_menu_hover": ent_m_hov.get().strip(),
                "color_menu_texto": ent_m_txt.get().strip(),
                "orden_operativos": ext_ord(lb_ops),
                "orden_finanzas": ext_ord(lb_fin),
                "orden_ajustes": ext_ord(lb_aju),
                # 🖨️ Escáner de comprobantes (propio de este equipo)
                "escaner_dispositivo": (mapa_escaneres.get(cmb_escaner.get().strip(), "")
                                        or config_actual.get("escaner_dispositivo", "")),
                "escaner_dpi": cmb_esc_dpi.get(),
                "escaner_color": cmb_esc_color.get(),
                "escaner_origen": cmb_esc_origen.get(),
                "escaner_paginas": cmb_esc_paginas.get(),
                "escaner_ocr": cmb_esc_ocr.get(),
                "escaner_idioma_ocr": cmb_esc_idioma.get(),
                "escaner_optimizar": cmb_esc_optimizar.get(),
                "escaner_modo": cmb_esc_modo.get(),
                "escaner_carpeta": ent_esc_carpeta.get().strip(),
                "ruta_logo_cotizacion": guardar_logo_en_programa(ent_logo.get().strip(), ent_drive.get().strip())
            })
            # Los datos bancarios y la cuenta del App Grifo se guardan en
            # Supabase (nube), NO en el archivo local.
            try:
                guardar_bancos(lista_bancos)
                guardar_cuenta_grifo(cuenta_grifo_sel)
                from config_nube import (guardar_desfase_app_grifo,
                                         guardar_tolerancia_app_grifo)
                guardar_desfase_app_grifo(ent_desfase_grifo.get().strip() or 3)
                guardar_tolerancia_app_grifo(ent_tol_grifo.get().strip() or 1)
            except Exception as e:
                print("Error guardando bancos/grifo en nube:", e)

            try:
                valor_global_caja = str(nueva_config.get("alerta_aceite_caja_km") or "40000").strip()
                if not guardar_alerta_aceite_caja_km(valor_global_caja):
                    print("Aviso: no se pudo guardar el intervalo global de aceite de caja.")
            except Exception as e:
                print("Error guardando aceite de caja en nube:", e)

            conn_cfg = conectar_db(silencioso=True)
            if conn_cfg:
                try:
                    with conn_cfg.cursor() as c_cfg:
                        c_cfg.execute("CREATE TABLE IF NOT EXISTS config_general (clave VARCHAR(255) PRIMARY KEY, valor TEXT)")
                        c_cfg.execute("INSERT INTO config_general (clave, valor) VALUES (%s, %s) ON CONFLICT (clave) DO UPDATE SET valor = EXCLUDED.valor", ("ruc_empresa", ent_ruc_empresa.get().strip()))
                        conn_cfg.commit()
                except Exception as e:
                    print("Error guardando config en nube:", e)
                finally:
                    liberar_conexion(conn_cfg)

            # No se escriben en el JSON local (viven en Supabase).
            nueva_config.pop("cuentas_bancarias", None)
            nueva_config.pop("cuenta_grifo_pagos", None)
            # La API Key de Google Maps vive solo en el llavero del sistema.
            nueva_config.pop("google_maps_api_key", None)
            nueva_config.pop("maps_api_key", None)
            nueva_config.pop("GOOGLE_MAPS_API_KEY", None)

            try:
                with open(archivo_config, "w", encoding="utf-8") as f:
                    json.dump(nueva_config, f, indent=4)
                messagebox.showinfo("Éxito", "Las configuraciones del sistema se guardaron correctamente.\n\nLos cambios en el diseño se aplicarán inmediatamente.", parent=v_conf)
                lanzar_sync_background()
                v_conf.destroy()
                if estado_mudanza:
                    self.root.update_idletasks()
                    messagebox.showinfo(
                        "Reiniciando el programa",
                        "La carpeta de archivos quedó en su nueva ubicación.\n\n"
                        "El programa se cerrará y volverá a abrirse solo para aplicar el cambio.",
                        parent=self.root)
                    reiniciar_programa()
                    return
                self.construir_dashboard_spa()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudo guardar la configuración:\n{e}", parent=v_conf)

        ctk.CTkButton(f_scroll, text="💾 Guardar Todos los Cambios", font=("Arial", 14, "bold"), height=45, fg_color="#1f538d", hover_color="#163b65", command=guardar_configuracion).pack(pady=25)

    # =======================================================
    # GESTIÓN DE USUARIOS (BCRYPT + PROTECCIÓN SUPER ADMIN)
    # =======================================================
    def abrir_gestion_usuarios(self):
        if not self.tiene_permiso("usuarios"):
            return messagebox.showerror("Acceso Denegado", "No tiene permisos para modificar usuarios.")
            
        v_usr = ctk.CTkToplevel(self.root)
        v_usr.title("Configuración de Usuarios y Permisos")
        ancho, alto = 1000, 580
        v_usr.geometry(f"{ancho}x{alto}")
        
        v_usr.update_idletasks()
        x = max(0, (v_usr.winfo_screenwidth() // 2) - (ancho // 2))
        y = max(0, (v_usr.winfo_screenheight() // 2) - (alto // 2))
        v_usr.geometry(f"{ancho}x{alto}+{x}+{y}")
        try:
            v_usr.after(60, lambda v=v_usr: maximizar_ventana_seguro(v))
        except Exception:
            pass
        v_usr.lift()
        v_usr.grab_set()

        main_split = ctk.CTkFrame(v_usr, fg_color="transparent")
        main_split.pack(fill="both", expand=True, padx=15, pady=15)
        
        left_panel = ctk.CTkFrame(main_split, fg_color="transparent")
        left_panel.pack(side="left", fill="both", expand=True)
        
        ctk.CTkLabel(left_panel, text="👥 CREAR O MODIFICAR USUARIO", font=("Arial", 16, "bold"), text_color="#1f538d").pack(pady=(0, 15))
        
        f_form = ctk.CTkFrame(left_panel, fg_color="transparent")
        f_form.pack(fill="x", padx=10, pady=5)
        
        ctk.CTkLabel(f_form, text="Usuario:", font=("Arial", 11, "bold")).grid(row=0, column=0, sticky="w", pady=4)
        ent_u = ctk.CTkEntry(f_form, width=160)
        ent_u.grid(row=0, column=1, sticky="w", pady=4, padx=5)
        
        ctk.CTkLabel(f_form, text="Clave (Nueva):", font=("Arial", 11, "bold")).grid(row=0, column=2, sticky="w", pady=4, padx=10)
        ent_c = ctk.CTkEntry(f_form, width=160, placeholder_text="(Dejar en blanco)")
        ent_c.grid(row=0, column=3, sticky="w", pady=4)
        
        ctk.CTkLabel(f_form, text="Rol Nominal:", font=("Arial", 11, "bold")).grid(row=1, column=0, sticky="w", pady=10)
        cmb_r = ctk.CTkComboBox(f_form, values=["Super Administrador", "Administrador", "Comercial", "Logistica"], width=180, state="readonly")
        cmb_r.grid(row=1, column=1, sticky="w", pady=10, padx=5)
        
        f_tbl = ctk.CTkFrame(left_panel, corner_radius=8)
        f_tbl.pack(fill="both", expand=True, padx=10, pady=5)
        
        tbl_u = ttk.Treeview(f_tbl, columns=("id", "usuario", "rol"), show="headings", height=8)
        tbl_u.heading("id", text="ID"); tbl_u.heading("usuario", text="Usuario"); tbl_u.heading("rol", text="Rol Nominal")
        tbl_u.column("id", width=55, anchor="center"); tbl_u.column("usuario", width=220); tbl_u.column("rol", width=200)
        
        scr_u = ttk.Scrollbar(f_tbl, orient="vertical", command=tbl_u.yview)
        tbl_u.configure(yscrollcommand=scr_u.set)
        tbl_u.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        scr_u.pack(side="right", fill="y", pady=10, padx=(0, 10))
        
        right_panel = ctk.CTkScrollableFrame(main_split, width=320, fg_color="#f8f9fa", corner_radius=10, border_width=1, border_color="#cccccc")
        right_panel.pack(side="right", fill="y", padx=(15, 0))
        
        ctk.CTkLabel(right_panel, text="🛡️ PERMISOS POR MÓDULO", font=("Arial", 14, "bold"), text_color="#1f538d").pack(pady=(15, 10))
        
        self.vars_permisos = {}
        for key_mod, nombre_mod in self.modulos_sistema.items():
            var_cb = tk.BooleanVar(value=False)
            self.vars_permisos[key_mod] = var_cb
            ctk.CTkCheckBox(right_panel, text=nombre_mod, variable=var_cb, font=("Arial", 12)).pack(anchor="w", padx=20, pady=5)
            
        f_acciones_perm = ctk.CTkFrame(right_panel, fg_color="transparent")
        f_acciones_perm.pack(fill="x", padx=10, pady=15)
        ctk.CTkButton(f_acciones_perm, text="Marcar Todo", width=120, fg_color="#34495e", command=lambda: [v.set(True) for v in self.vars_permisos.values()]).pack(side="left", padx=5)
        ctk.CTkButton(f_acciones_perm, text="Desmarcar", width=120, fg_color="#7f8c8d", command=lambda: [v.set(False) for v in self.vars_permisos.values()]).pack(side="right", padx=5)
        
        self.dict_permisos_usuarios = {}

        def cargar_usuarios():
            for item in tbl_u.get_children():
                tbl_u.delete(item)
            conn = conectar_db(silencioso=True)
            if not conn:
                return
            try:
                with conn.cursor() as c:
                    c.execute("SELECT id, usuario, rol, permisos FROM usuarios ORDER BY usuario ASC")
                    for r in c.fetchall():
                        tbl_u.insert("", tk.END, values=(r[0], r[1], r[2]))
                        try:
                            self.dict_permisos_usuarios[r[1]] = json.loads(r[3]) if r[3] else {}
                        except Exception:
                            self.dict_permisos_usuarios[r[1]] = {}
            except Exception:
                pass
            finally:
                liberar_conexion(conn)

        def al_seleccionar_usuario(e):
            sel = tbl_u.selection()
            if not sel:
                return
            user_sel = tbl_u.item(sel[0], "values")[1]
            ent_u.delete(0, tk.END)
            ent_u.insert(0, user_sel)
            ent_c.delete(0, tk.END)
            cmb_r.set(tbl_u.item(sel[0], "values")[2])
            permisos_guardados = self.dict_permisos_usuarios.get(user_sel, {})
            for key_mod, var_cb in self.vars_permisos.items():
                var_cb.set(permisos_guardados.get(key_mod, False))

        tbl_u.bind("<<TreeviewSelect>>", al_seleccionar_usuario)

        def registrar_o_modificar():
            u = ent_u.get().strip().lower()
            c_str = ent_c.get().strip()
            r = cmb_r.get()
            if not u:
                return
            nuevos_permisos = {key: var.get() for key, var in self.vars_permisos.items()}
            permisos_json = json.dumps(nuevos_permisos)
            conn = conectar_db()
            if not conn:
                return
            try:
                with conn.cursor() as c:
                    c.execute("SELECT id FROM usuarios WHERE usuario = %s", (u,))
                    existe = c.fetchone()
                    if existe:
                        if c_str:
                            c.execute("UPDATE usuarios SET clave_hash=%s, clave=NULL, rol=%s, permisos=%s WHERE usuario=%s", (hash_password(c_str), r, permisos_json, u))
                        else:
                            c.execute("UPDATE usuarios SET rol=%s, permisos=%s WHERE usuario=%s", (r, permisos_json, u))
                        registrar_auditoria(self.usuario_activo, "Seguridad", f"Modificó el usuario '{u}' y sus permisos")
                    else:
                        if not c_str:
                            return messagebox.showwarning("Error", "Falta clave obligatoria para usuario nuevo.", parent=v_usr)
                        c.execute("INSERT INTO usuarios (usuario, clave, clave_hash, rol, permisos) VALUES (%s, NULL, %s, %s, %s)", (u, hash_password(c_str), r, permisos_json))
                        registrar_auditoria(self.usuario_activo, "Seguridad", f"Creó al usuario '{u}'")
                conn.commit()
                messagebox.showinfo("Éxito", "Usuario y permisos guardados exitosamente.", parent=v_usr)
            except Exception as e:
                messagebox.showerror("Error", str(e), parent=v_usr)
            finally:
                liberar_conexion(conn)
            ent_u.delete(0, tk.END)
            ent_c.delete(0, tk.END)
            cargar_usuarios()

        def eliminar_usuario():
            if not tbl_u.selection():
                return
            u_borrar = tbl_u.item(tbl_u.selection(), "values")[1]
            if u_borrar == self.usuario_activo:
                return messagebox.showwarning("Error", "No puedes eliminar tu propia cuenta activa.", parent=v_usr)
            conn = conectar_db()
            if not conn:
                return
            try:
                with conn.cursor() as c:
                    c.execute("SELECT rol FROM usuarios WHERE usuario = %s", (u_borrar,))
                    fila = c.fetchone()
                    if fila and str(fila[0]).strip() == "Super Administrador":
                        c.execute("SELECT COUNT(*) FROM usuarios WHERE rol = 'Super Administrador'")
                        if (c.fetchone()[0] or 0) <= 1:
                            messagebox.showwarning("Error", "No puedes eliminar al único Super Administrador del sistema.", parent=v_usr)
                            return
                    if messagebox.askyesno("Confirmar", f"¿Eliminar al usuario '{u_borrar}' permanentemente?", parent=v_usr):
                        c.execute("DELETE FROM usuarios WHERE usuario = %s", (u_borrar,))
                        conn.commit()
                        registrar_auditoria(self.usuario_activo, "Seguridad", f"Eliminó permanentemente al usuario '{u_borrar}'")
                        cargar_usuarios()
            except Exception as e:
                messagebox.showerror("Error", str(e), parent=v_usr)
            finally:
                liberar_conexion(conn)

        f_btn = ctk.CTkFrame(left_panel, fg_color="transparent")
        f_btn.pack(fill="x", padx=10, pady=15)
        ctk.CTkButton(f_btn, text="💾 Guardar Usuario", font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449", command=registrar_o_modificar).pack(side="left", padx=5)
        ctk.CTkButton(f_btn, text="🗑️ Eliminar Usuario", font=("Arial", 12, "bold"), command=eliminar_usuario, fg_color="#e74c3c", hover_color="#c0392b").pack(side="left", padx=5)
        cargar_usuarios()

    def confirmar_salida(self):
        if messagebox.askyesno("Confirmar Salida", "⚠️ ¿Estás seguro de que deseas cerrar completamente el sistema?", parent=self.root):
            try:
                registrar_auditoria(self.usuario_activo, "Seguridad", "Cerró el sistema completamente desde la X")
            except Exception:
                pass
            self.root.quit()
            self.root.destroy()


if __name__ == "__main__":
    try:
        root = ctk.CTk()
        app = ControlGeneralEventos(root)
        root.mainloop()
    except Exception as e:
        detalle = traceback.format_exc()
        ruta_log = None
        try:
            ruta_log = str(DATA_DIR / "error_inicio.log")
            with open(ruta_log, "w", encoding="utf-8") as f:
                f.write(detalle)
        except Exception:
            ruta_log = None
        try:
            messagebox.showerror(
                "Error de inicio",
                f"Ocurrió un error al iniciar el sistema:\n{e}\n\n"
                + (f"Detalle guardado en:\n{ruta_log}" if ruta_log else "")
            )
        except Exception:
            pass
        raise
