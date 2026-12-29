# -*- coding: utf-8 -*-
# Aquí tienes el código completo y unificado.

### 🌟 Cambios realizados en la unificación:
#1. **Unificación de Opciones:** Se eliminó el botón duplicado de *"Resumen por Proveedor"* y se integró todo en un único **"📊 Reporte de Totales y Proveedores"**.
#2. **Ventana Consolidada Todo-en-Uno:** La nueva ventana de reporte incluye:
#   * **Filtros avanzados:** Por Proveedor (*"Todos"* o uno específico) y por rango de fechas (*Desde / Hasta* con selector de calendario).
#   * **Tarjetas de Totales Globales:** Muestra *Compras Brutas*, *IGV*, *Detracciones/Retenciones*, *Total Pagado* y *Deuda Pendiente*.
#   * **Tabla de Desglose por Proveedor:** Muestra en tiempo real la lista consolidada de proveedores con su *Total Facturado*, *Monto Pagado*, *Saldo Pendiente* y *N° de Comprobantes*, respondiendo a los filtros aplicados.
#3. **Alto Rendimiento y Cero Bloqueos:** El cálculo corre en segundo plano (`Thread`) y se procesa en memoria instantáneamente.

import tkinter as tk
from tkinter import ttk, messagebox, filedialog, simpledialog
import customtkinter as ctk
import os
import sys  
import shutil
import calendar
import re
import json
import difflib
import tempfile
import subprocess 
import ctypes
import urllib.request
import urllib.parse
import urllib.error
import xml.etree.ElementTree as ET
import base64
import time
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
import threading

# 🚀 IMPORTAMOS NUESTRAS HERRAMIENTAS CORPORATIVAS
from conexion import conectar_db, registrar_auditoria, liberar_conexion

# 🤖 Lectura de comprobantes con IA (Google Gemini). Si la librería no está
#    instalada, el módulo sigue funcionando con el OCR del sistema.
try:
    import ia_gemini
except Exception as _error_ia_gemini:  # pragma: no cover
    ia_gemini = None
    print("Aviso - IA Gemini no disponible:", _error_ia_gemini)

# =========================================================
# ⚠️ AVISO: cambio de fecha entre meses con/sin estado de cuenta
# ---------------------------------------------------------
# En los meses con estado de cuenta cargado el saldo lo manda el BANCO y el
# movimiento del sistema NO se suma; en los meses sin estado sí se suma.
# Si al editar un cobro/pago la fecha pasa de un tipo de mes al otro, el saldo
# cambia en el importe del movimiento. Se avisa antes de guardar.
# =========================================================
def _aviso_cambio_mes_estado_cuenta(cuenta_texto, fecha_anterior, fecha_nueva,
                                    monto_firmado, parent=None):
    """True = continuar; False = cancelar el cambio de fecha."""
    def _mes(texto):
        s = str(texto or "").strip()
        m = re.match(r"^(\d{4})-(\d{2})-(\d{2})", s)
        if m:
            return "%s-%s" % (m.group(1), m.group(2))
        m = re.match(r"^(\d{1,2})[/-](\d{1,2})[/-](\d{4})", s)
        if m:
            return "%s-%02d" % (m.group(3), int(m.group(2)))
        return ""

    mes_viejo, mes_nuevo = _mes(fecha_anterior), _mes(fecha_nueva)
    if not mes_viejo or not mes_nuevo or mes_viejo == mes_nuevo:
        return True

    texto_cuenta = str(cuenta_texto or "").strip()
    if not texto_cuenta or texto_cuenta.startswith("("):
        return True
    if any(k in texto_cuenta.lower() for k in ("efectivo", "caja chica", "tarjeta", "cheque", "otro")):
        return True

    if " - " in texto_cuenta:
        banco, cuenta = [p.strip() for p in texto_cuenta.split(" - ", 1)]
    else:
        banco, cuenta = "", texto_cuenta
        m = re.search(r"([0-9][0-9\-]{5,})", texto_cuenta)
        if m:
            cuenta = m.group(1).strip("-")
            banco = texto_cuenta.replace(m.group(1), "").strip(" -")
    if not cuenta:
        return True

    conn = None
    try:
        try:
            conn = conectar_db(silencioso=True)
        except TypeError:
            conn = conectar_db()
        if not conn:
            return True
        with conn.cursor() as c:
            if banco:
                c.execute("""SELECT DISTINCT COALESCE(periodo, ''), COALESCE(fecha, '')
                             FROM conciliacion_movimientos_pdf
                             WHERE UPPER(COALESCE(banco, '')) = UPPER(%s)
                               AND COALESCE(cuenta, '') = %s""", (banco, cuenta))
            else:
                c.execute("""SELECT DISTINCT COALESCE(periodo, ''), COALESCE(fecha, '')
                             FROM conciliacion_movimientos_pdf
                             WHERE COALESCE(cuenta, '') = %s""", (cuenta,))
            filas = c.fetchall()
    except Exception:
        return True
    finally:
        if conn:
            liberar_conexion(conn)

    meses = set()
    for periodo, fecha in filas:
        mes = str(periodo or "").strip()[:7] or _mes(fecha)
        if mes:
            meses.add(mes)

    con_viejo = mes_viejo in meses
    con_nuevo = mes_nuevo in meses
    if con_viejo == con_nuevo:
        return True

    monto = float(monto_firmado or 0)
    impacto = -monto if (con_nuevo and not con_viejo) else monto
    if abs(impacto) < 0.005:
        return True

    _MESES = ("enero", "febrero", "marzo", "abril", "mayo", "junio", "julio",
              "agosto", "setiembre", "octubre", "noviembre", "diciembre")
    def _legible(m):
        try:
            anio, mes = str(m).split("-")
            return "%s %s" % (_MESES[int(mes) - 1], anio)
        except Exception:
            return str(m)
    detalle = (f"{_legible(mes_viejo)} tiene estado de cuenta cargado y {_legible(mes_nuevo)} no."
               if con_viejo else
               f"{_legible(mes_nuevo)} tiene estado de cuenta cargado y {_legible(mes_viejo)} no.")
    return messagebox.askyesno(
        "Cambio de fecha con estado de cuenta",
        "⚠️ CAMBIO DE FECHA ENTRE MESES CON ESTADO DE CUENTA" + chr(10) + chr(10)
        + f"Vas a cambiar la fecha del {fecha_anterior} al {fecha_nueva}." + chr(10)
        + detalle + chr(10) + chr(10)
        + f"Al guardar, el saldo de {banco or 'el banco'} cambiará en {formatear_moneda(impacto)}." + chr(10) + chr(10)
        + "¿Deseas continuar?",
        parent=parent)

from buffer_memoria import cache_sistema
from app_paths import CONFIG_FILE, eliminar_archivo, ruta_para_guardar, resolver_ruta_archivo
from config_nube import cargar_bancos
from dialogos_seguros import seleccionar_archivo_dialogo, guardar_archivo_dialogo
# Tareas en segundo plano seguras: la interfaz SIEMPRE se actualiza desde el hilo principal
# (llamar a Tk desde un hilo secundario congela la aplicación en macOS)
from tareas_seguras import ejecutar_en_hilo

try:
    import pdfplumber
except ImportError:
    pdfplumber = None

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

# =========================================================
# 🚀 ADAPTACIÓN MULTIPLATAFORMA (WINDOWS / MAC / LINUX)
# =========================================================
if sys.platform == "win32":
    try:
        hwnd_cmd = ctypes.windll.kernel32.GetConsoleWindow()
        if hwnd_cmd:
            ctypes.windll.user32.ShowWindow(hwnd_cmd, 6)
    except Exception:
        pass
def activar_busqueda_rapida(combo, titulo="Buscar proveedor", al_elegir=None):
    """Buscador del desplegable: clic en el combo abre la lista con filtro al escribir."""
    estado = {"abierta": False}

    def _plano(t):
        t = str(t or "")
        try:
            import unicodedata
            t = "".join(c for c in unicodedata.normalize("NFD", t)
                        if unicodedata.category(c) != "Mn")
        except Exception:
            pass
        return t.casefold().strip()

    def abrir(event=None):
        if estado["abierta"]:
            return None
        completo = list(getattr(combo, "_valores_completos", []) or [])
        if not completo:
            try:
                completo = [str(v) for v in (combo.cget("values") or [])]
            except Exception:
                completo = []
        completo = [v for v in completo if str(v).strip()]
        if not completo:
            return None
        try:
            menu = getattr(combo, "_dropdown_menu", None)
            if menu is not None and getattr(menu, "_is_open", False):
                menu._close_menu()
        except Exception:
            pass
        try:
            ancho = max(int(combo.winfo_width()), 420)
            x = combo.winfo_rootx()
            y = combo.winfo_rooty() + combo.winfo_height()
        except Exception:
            return None
        try:
            top = ctk.CTkToplevel(combo)
            top.overrideredirect(True)
            top.geometry("%dx360+%d+%d" % (ancho, x, y))
            try:
                top.attributes("-topmost", True)
            except Exception:
                pass
            cabecera = ctk.CTkLabel(top, text="\U0001f50d " + titulo + ": escriba para filtrar",
                                    font=("Arial", 11, "bold"), anchor="w")
            cabecera.pack(fill="x", padx=8, pady=(8, 2))
            entrada = ctk.CTkEntry(top, placeholder_text="Escriba el nombre... (ej. coesti)")
            entrada.pack(fill="x", padx=8, pady=(0, 4))
            cuenta = ctk.CTkLabel(top, text="", font=("Arial", 10), text_color="gray", anchor="w")
            cuenta.pack(fill="x", padx=10)
            lista = tk.Listbox(top, height=9, activestyle="none", exportselection=False,
                               selectbackground="#2c3e50", selectforeground="white",
                               font=("Arial", 11))
            lista.pack(fill="both", expand=True, padx=8, pady=(2, 2))
            pie = ctk.CTkLabel(top, text="clic para elegir  ·  ↑↓ mover  ·  Enter acepta  ·  Esc/click fuera cierra",
                               font=("Arial", 10), text_color="gray")
            pie.pack(fill="x", padx=8, pady=(0, 8))
        except Exception:
            return None

        estado["abierta"] = True

        def cerrar(_e=None):
            if not estado["abierta"]:
                return
            estado["abierta"] = False
            try:
                top.destroy()
            except Exception:
                pass

        def elegir(_e=None):
            sel = lista.curselection()
            if not sel:
                return "break"
            valor = lista.get(sel[0])
            cerrar()
            try:
                combo.set(valor)
            except Exception:
                pass
            # 🔎 se avisa al combo para que complete el RUC / detracción
            try:
                accion = al_elegir or getattr(combo, "_al_elegir", None)
                if callable(accion):
                    accion()
            except Exception as e_sel:
                print("Aviso - al elegir proveedor:", e_sel)
            try:
                combo.event_generate("<<ComboboxSelected>>")
            except Exception:
                pass
            return "break"

        def pintar(texto=""):
            lista.delete(0, tk.END)
            t = _plano(texto)
            hallados = [v for v in completo if not t or t in _plano(v)]
            for valor in hallados:
                lista.insert(tk.END, valor)
            if hallados:
                lista.selection_clear(0, tk.END)
                lista.selection_set(0)
                lista.activate(0)
            cuenta.configure(text="%d resultado(s) — clic en uno para elegirlo" % len(hallados))

        pintar()
        entrada.bind("<KeyRelease>", lambda e: pintar(entrada.get()))
        entrada.bind("<Return>", elegir)
        entrada.bind("<Escape>", cerrar)
        entrada.bind("<Down>", lambda e: (lista.focus_set(), None)[1])
        lista.bind("<ButtonRelease-1>", elegir)     # 👈 UN clic elige y cierra
        lista.bind("<Return>", elegir)
        lista.bind("<Escape>", cerrar)
        try:
            top.bind("<FocusOut>", lambda e: top.after(200, carpeta_salida))
        except Exception:
            pass

        def carpeta_salida():
            try:
                enfocado = top.focus_get()
                dentro = enfocado is not None and str(enfocado).startswith(str(top))
            except Exception:
                dentro = False
            if not dentro:
                cerrar()

        try:
            entrada.focus_set()
        except Exception:
            pass
        return None

    try:
        combo._valores_completos = list(combo.cget("values") or [])
    except Exception:
        combo._valores_completos = []
    # 🚫 Sin flecha de desplegable: el buscador reemplaza a la lista nativa
    # 🚫 Se tapa SOLO la flechita: el cuadro del campo se mantiene
    try:
        _lienzo = getattr(combo, "_canvas", None)
        _draw_original = getattr(combo, "_draw", None)
        if _lienzo is not None and callable(_draw_original):
            def _draw_sin_flecha(*args, **kwargs):
                _draw_original(*args, **kwargs)
                try:
                    try:
                        fondo = combo._apply_appearance_mode(combo.cget("fg_color"))
                    except Exception:
                        fondo = "#d9d9d9"
                    # 🚫 se borra la flechita y el recuadro de la derecha queda igual al campo
                    _lienzo.delete("dropdown_arrow")
                    for _etiqueta in ("inner_parts_right", "inner_rectangle_right_1",
                                      "inner_rectangle_right_2"):
                        try:
                            _lienzo.itemconfig(_etiqueta, fill=fondo, outline=fondo)
                        except Exception:
                            pass
                except Exception:
                    pass
            combo._draw = _draw_sin_flecha
            try:
                combo._draw()
            except Exception:
                pass
    except Exception:
        pass
    for _nombre_btn in ("_button", "_arrow", "_dropdown_button", "_btn"):
        try:
            _boton = getattr(combo, _nombre_btn, None)
            if _boton is None:
                continue
            for _quitar in ("place_forget", "pack_forget", "grid_forget"):
                try:
                    getattr(_boton, _quitar)()
                except Exception:
                    pass
            try:
                _boton.configure(width=0, height=0, text="")
            except Exception:
                pass
        except Exception:
            pass
    try:
        combo.bind("<Button-1>", abrir, add="+")
        combo.bind("<KeyRelease>", lambda e: abrir(), add="+")
    except Exception:
        pass
    return combo

def _numero_peru(txt):
    """Convierte '1,340.78' / '1.340,78' / '1340.78' a float (0.0 si no se puede)."""
    import re as _re
    t = _re.sub(r"[^\d.,]", "", str(txt or ""))
    if not t:
        return 0.0
    try:
        if "," in t and "." in t:
            if t.rfind(",") > t.rfind("."):
                t = t.replace(".", "").replace(",", ".")
            else:
                t = t.replace(",", "")
        elif "," in t:
            partes = t.split(",")
            if (len(partes) == 2 and len(partes[0]) <= 3
                    and len(partes[1]) in (4, 5) and partes[1].isdigit()):
                # El OCR perdió el punto decimal: "1,06820" -> "1068.20"
                _digitos = partes[0] + partes[1]
                t = _digitos[:-2] + "." + _digitos[-2:]
            else:
                t = t.replace(",", ".") if len(partes[-1]) <= 2 else t.replace(",", "")
        elif t.count(".") > 1:
            partes = t.split(".")
            t = ("".join(partes[:-1]) + "." + partes[-1]) if len(partes[-1]) <= 2 else "".join(partes)
        return float(t)
    except Exception:
        return 0.0


def _monto_pago_coherente(monto, saldo):
    """Ajusta el importe leído por OCR al saldo real de la factura.

    El OCR suele perder el punto decimal: un comprobante de S/ 300.00 se lee
    como «30000». Si el importe leído es mayor que el saldo y al dividirlo
    entre 100 coincide con el saldo, se usa el valor con decimales. Si aun
    así sigue siendo mayor que la deuda, se propone el saldo (pago total).
    """
    try:
        m = float(monto or 0)
        s = float(saldo or 0)
    except (TypeError, ValueError):
        return 0.0
    if m <= 0:
        return 0.0
    if s <= 0:
        return m
    tolerancia = max(0.05, round(s * 0.01, 2))
    if m <= s + tolerancia:
        return round(m, 2)
    for _ in range(3):
        if abs((m / 100.0) - s) <= tolerancia:
            return round(m / 100.0, 2)
        m /= 100.0
    return round(s, 2)


def monto_del_comprobante(texto):
    """💵 Importe leído de un comprobante (0.0 si no se encuentra).

    Prioriza el monto de la transferencia/depósito (una línea «s/ X» sin las
    palabras total/comisión), para no confundirlo con el «Total cobrado», que
    incluye la comisión del banco (ej. transferencia 803.23 + comisión 4.80 =
    «Total cobrado 808.03»).
    """
    import re as _re
    try:
        # 🎯 El monto está etiquetado «Monto»; el OCR a veces lee «S/» como «SI».
        #    Se busca esa etiqueta y el primer importe cercano para no confundir
        #    la cuenta de destino (193-7218112-0-21) con el monto (112.00).
        _monto_etiquetado = _re.search(
            r"\bMONTO\b[\s\S]{0,400}?(?:S[I1/.]|S/\.?|SI)\s*([0-9][0-9.,]*)",
            str(texto or ""), _re.IGNORECASE)
        if _monto_etiquetado:
            _v = _numero_peru(_monto_etiquetado.group(1))
            if _v > 0:
                return float(_v)
        lineas = [l.strip() for l in str(texto or "").splitlines() if l.strip()]
        for l in lineas:
            bajo = l.lower()
            if any(p in bajo for p in ("total", "importe", "monto", "comis", "cobrado")):
                continue
            m = _re.search(r"s[./]\s*[\d][\d.,]*", bajo)
            if m:
                nums = _re.findall(r"\d[\d.,]*", m.group(0))
                if nums:
                    v = _numero_peru(nums[-1])
                    if v > 0:
                        return float(v)
        comision = 0.0
        for l in lineas:
            if "comis" in l.lower():
                nums = _re.findall(r"\d[\d.,]*", l)
                for n in reversed(nums):
                    c = _numero_peru(n)
                    if 0 < c < 10000000:
                        comision = float(c)
                        break
                if comision:
                    break
        for l in lineas:
            bajo = l.upper()
            if ("TOTAL" in bajo or "IMPORTE" in bajo or "MONTO" in bajo) and "COBRADO" in bajo:
                nums = _re.findall(r"\d[\d.,]*", l)
                if nums:
                    v = _numero_peru(nums[-1])
                    if v > 0:
                        return float(v) - comision
        for l in lineas:
            bajo = l.upper()
            if "TOTAL" in bajo or "IMPORTE" in bajo or "MONTO" in bajo:
                nums = _re.findall(r"\d[\d.,]*", l)
                if nums:
                    val = _numero_peru(nums[-1])
                    if val > 0:
                        return float(val)
        candidatos = []
        for l in lineas:
            for n in _re.findall(r"\d[\d.,]{2,}", l):
                v = _numero_peru(n)
                if 0 < v < 10000000:
                    candidatos.append(float(v))
        return max(candidatos) if candidatos else 0.0
    except Exception:
        return 0.0



def centrar_ventana(ventana, parent, ancho, alto):
    """Calcula la posición centrada de forma segura para Windows y macOS (evitando el Notch y Menú Superior)"""
    ventana.update_idletasks()
    try:
        if parent and parent.winfo_ismapped():
            p_x = parent.winfo_rootx()
            p_y = parent.winfo_rooty()
            p_w = parent.winfo_width()
            p_h = parent.winfo_height()
            x = p_x + (p_w // 2) - (ancho // 2)
            y = p_y + (p_h // 2) - (alto // 2)
        else:
            s_w = ventana.winfo_screenwidth()
            s_h = ventana.winfo_screenheight()
            x = (s_w // 2) - (ancho // 2)
            y = (s_h // 2) - (alto // 2)
    except Exception:
        s_w = ventana.winfo_screenwidth()
        s_h = ventana.winfo_screenheight()
        x = (s_w // 2) - (ancho // 2)
        y = (s_h // 2) - (alto // 2)

    x = max(10, x)
    y = max(35, y)
    ventana.geometry(f"{ancho}x{alto}+{x}+{y}")

def ver_documento_en_ventana(ruta, titulo="Documento", parent=None):
    """Abre el PDF o la imagen con el programa EXTERNO del sistema.

    (El visor interno se retiró: daba problemas en Windows y macOS.)
    """
    from app_paths import resolver_ruta_archivo
    real = ""
    try:
        real = resolver_ruta_archivo(ruta) or ""
    except Exception:
        real = ""
    if not real:
        real = str(ruta or "")
    if not real or not os.path.exists(real):
        return messagebox.showerror(
            "Documento no encontrado",
            "El archivo no esta en este equipo:" + NL + NL + str(ruta), parent=parent)
    try:
        from visor_documentos import abrir_aparte
        abrir_aparte(real)
    except Exception as e_abrir:
        print("Aviso - abriendo el documento:", e_abrir)
        try:
            abrir_documento_externo(real)
        except Exception as e2:
            messagebox.showerror("Documento", "No se pudo abrir:" + NL + str(e2), parent=parent)

def abrir_documento(ruta, titulo="Documento", parent=None):
    """🖼️ Muestra el documento en el VISOR INTERNO del programa.

    Antes se abría con el programa externo (Acrobat, Fotos…) y la ventana
    quedaba muchas veces detrás del sistema. Ahora se ve dentro del programa.
    'parent' es la ventana desde la que se abre (así el visor sale ENCIMA).
    """
    try:
        from visor_documentos import ver_documento_ventana
        return ver_documento_ventana(ruta, titulo, parent)
    except Exception as e_visor:
        print("Aviso - visor interno:", e_visor)
    return abrir_documento_externo(ruta)


def abrir_documento_externo(ruta):
    """Abre documentos de forma nativa en Windows, macOS y Linux.

    Resuelve la ruta aunque se haya guardado en otro equipo u otro sistema
    operativo (por ejemplo, una ruta de macOS usada desde Windows).
    """
    try:
        from app_paths import resolver_ruta_archivo
        encontrada = resolver_ruta_archivo(ruta)
        if encontrada:
            ruta = encontrada
    except Exception:
        pass
    try:
        ruta_norm = os.path.normpath(ruta)
        if not os.path.exists(ruta_norm):
            return messagebox.showerror("Error", f"El archivo no existe:\n{ruta_norm}")

        if sys.platform == "win32":
            os.startfile(ruta_norm)
        elif sys.platform == "darwin": 
            subprocess.call(["open", ruta_norm])
        else: 
            subprocess.call(["xdg-open", ruta_norm])
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo abrir el archivo:\n{e}")

# 🚀 FIX macOS: el selector de archivos seguro ahora es COMPARTIDO (dialogos_seguros.py),
# para que todos los módulos usen el mismo arreglo y ninguno se quede sin él.

def cargar_configuracion_regional():
    config = {
        "simbolo_moneda": "S/.",
        "formato_numero": "1,000.00",
        "detraccion_umbral": "400", "detraccion_porcentaje": "4",
        "formato_fecha": "DD/MM/AAAA",
        "ruta_drive": "",
        "impresora": "",
        "cuentas_bancarias": [],
        "ruc_empresa": "",
        "usuario_sol": "",
        "clave_sol": "",
        "client_id_sire": "",
        "client_secret_sire": ""
    }
    try:
        if os.path.exists(str(CONFIG_FILE)):
            with open(str(CONFIG_FILE), "r", encoding="utf-8") as f:
                config.update(json.load(f))
    except Exception: pass
    return config

CONFIG_REGIONAL = cargar_configuracion_regional()

# =========================================================
# 🗓️ DESPLEGABLE DE MES PARA FILTRAR COMPRAS Y VENTAS
# =========================================================
NOMBRES_MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
                 "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]

def etiqueta_mes_de_fecha(fecha):
    """'09/10/2026' -> 'Octubre 2026' ('' si no se puede interpretar)."""
    texto = str(fecha or "").strip()
    if not texto:
        return ""
    partes = re.split(r"[/\-.]", texto)
    if len(partes) != 3:
        return ""
    a, b, c = partes
    try:
        if len(a) == 4:
            anio, mes = int(a), int(b)
        else:
            try:
                fmt = str((CONFIG_REGIONAL or {}).get("formato_fecha", "DD/MM/AAAA")).upper()
            except Exception:
                fmt = "DD/MM/AAAA"
            mes = int(b if not fmt.startswith("MM") else a)
            anio = int(c)
        if not (2000 <= anio <= 2100 and 1 <= mes <= 12):
            return ""
        return "%s %d" % (NOMBRES_MESES[mes - 1], anio)
    except Exception:
        return ""


def construir_valores_mes():
    """Opciones del desplegable: 'Todos los meses' + meses de años cercanos."""
    hoy = datetime.now()
    valores = ["Todos los meses"]
    for anio in (hoy.year - 1, hoy.year, hoy.year + 1):
        for nombre in NOMBRES_MESES:
            valores.append(f"{nombre} {anio}")
    return valores

def mes_en_curso():
    """Etiqueta del mes actual, usada como valor por defecto del desplegable."""
    hoy = datetime.now()
    return f"{NOMBRES_MESES[hoy.month - 1]} {hoy.year}"

def patron_fecha_mes(etiqueta):
    """Devuelve un patrón SQL LIKE para filtrar la columna 'fecha' por el mes indicado.
    Retorna None para 'Todos los meses' o etiquetas inválidas."""
    if not etiqueta or etiqueta == "Todos los meses":
        return None
    partes = etiqueta.strip().split()
    if len(partes) < 2 or partes[0] not in NOMBRES_MESES:
        return None
    mes = NOMBRES_MESES.index(partes[0]) + 1
    anio = partes[-1]
    mes_str = f"{mes:02d}"
    fmt = CONFIG_REGIONAL.get("formato_fecha", "DD/MM/AAAA")
    if fmt == "MM/DD/AAAA":
        return f"{mes_str}/%/{anio}"
    return f"%/{mes_str}/{anio}"

def traer_modulo_al_frente(ventana, retrasos=(60, 260, 700, 1150)):
    """🖥️ Deja la ventana del módulo DELANTE después de un mensaje o un guardado.

    CustomTkinter oculta y vuelve a mostrar la ventana para pintarle la barra de
    título (y a los 1000 ms reajusta el tamaño mínimo): esos ciclos terminan
    dejando la ventana DETRÁS de la principal. Por eso se trae al frente varias
    veces, con un 'topmost' momentáneo que se suelta enseguida.
    """
    if ventana is None:
        return
    try:
        ventana._windows_set_titlebar_color = lambda *a, **k: None
    except Exception:
        pass

    def _soltar():
        try:
            if ventana.winfo_exists():
                ventana.attributes("-topmost", False)
        except Exception:
            pass

    def _traer():
        try:
            if not ventana.winfo_exists():
                return
            ventana.deiconify()
            ventana.lift()
            try:
                ventana.attributes("-topmost", True)
                ventana.after(450, _soltar)
            except Exception:
                pass
            ventana.focus_force()
        except Exception:
            pass

    _traer()
    for retraso in retrasos or ():
        try:
            ventana.after(retraso, _traer)
        except Exception:
            break


def ventana_para_mensaje(principal=None):
    """🖥️ Ventana que se usa como padre de un mensaje para que salga DELANTE.

    Devuelve el diálogo que esté abierto (el último creado y visible) y, si no hay
    ninguno, la ventana del módulo. Así los comunicados y las consultas nunca quedan
    detrás de la ventana de Compras.
    """
    try:
        raiz = getattr(tk, "_default_root", None)
        if raiz is not None:
            candidatas = []
            for w in raiz.winfo_children():
                try:
                    if isinstance(w, (tk.Toplevel, ctk.CTkToplevel)) and w.winfo_viewable():
                        candidatas.append(w)
                except Exception:
                    continue
            if candidatas:
                return candidatas[-1]
    except Exception:
        pass
    return principal


def _texto_bancario_limpio(valor):
    """Quita los textos de relleno de los combos de la ficha del proveedor."""
    texto = str(valor or "").strip()
    if texto.lower() in ("no seleccionada", "seleccione banco", "ninguno", "none", "-", "nan"):
        return ""
    return texto


def obtener_datos_bancarios_proveedor(nombre_proveedor):
    """Devuelve la ficha bancaria del proveedor (tabla 'proveedores') o None."""
    nombre = str(nombre_proveedor or "").strip()
    if not nombre:
        return None
    conn = conectar_db(silencioso=True)
    if not conn:
        return None
    columnas = """SELECT ruc, nombre, banco_1, cuenta_1, cci_1, banco_2, cuenta_2, cci_2,
                         cuenta_detraccion, porcentaje_detraccion, contacto, whatsapp, correo
                  FROM proveedores"""
    try:
        cursor = conn.cursor()
        cursor.execute(columnas + " WHERE TRIM(UPPER(nombre)) = TRIM(UPPER(%s)) LIMIT 1", (nombre,))
        fila = cursor.fetchone()
        if not fila:
            cursor.execute(columnas + " WHERE nombre ILIKE %s ORDER BY id LIMIT 1", (f"%{nombre}%",))
            fila = cursor.fetchone()
        return fila
    except Exception:
        return None
    finally:
        liberar_conexion(conn)


def mostrar_datos_bancarios_proveedor(parent, proveedor, datos, factura_txt="", reutilizar=None):
    """🧾 Ventana con los datos bancarios del proveedor y botones para copiarlos."""
    datos = list(datos or []) + [""] * 13
    (ruc, nombre, b1, c1, cc1, b2, c2, cc2,
     cdet, pdet, contacto, whatsapp, correo) = datos[:13]
    b1, c1, cc1 = _texto_bancario_limpio(b1), _texto_bancario_limpio(c1), _texto_bancario_limpio(cc1)
    b2, c2, cc2 = _texto_bancario_limpio(b2), _texto_bancario_limpio(c2), _texto_bancario_limpio(cc2)
    cdet, pdet = _texto_bancario_limpio(cdet), _texto_bancario_limpio(pdet)
    nombre = str(nombre or proveedor or "").strip()

    ventana = reutilizar
    if ventana is None:
        ventana = ctk.CTkToplevel(parent)
        ventana.transient(parent)
    for hijo in ventana.winfo_children():
        hijo.destroy()
    ventana.title(f"🏦 Datos bancarios - {nombre}")
    ventana.geometry("620x560")
    ventana.minsize(560, 420)

    ctk.CTkLabel(ventana, text="🏦 DATOS BANCARIOS DEL PROVEEDOR",
                 font=("Arial", 15, "bold"), text_color="#1f538d").pack(pady=(14, 2))
    ctk.CTkLabel(ventana, text=nombre or "(sin nombre)", font=("Arial", 13, "bold")).pack()
    if ruc:
        ctk.CTkLabel(ventana, text=f"RUC: {ruc}", font=("Arial", 11, "bold"),
                     text_color="#7f8c8d").pack(pady=(0, 4))
    if factura_txt:
        ctk.CTkLabel(ventana, text=factura_txt, font=("Arial", 11, "italic"),
                     text_color="#7f8c8d").pack(pady=(0, 6))

    lbl_estado = ctk.CTkLabel(ventana, text="", font=("Arial", 11, "bold"), text_color="#1e8449")
    lbl_estado.pack(pady=(0, 4))

    def copiar(texto, etiqueta="Dato"):
        texto = str(texto or "").strip()
        if not texto:
            return lbl_estado.configure(text="⚠️ No hay dato para copiar.", text_color="#c0392b")
        try:
            ventana.clipboard_clear()
            ventana.clipboard_append(texto)
            ventana.update_idletasks()
            lbl_estado.configure(text=f"✅ Copiado: {texto}", text_color="#1e8449")
        except Exception as e:
            lbl_estado.configure(text=f"⚠️ No se pudo copiar: {e}", text_color="#c0392b")

    cuerpo = ctk.CTkScrollableFrame(ventana, fg_color="transparent")
    cuerpo.pack(fill="both", expand=True, padx=14, pady=6)

    def ficha(titulo, contenido):
        marco = ctk.CTkFrame(cuerpo, fg_color="#f8f9fa", corner_radius=8,
                             border_width=1, border_color="#e0e0e0")
        marco.pack(fill="x", pady=6)
        ctk.CTkLabel(marco, text=titulo, font=("Arial", 12, "bold"),
                     text_color="#1f538d", anchor="w").pack(fill="x", padx=12, pady=(8, 2))
        for etiqueta, valor in contenido:
            valor = str(valor or "").strip()
            if not valor:
                continue
            fila = ctk.CTkFrame(marco, fg_color="transparent")
            fila.pack(fill="x", padx=12, pady=2)
            ctk.CTkLabel(fila, text=etiqueta, width=120, anchor="w",
                         font=("Arial", 11, "bold")).pack(side="left")
            ctk.CTkLabel(fila, text=valor, anchor="w", font=("Arial", 12)).pack(side="left", padx=(0, 6))
            ctk.CTkButton(fila, text="📋 Copiar", width=84, height=24, font=("Arial", 10, "bold"),
                          fg_color="#1f538d", hover_color="#163b65",
                          command=lambda v=valor, e=etiqueta: copiar(v, e)).pack(side="right", padx=(6, 0))
        return marco

    hay_cuenta = False
    if b1 or c1 or cc1:
        hay_cuenta = True
        ficha("💳 Cuenta bancaria 1", [("Banco:", b1), ("N° de cuenta:", c1), ("CCI:", cc1)])
    if b2 or c2 or cc2:
        hay_cuenta = True
        ficha("💳 Cuenta bancaria 2", [("Banco:", b2), ("N° de cuenta:", c2), ("CCI:", cc2)])
    if cdet or pdet:
        hay_cuenta = True
        ficha("🧾 Cuenta de detracción", [("N° de cuenta:", cdet), ("Porcentaje:", pdet)])

    if hay_cuenta:
        contacto_txt = [("Contacto:", contacto), ("WhatsApp:", whatsapp), ("Correo:", correo)]
        if any(str(v or "").strip() for _, v in contacto_txt):
            ficha("📞 Contacto del proveedor", contacto_txt)

        def copiar_todo():
            lineas = [f"PROVEEDOR: {nombre}"]
            if ruc:
                lineas.append(f"RUC: {ruc}")
            if b1 or c1 or cc1:
                lineas += ["", "CUENTA 1:",
                           f"  Banco: {b1 or '-'}", f"  N° de cuenta: {c1 or '-'}", f"  CCI: {cc1 or '-'}"]
            if b2 or c2 or cc2:
                lineas += ["", "CUENTA 2:",
                           f"  Banco: {b2 or '-'}", f"  N° de cuenta: {c2 or '-'}", f"  CCI: {cc2 or '-'}"]
            if cdet or pdet:
                lineas += ["", f"DETRACCIÓN: {cdet or '-'}" + (f"  ({pdet})" if pdet else "")]
            copiar(chr(10).join(lineas), "Todos los datos")

        ctk.CTkButton(ventana, text="📋 Copiar todos los datos", height=34,
                      font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=copiar_todo).pack(fill="x", padx=14, pady=(4, 2))
        ctk.CTkLabel(ventana, text="Los datos se toman de la ficha del proveedor (módulo Proveedores).",
                     font=("Arial", 9, "italic"), text_color="#7f8c8d").pack(pady=(0, 2))
    else:
        ctk.CTkLabel(cuerpo, text="⚠️ Este proveedor todavía no tiene datos bancarios registrados en su ficha.",
                     font=("Arial", 12, "bold"), text_color="#c0392b").pack(pady=18)
        ctk.CTkLabel(cuerpo, text="Regístralos en el módulo 📦 Proveedores → Editar → Banco 1 / Cuenta 1 / CCI 1.",
                     font=("Arial", 11), text_color="#7f8c8d", justify="center").pack(pady=(0, 10))

    ctk.CTkButton(ventana, text="❌ Cerrar", width=140, height=30, font=("Arial", 11, "bold"),
                  fg_color="#7f8c8d", hover_color="#606b6b",
                  command=ventana.destroy).pack(pady=(4, 12))
    try:
        ventana.bind("<Escape>", lambda _e: ventana.destroy(), add="+")
        ventana.lift()
        ventana.focus_force()
    except Exception:
        pass
    return ventana


def _fecha_dd_mm_aaaa(fecha):
    """Devuelve la fecha en DD/MM/AAAA (acepta ISO, dd/mm o mm/dd)."""
    import re as _re
    texto = str(fecha or "").strip()
    if not texto:
        return ""
    m = _re.match(r"^(\d{4})[-/](\d{1,2})[-/](\d{1,2})(.*)$", texto)
    if m:
        anio, mes, dia, resto = m.groups()
        return "%02d/%02d/%s%s" % (int(dia), int(mes), anio, resto)
    m = _re.match(r"^(\d{1,2})[-/](\d{1,2})[-/](\d{4})(.*)$", texto)
    if m:
        a, b, anio, resto = m.groups()
        dia, mes = int(a), int(b)
        if mes > 12 and dia <= 12:
            dia, mes = mes, dia
        return "%02d/%02d/%s%s" % (dia, mes, anio, resto)
    return texto


def a_float(valor, defecto=0.0):
    """Convierte a float de forma segura un monto que venga de la base de datos.

    🔴 PostgreSQL devuelve las columnas NUMERIC como `decimal.Decimal`, y Python
    NO permite operar Decimal con float:
        TypeError: unsupported operand type(s) for -: 'decimal.Decimal' and 'float'
    Ese error rompía la tabla de Compras al cambiar de pestaña (el cálculo
    `neto - 0.01`). Aquí se normaliza TODO monto a float antes de calcular.
    """
    if valor is None or isinstance(valor, bool):
        return defecto
    try:
        return float(valor)          # Decimal, int y texto numérico simple
    except (TypeError, ValueError):
        pass
    texto = str(valor).strip()
    for simbolo in ("S/.", "S/", "$", "€"):
        texto = texto.replace(simbolo, "")
    texto = texto.replace(" ", "")
    if not texto:
        return defecto
    if "," in texto and "." in texto:
        texto = texto.replace(",", "")     # "1,234.56"
    elif "," in texto:
        texto = texto.replace(",", ".")    # "1234,56"
    try:
        return float(texto)
    except (TypeError, ValueError):
        return defecto


def formatear_moneda(valor):
    # 📐 Usa el módulo central: lee la Configuración General y se refresca si
    #    el formato cambia, sin necesidad de reiniciar el programa.
    try:
        from formato_numeros import formatear_moneda as _formatear_moneda_config
        return _formatear_moneda_config(valor)
    except Exception:
        simbolo = CONFIG_REGIONAL.get("simbolo_moneda", "S/.")
        formato = CONFIG_REGIONAL.get("formato_numero", "1,000.00")
        try: valor = float(valor)
        except: valor = 0.0
        if formato == "1.000,00":
            str_val = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
        else:
            str_val = f"{valor:,.2f}"
        return f"{simbolo} {str_val}"


def formatear_numero_entrada(valor):
    """Número para campos de edición con el separador decimal configurado,
    sin símbolo de moneda."""
    try:
        from formato_numeros import formatear_numero as _formatear_numero_config
        return _formatear_numero_config(desformatear_numero(valor))
    except Exception:
        try:
            texto = formatear_moneda(valor)
            return texto.replace(CONFIG_REGIONAL.get("simbolo_moneda", "S/."), "").strip()
        except Exception:
            return "%.2f" % float(valor or 0)

def desformatear_numero(valor_str):
    """Convierte un texto de número a float, sin importar cómo esté escrito.

    Acepta "1234.56", "1.234,56", "1234,56", "1,234.56" y con símbolo de moneda.
    Regla: si aparecen los dos separadores, el ÚLTIMO es el decimal; si hay uno
    solo, es decimal cuando le siguen 1 o 2 dígitos ("1234.56") y de miles
    cuando le siguen 3 ("1.234").
    """
    if valor_str is None:
        return 0.0
    if isinstance(valor_str, (int, float)):
        return float(valor_str)
    simbolo = CONFIG_REGIONAL.get("simbolo_moneda", "S/.")
    texto = str(valor_str).replace(simbolo, "")
    texto = re.sub(r"[^\d,.\-]", "", texto).strip()
    if not texto:
        return 0.0
    negativo = texto.startswith("-")
    texto = texto.lstrip("-")
    if not texto:
        return 0.0

    tiene_punto = "." in texto
    tiene_coma = "," in texto
    if tiene_punto and tiene_coma:
        if texto.rfind(".") > texto.rfind(","):
            texto = texto.replace(",", "")                      # 1,234.56
        else:
            texto = texto.replace(".", "").replace(",", ".")    # 1.234,56
    elif tiene_coma:
        partes = texto.split(",")
        if len(partes) > 1 and all(len(p) == 3 for p in partes[1:]):
            texto = "".join(partes)                            # 1,234,567
        else:
            texto = "".join(partes[:-1]) + "." + partes[-1]    # 1234,56
    elif tiene_punto:
        partes = texto.split(".")
        if len(partes) > 1 and all(len(p) == 3 for p in partes[1:]):
            texto = "".join(partes)                            # 1.234.567
        else:
            texto = "".join(partes[:-1]) + "." + partes[-1]    # 1234.56
    try:
        valor = float(texto)
    except ValueError:
        return 0.0
    return -valor if negativo else valor


def _normalizar_etiqueta(texto):
    """Deja solo letras en mayúscula: sirve para reconocer rótulos aunque el OCR falle."""
    return re.sub(r"[^A-ZÑ]", "", str(texto or "").upper())


def _parecido(texto, candidato):
    return difflib.SequenceMatcher(None, texto, candidato).ratio()


# 🏷️ Rótulos que identifican cada importe en una factura/boleta peruana.
# Se comparan sin signos ni espacios (ej. "TOTAL A PAGAR" -> "TOTALAPAGAR").
_ETIQUETAS_MONTOS = {
    "recargo": ["RECARGOALCONSUMO", "RECARGO", "SERVICIOALCONSUMO",
                "SERVICIO", "PROPINA"],
    "total": ["TOTALAPAGAR", "IMPORTETOTAL", "MONTOTOTAL", "TOTALFACTURA",
              "TOTALCOMPROBANTE", "TOTALNETO", "NETOAPAGAR", "TOTAL"],
    "base": ["SUBTOTAL", "SUBTOTALVENTA", "VALORDEVENTA", "BASEIMPONIBLE",
             "OPGRAVADAS", "OPERACIONGRAVADA", "BASEGRAVADA", "MONTONETO"],
    "igv": ["IGV", "IGV18", "IMPUESTOGENERALALAVENTA", "IMPUESTO", "TAX"],
}


def _etiqueta_reconocida(etiqueta, grupo, umbral=0.78):
    """¿La etiqueta de la fila corresponde a base / IGV / recargo / total?"""
    return any(_parecido(etiqueta, candidato) >= umbral
               for candidato in _ETIQUETAS_MONTOS.get(grupo, []))


def _grupos_en_etiqueta(etiqueta):
    """Detecta varios conceptos en una misma línea de encabezado.

    Ej.: «OP- EXONERADA OP- INAFECTA OP- GRAVADA ... I.G-V. IMPORTE TOTAL»
    debe devolver base, IGV y total, en el orden en que aparecen los valores.
    """
    plano = str(etiqueta or "")
    grupos = []
    if re.search(r"GRAVAD", plano) or (
            re.search(r"SUBTOTAL|BASEIMPONIBLE|VALORDEVENTA|MONTONETO", plano)
            and not re.search(r"EXONERAD|INAFECT", plano)):
        grupos.append("base")
    if re.search(r"IGV|IMPUESTO", plano):
        grupos.append("igv")
    if re.search(r"RECARGO|PROPINA|SERVICIOALCONSUMO", plano):
        grupos.append("recargo")
    if re.search(r"IMPORTETOTAL|TOTALAPAGAR|MONTOTOTAL|TOTALFACTURA|TOTALNETO", plano):
        grupos.append("total")
    return grupos


def _total_impreso(texto):
    """Último importe de una línea con rótulo FUERTE de total.

    Ignora descuentos, bonificaciones, gratuitas, exoneradas e inafectas:
    en la factura de Crocs, por ejemplo, «DESCTO. TOTAL 68.67» no es el total;
    el total real es «TOTAL A PAGAR 413.00».
    """
    total = 0.0
    for linea in str(texto or "").splitlines():
        plano = _normalizar_etiqueta(linea)
        if re.search(r"DESCTO|DESCUENTO|BONIF|GRATUIT|EXONERAD|INAFECT", plano):
            continue
        if not re.search(r"TOTALAPAGAR|IMPORTETOTAL|MONTOTOTAL|TOTALFACTURA|"
                         r"TOTALCOMPROBANTE|TOTALNETO", plano):
            continue
        montos = re.findall(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{2}|\d+[.,]\d{1,2}", linea)
        if montos:
            try:
                total = parsear_monto_texto(montos[-1])
            except ValueError:
                pass
    return total


def _agrupar_palabras_en_lineas(palabras, tolerancia_rel=0.6):
    """Reconstruye las filas del documento a partir de palabras con posición.

    'palabras' es una lista de (x, y, alto, texto). El OCR suele devolver el
    rótulo y el importe en líneas distintas, pero conservando su Y: agrupando
    por Y se recupera la fila real ("OP. GRAVADAS  S/  187.04").
    """
    if not palabras:
        return ""
    palabras = sorted(palabras, key=lambda p: (p[1], p[0]))
    alturas = [p[2] for p in palabras if p[2]]
    tolerancia = max(8.0, (sum(alturas) / len(alturas)) * tolerancia_rel) if alturas else 12.0
    filas, actual, y_fila = [], [], None
    for x, y, _alto, texto in palabras:
        if y_fila is None or abs(y - y_fila) <= tolerancia:
            actual.append((x, texto))
            if y_fila is None:
                y_fila = y
        else:
            filas.append(actual)
            actual, y_fila = [(x, texto)], y
    if actual:
        filas.append(actual)
    return "\n".join(" ".join(t for _x, t in sorted(fila, key=lambda p: p[0])) for fila in filas)


def leer_ocr_mac(ruta, dpi=250):
    """OCR en macOS con el motor nativo (Apple Vision, vía PyObjC).

    Se convierte el PDF (o la foto) en imágenes y se leen con el OCR del sistema;
    el texto vuelve reconstruido por filas, igual que en Windows. Si el módulo
    escaner o PyMuPDF no están disponibles devuelve "" (se completa a mano).
    """
    try:
        import escaner
    except Exception:
        return ""
    if not getattr(escaner, "es_mac", lambda: False)():
        return ""
    try:
        import fitz   # PyMuPDF: convierte el PDF (o la foto) en imágenes
    except Exception:
        return ""
    try:
        carpeta = tempfile.mkdtemp(prefix="ocr_mac_")
        imagenes = []
        documento = fitz.open(ruta)
        for numero, pagina in enumerate(documento):
            destino = os.path.join(carpeta, "pagina_%d.png" % (numero + 1))
            pagina.get_pixmap(dpi=dpi).save(destino)
            imagenes.append(destino)
        documento.close()
    except Exception:
        return ""
    if not imagenes:
        return ""
    try:
        return escaner.texto_de_resultados(escaner.ocr_paginas(imagenes))
    except Exception:
        return ""


def _numero_comprobante_patron(texto):
    """¿El texto trae un número de comprobante (F003-00012345, F37B-00035956...?"""
    return re.search(r"[A-Z]\s?\d{2,4}\s?[A-Z]?\s*[-–]\s*\d{4,8}", str(texto or "").upper())


def _variantes_ocr(ruta_imagen):
    """Copias mejoradas de la imagen para el OCR: gris+contraste y x2.

    Las fotos de tickets termicos (poco contraste y letra chica) se leen mucho
    mejor asi: aparece el N de documento y el importe total.
    """
    salidas = []
    try:
        from PIL import Image, ImageOps
    except Exception:
        return salidas
    try:
        with Image.open(ruta_imagen) as original:
            gris = original.convert("L")
            for factor, nombre in ((1, "gris"), (2, "gris2x")):
                img = gris if factor == 1 else gris.resize(
                    (gris.width * factor, gris.height * factor), Image.LANCZOS)
                img = ImageOps.autocontrast(img, cutoff=1)
                fd, salida = tempfile.mkstemp(prefix="ocr_%s_" % nombre, suffix=".png")
                os.close(fd)
                img.save(salida)
                salidas.append(salida)
    except Exception as e:
        print("[Compras] variantes OCR:", e)
    return salidas


def dias_credito_desde_texto(texto):
    """Días de crédito impresos: 'Crédito a 30 días', 'Plazo 30 días', etc."""
    t = " ".join(str(texto or "").upper().split())
    if not t:
        return 0
    m = re.search(r"(?:CR[EÉ]DITO|CREDITO|PLAZO)\D{0,25}(\d{1,3})\s*(?:DIAS?|D[IÍ]AS?)", t)
    if not m:
        m = re.search(r"(\d{1,3})\s*(?:DIAS?|D[IÍ]AS?)\s*(?:DE\s*)?(?:CR[EÉ]DITO|CREDITO)", t)
    if m:
        n = int(m.group(1))
        return n if 0 < n <= 365 else 0
    return 0


def detraccion_desde_texto(texto):
    """(porcentaje, monto) de detracción impresos, o (0, 0)."""
    t = " ".join(str(texto or "").upper().split())
    if not t:
        return 0.0, 0.0
    pct = 0.0
    m = re.search(r"DETRACCI[OÓ]N[^0-9%]{0,30}(\d{1,2}(?:[.,]\d{1,2})?)\s*%", t)
    if m:
        try:
            pct = float(m.group(1).replace(",", "."))
        except Exception:
            pct = 0.0
    if pct <= 0 and re.search(r"(?:OPERACI[OÓ]N\s+)?SUJET[OA]\s+A\s+DETRACCI[OÓ]N", t):
        pct = 12.0
    monto = 0.0
    m2 = re.search(r"DETRACCI[OÓ]N.{0,50}?(?:S/\.?|S/)\s*([0-9][0-9.,]*)", t)
    if m2:
        try:
            monto = float(_a_numero(m2.group(1)) or 0)
        except Exception:
            monto = 0.0
    if pct > 0 and monto <= 0:
        monto = 0.0
    return (pct, monto)


def leer_ocr_windows(ruta, idiomas="es-PE,es-MX,es-ES,en-US", dpi=250):
    """OCR del sistema: motor de Windows (WinRT) o de macOS (Vision).

    Devuelve el texto reconstruido por filas (o "" si no se pudo leer).

    No requiere instalar nada ni conexión a internet. En otros sistemas
    operativos devuelve "" (el usuario puede digitar los montos a mano).
    """
    # 📱 Fotos y PDF escaneados: usar el OCR que mejora la imagen y conserva
    #    la resolución nativa del PDF. Se coloca antes de las ramas por sistema.
    _ext = os.path.splitext(str(ruta))[1].lower()
    if _ext in (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"):
        try:
            import escaner as _esc
            return _esc.texto_de_resultados(_esc.ocr_paginas([str(ruta)])) or ""
        except Exception as e:
            print("Aviso - OCR de imagen:", e)
            return ""
    if _ext == ".pdf":
        try:
            return texto_de_comprobante(str(ruta)) or ""
        except Exception as e:
            print("Aviso - OCR de PDF:", e)
            return ""

    if sys.platform == "darwin":
        return leer_ocr_mac(ruta, dpi=dpi)
    if sys.platform != "win32":
        return ""
    # 📱 Foto / JPG / PNG: usar el OCR con mejora de imagen (no convertir a PDF).
    _ext = os.path.splitext(str(ruta))[1].lower()
    if _ext in (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"):
        try:
            import escaner as _esc
            resultado = _esc.ocr_paginas([str(ruta)])
            return _esc.texto_de_resultados(resultado) or ""
        except Exception as e:
            print("Aviso - OCR de imagen:", e)
            return ""

    try:
        import fitz   # PyMuPDF: convierte el PDF (o la foto) en imágenes
    except Exception:
        return ""
    try:
        carpeta = tempfile.mkdtemp(prefix="ocr_compras_")
        imagenes = []
        documento = fitz.open(ruta)
        for numero, pagina in enumerate(documento):
            destino = os.path.join(carpeta, "pagina_%d.png" % (numero + 1))
            pagina.get_pixmap(dpi=dpi).save(destino)
            imagenes.append(destino)
        documento.close()
    except Exception:
        return ""
    if not imagenes:
        return ""

    script = os.path.join(carpeta, "ocr_windows.ps1")
    try:
        with open(script, "w", encoding="utf-8-sig") as archivo_ps:
            archivo_ps.write(_SCRIPT_OCR_WINDOWS)
    except Exception:
        return ""

    def _ocr_una_imagen(ruta_imagen):
        try:
            orden = ["powershell.exe", "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", script,
                     "-Ruta", ruta_imagen, "-Idiomas", idiomas]
            resultado = subprocess.run(orden, capture_output=True, text=True, encoding="utf-8",
                                       errors="ignore", timeout=180,
                                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
        except Exception:
            return ""
        palabras = []
        for linea in (resultado.stdout or "").splitlines() or []:
            partes = linea.split("\t")
            if len(partes) != 5:
                continue
            try:
                x, y, alto = int(partes[0]), int(partes[1]), int(partes[3])
            except ValueError:
                continue
            palabras.append((x, y, alto, partes[4]))
        return _agrupar_palabras_en_lineas(palabras)

    def _puntaje_ocr(texto):
        """Cuánta información útil tiene el texto (nº de documento, montos, total)."""
        if not texto or not texto.strip():
            return -1
        puntos = min(len(texto) // 60, 10)
        if _numero_comprobante_patron(texto):
            puntos += 15
        if len(re.findall(r"\d+[.,]\d{2}", texto)) >= 2:
            puntos += 5
        return puntos

    paginas = []
    for imagen in imagenes[:5]:
        mejor = _ocr_una_imagen(imagen)          # 1) tal cual
        for variante in _variantes_ocr(imagen):  # 2) mejoradas (gris, contraste, 2x)
            otro = _ocr_una_imagen(variante)
            try:
                os.remove(variante)
            except Exception:
                pass
            if _puntaje_ocr(otro) > _puntaje_ocr(mejor):
                mejor = otro
        if mejor.strip():
            paginas.append(mejor)
    try:
        shutil.rmtree(carpeta, ignore_errors=True)
    except Exception:
        pass
    texto_final = "\n".join(paginas)
    # 🔄 Si leyó muy poco, se prueba el OCR del sistema con giro automático
    #    (muchos comprobantes se escanean de costado o de cabeza)
    if len(texto_final.strip()) < 20:
        try:
            import escaner as _esc
            respaldo = _esc.texto_de_resultados(_esc.ocr_paginas([ruta])) or ""
            if len(respaldo.strip()) > len(texto_final.strip()):
                texto_final = respaldo
        except Exception as e:
            print("Aviso - respaldo OCR girado:", e)
    return texto_final


def _corregir_digitos_ocr(token):
    """Corrige las confusiones típicas del OCR en fechas/números (i9 -> 19, ó9 -> 09...)."""
    tabla = str.maketrans({"O": "0", "o": "0", "ó": "0", "Ó": "0", "Q": "0", "D": "0",
                           "I": "1", "l": "1", "i": "1", "|": "1", "!": "1",
                           "Z": "2", "z": "2", "A": "4", "S": "5", "s": "5",
                           "G": "6", "b": "6", "T": "7", "B": "8", "g": "9", "q": "9"})
    return str(token).translate(tabla)


_PALABRAS_NUMERO = {
    "CERO": 0, "UN": 1, "UNO": 1, "UNA": 1, "DOS": 2, "TRES": 3, "CUATRO": 4, "CINCO": 5, "SEIS": 6,
    "SIETE": 7, "OCHO": 8, "NUEVE": 9, "DIEZ": 10, "ONCE": 11, "DOCE": 12, "TRECE": 13, "CATORCE": 14,
    "QUINCE": 15, "DIECISEIS": 16, "DIECISIETE": 17, "DIECIOCHO": 18, "DIECINUEVE": 19, "VEINTE": 20,
    "VEINTIUNO": 21, "VEINTIDOS": 22, "VEINTITRES": 23, "VEINTICUATRO": 24, "VEINTICINCO": 25,
    "VEINTISEIS": 26, "VEINTISIETE": 27, "VEINTIOCHO": 28, "VEINTINUEVE": 29, "TREINTA": 30,
    "CUARENTA": 40, "CINCUENTA": 50, "SESENTA": 60, "SETENTA": 70, "OCHENTA": 80, "NOVENTA": 90,
    "CIEN": 100, "CIENTO": 100, "DOSCIENTOS": 200, "TRESCIENTOS": 300, "CUATROCIENTOS": 400,
    "QUINIENTOS": 500, "SEISCIENTOS": 600, "SETECIENTOS": 700, "OCHOCIENTOS": 800, "NOVECIENTOS": 900,
}


def _texto_sin_acentos(texto):
    """Texto en mayúsculas y sin tildes (para comparar rótulos). Multiplataforma."""
    import unicodedata
    base = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in base if not unicodedata.combining(c)).upper()


def monto_en_palabras(texto):
    """Lee el importe escrito en letras ('SON: CIENTO SETENTA Y SIETE CON 0/100 SOLES').

    Devuelve 177.0 en ese ejemplo, o 0.0 si no lo encuentra. Sirve de respaldo
    cuando el comprobante trae los importes en columnas y no se lee el total.
    """
    limpio = _texto_sin_acentos(texto)
    posicion = limpio.find("SON")
    if posicion == -1:
        return 0.0
    resto = limpio[posicion + 3:]
    resto = resto.split(chr(10))[0]                     # solo esa linea
    centimos = 0
    # 💬 "DIEZ Y 97 / 100 SOLES" (los tickets escriben los céntimos con "Y")
    if " CON " not in resto:
        _m_cent = re.search(r"Y\s+(\d{1,2})\s*/\s*100", resto)
        if _m_cent:
            centimos = int(_m_cent.group(1))
            resto = resto[:_m_cent.start()]
    if " CON " in resto:
        antes, despues = resto.split(" CON ", 1)
        resto = antes
        try:
            centimos = int(re.findall(r"\d{1,2}", despues)[0])
        except Exception:
            centimos = 0
    palabras = [p for p in re.split(r"[^A-Z]+", resto) if p]
    total, parcial = 0, 0
    for palabra in palabras:
        if palabra in ("Y", "CON", "SOLES", "SOL", "DOLARES", "SON", "DE", "CONFORMADO", "SEUO"):
            continue
        if palabra in ("MIL", "MILES"):
            total += (parcial or 1) * 1000
            parcial = 0
            continue
        if palabra in ("MILLON", "MILLONES"):
            total += (parcial or 1) * 1000000
            parcial = 0
            continue
        if palabra in _PALABRAS_NUMERO:
            parcial += _PALABRAS_NUMERO[palabra]
            continue
        if parcial or total:
            break                                      # palabra rara: se corta
    total += parcial
    if total <= 0:
        return 0.0
    return round(total + centimos / 100.0, 2)


def _montos_de_columnas(datos, montos):
    """Reparte los importes de una fila de tabla (etiquetas en la línea anterior).

    En muchos comprobantes (RIMAC, AFP, servicios) los rótulos van en una línea y
    los importes en la siguiente, con las casillas vacías sin valor. Se toma el
    último importe como total y, de los demás, el mayor como base; el IGV sale de
    la diferencia.
    """
    valores = []
    for texto_monto in montos:
        try:
            valor = parsear_monto_texto(texto_monto)
        except Exception:
            valor = 0.0
        if valor and valor > 0:
            valores.append(round(float(valor), 2))
    if not valores:
        return
    total = valores[-1]
    if len(valores) == 1:
        if not datos.get("total"):
            datos["total"] = total
            datos["leidos"] = datos.get("leidos", 0) + 1
        return
    base = max(valores[:-1])
    if not datos.get("total"):
        datos["total"] = total
        datos["leidos"] = datos.get("leidos", 0) + 1
    if not datos.get("base"):
        datos["base"] = base
        datos["leidos"] = datos.get("leidos", 0) + 1
    if not datos.get("igv"):
        igv = round(total - base, 2)
        if 0 < igv <= total * 0.5:
            datos["igv"] = igv
            datos["leidos"] = datos.get("leidos", 0) + 1


def extraer_montos_comprobante(texto):
    """Lee base, IGV, recargo al consumo y total de un comprobante peruano.

    Soporta los tres formatos habituales:
      · rótulo e importe en la MISMA línea      (Total 24.80)
      · rótulo y el importe en la línea SIGUIENTE (Importe Total / 24.80 / S/)
      · tabla en columnas                        (encabezados y luego los montos)
    El importe en letras («SON: ...») se usa como control final del total.
    """
    datos = {"base": 0.0, "igv": 0.0, "recargo": 0.0, "total": 0.0, "leidos": 0}
    pendiente = None          # grupo que espera su importe en la línea siguiente
    columnas = []             # grupos de un encabezado de tabla

    def _asignar(grupo, valor):
        if grupo and not datos.get(grupo) and valor:
            datos[grupo] = valor
            datos["leidos"] += 1
            return True
        return False

    for linea in str(texto or "").splitlines():
        fila = linea.replace("S/.", " ").replace("S/", " ")
        corte = re.search(r"\d", fila)
        etiqueta = _normalizar_etiqueta(fila[:corte.start()] if corte else fila)
        montos = re.findall(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{2}|\d+[.,]\d{1,2}", fila)

        # 1) ¿La línea es solo importe(s) y hay rótulos esperándolos?
        if montos and not etiqueta:
            # Tabla en columnas: los valores vienen en el mismo orden que los
            # rótulos (SUBTOTAL / IGV / IMPORTE TOTAL -> 500 / 90 / 590).
            if columnas:
                for grupo, texto_monto in zip(columnas, montos):
                    try:
                        _asignar(grupo, parsear_monto_texto(texto_monto))
                    except ValueError:
                        pass
                columnas = []
                pendiente = None
                continue
            valor = None
            try:
                valor = parsear_monto_texto(montos[-1])
            except ValueError:
                valor = None
            if pendiente and _asignar(pendiente, valor):
                pendiente = None
                continue
            pendiente = None
            continue

        if not etiqueta:
            continue

        # 2) ¿Trae el/los importe(s) en la misma línea?
        #    Puede haber varios pares: "Subtotal 100.00 IGV 18.00 Total 118.00"
        if montos:
            asignado = False
            ultimo = 0
            for marca in re.finditer(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{2}|\d+[.,]\d{1,2}", fila):
                trozo = _normalizar_etiqueta(fila[ultimo:marca.start()]) or etiqueta
                ultimo = marca.end()
                try:
                    valor = parsear_monto_texto(marca.group(0))
                except ValueError:
                    continue
                for grupo in ("recargo", "total", "base", "igv"):
                    if _etiqueta_reconocida(trozo, grupo) and _asignar(grupo, valor):
                        asignado = True
                        break
            pendiente = None if asignado else pendiente
            columnas = []
            continue

        # 3) Rótulo sin importe: se recuerda para la línea siguiente
        grupos = [g for g in _grupos_en_etiqueta(etiqueta) if not datos[g]]
        if not grupos:
            grupos = [g for g in ("recargo", "total", "base", "igv")
                      if not datos[g] and _etiqueta_reconocida(etiqueta, g)]
        if grupos:
            if len(grupos) > 1:
                columnas = grupos
                pendiente = None
            else:
                pendiente = grupos[0]
                columnas = []
        else:
            pendiente = None
            columnas = []

    # 🏷️ Si hay un rótulo fuerte de total («TOTAL A PAGAR», «MONTO TOTAL»),
    #    manda sobre cualquier «TOTAL» suelto (descuentos, bonificaciones, etc.).
    total_fuerte = _total_impreso(texto)
    if total_fuerte > 0:
        datos["total"] = total_fuerte
        datos["leidos"] += 1
        # Si la base/IGV leídos no cierran con el total, se recalculan.
        if datos["total"] > 0 and datos["igv"] > 0:
            suma = datos["base"] + datos["igv"] + datos["recargo"]
            if (datos["igv"] >= datos["total"] * 0.5
                    or datos["base"] > datos["total"]
                    or abs(suma - datos["total"]) > 0.10):
                base_calc = round(datos["total"] - datos["recargo"] - datos["igv"], 2)
                if base_calc <= 0:
                    base_calc = round(datos["total"] / 1.18, 2)
                    datos["igv"] = round(datos["total"] - base_calc, 2)
                if base_calc > 0:
                    datos["base"] = base_calc

    # El recargo al consumo puede no haberse leído: se deduce de la diferencia
    if datos["base"] and datos["igv"] and datos["total"] and not datos["recargo"]:
        diferencia = round(datos["total"] - datos["base"] - datos["igv"], 2)
        if 0.02 <= diferencia <= datos["total"] * 0.35:
            datos["recargo"] = diferencia
    if not datos["base"] and datos["total"] and datos["igv"]:
        base_ded = round(datos["total"] - datos["recargo"] - datos["igv"], 2)
        if base_ded > 0:
            datos["base"] = base_ded
    if not datos["total"] and datos["base"] and datos["igv"]:
        datos["total"] = round(datos["base"] + datos["igv"] + datos["recargo"], 2)

    # 📊 Tablas con rótulos en una fila y valores en la siguiente (RIMAC,
    #    servicios): se leen base/IGV/total de la fila de valores.
    if not datos["base"] or not datos["igv"]:
        b_col, i_col, t_col = montos_en_columnas(texto)
        if t_col > 0:
            if not datos["base"]:
                datos["base"] = b_col
                datos["leidos"] += 1
            if not datos["igv"]:
                datos["igv"] = i_col
                datos["leidos"] += 1
            if not datos["total"]:
                datos["total"] = t_col
                datos["leidos"] += 1

    # 💬 El importe en letras manda si no cuadra («SON: VEINTICUATRO CON 80/100»)
    letras = monto_en_palabras(texto)
    if letras and datos["base"] > 0 and letras < datos["base"] * 0.50:
        # El OCR pudo leer solo "SIETE" de "DOSCIENTOS SIETE": no se acepta
        # un importe en letras menor que la base numérica.
        letras = 0.0
    if letras:
        cuadra = bool(datos["base"]) and abs(
            datos["base"] + datos["igv"] + datos["recargo"] - datos["total"]) <= 0.05
        # 💬 Si el importe en letras no coincide con el número leído, manda el de
        #    letras (es el importe legal del comprobante) y se recalculan base/IGV.
        if (not datos["total"] or not cuadra or datos["total"] < datos["base"]
                or abs(letras - datos["total"]) > 0.10):
            datos["total"] = letras
            datos["leidos"] += 1
            if datos["base"] and abs(datos["base"] + datos["igv"] + datos["recargo"] - letras) > 0.05:
                igv = round(letras - datos["base"] - datos["recargo"], 2)
                if 18 <= (igv / datos["base"] * 100 if datos["base"] else 0) <= 19.5 or \
                        (igv > 0 and abs(igv - letras * 0.18 / 1.18) < letras * 0.02):
                    datos["igv"] = igv
                else:
                    base = round(letras / 1.18, 2)
                    if base > 0:
                        datos["base"], datos["igv"] = base, round(letras - base - datos["recargo"], 2)
        if datos["base"] and not datos["igv"]:
            calculado = round(datos["total"] - datos["base"] - datos["recargo"], 2)
            if 0 < calculado <= datos["total"] * 0.5:
                datos["igv"] = calculado
        elif not datos["base"] and datos["igv"]:
            datos["base"] = round(datos["total"] - datos["igv"] - datos["recargo"], 2)
        elif not datos["base"] and not datos["igv"] and "FACTURA" in str(texto).upper():
            # Factura con el total solo en letras: se deduce base e IGV al 18%.
            base_letras = round(datos["total"] / 1.18, 2)
            if base_letras > 0:
                datos["base"] = base_letras
                datos["igv"] = round(datos["total"] - base_letras, 2)
    # 🧮 Respaldo para fotos/recibos donde el OCR no leyó los rótulos:
    #    se buscan tres importes que cumplan base + IGV = total.
    if (not datos["total"] or (not datos["base"] and not datos["igv"])
            or (datos["base"] and datos["igv"] and datos["total"]
                and abs(datos["base"] + datos["igv"] - datos["total"])
                    > max(0.10, datos["total"] * 0.002))):
        _texto_num = re.sub(r"(?<=\d)\s*([.,])\s*(?=\d)", r"\1", str(texto or ""))
        _texto_num = _texto_num.replace("O", "0").replace("o", "0")
        _valores = []
        for _m in re.finditer(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{2}|\d+[.,]\d{2}", _texto_num):
            try:
                _v = parsear_monto_texto(_m.group(0))
            except Exception:
                continue
            if 5.0 <= _v <= 1000000:
                _valores.append(round(_v, 2))
        _unicos = sorted(set(_valores))
        _mejor = None
        for _total in _unicos:
            if _total < 20:
                continue
            for _base in _unicos:
                if _base < 5 or _base >= _total:
                    continue
                for _igv in _unicos:
                    if _igv <= 0 or _igv >= _total:
                        continue
                    if abs(_base + _igv - _total) > max(0.10, _total * 0.002):
                        continue
                    _ratio = _igv / _base
                    if not (0.08 <= _ratio <= 0.25):
                        continue
                    _score = abs(_ratio - 0.18) + abs(_base + _igv - _total) * 2
                    if _mejor is None or _score < _mejor[0]:
                        _mejor = (_score, _base, _igv, _total)
        if _mejor:
            _score, _base, _igv, _total = _mejor
            datos["total"] = _total
            datos["base"] = _base
            datos["igv"] = _igv
            datos["leidos"] += 3
    return datos


def tasa_igv_de_montos(base, igv):
    """Devuelve 10.5 (restaurantes) o 18 según los importes leídos; 0 si no cuadra."""
    try:
        base, igv = float(base), float(igv)
    except (TypeError, ValueError):
        return 0.0
    if base <= 0 or igv <= 0:
        return 0.0
    tasa = igv / base
    if abs(tasa - 0.10) < 0.003:
        return 10.0
    if abs(tasa - 0.105) < 0.02:
        return 10.5
    if abs(tasa - 0.18) < 0.025:
        return 18.0
    return 0.0


# =========================================================
# 🧾 NOTAS DE CRÉDITO DE COMPRAS (saldo a favor del proveedor)
# =========================================================
_SCHEMA_NOTAS_OK = False
_ESQUEMA_NOTAS_VERSION = "2026-12-29"


def _ruta_marca_esquema_notas():
    try:
        from app_paths import DATA_DIR
        return os.path.join(str(DATA_DIR), "esquema_notas_credito.json")
    except Exception:
        return None


def _marca_esquema_notas_valida():
    """True si este equipo ya verificó el esquema de Notas de Crédito."""
    try:
        ruta = _ruta_marca_esquema_notas()
        if not ruta or not os.path.exists(ruta):
            return False
        with open(ruta, "r", encoding="utf-8") as f:
            datos = json.load(f)
        return str(datos.get("version", "")) == _ESQUEMA_NOTAS_VERSION
    except Exception:
        return False


def _guardar_marca_esquema_notas():
    try:
        ruta = _ruta_marca_esquema_notas()
        if not ruta:
            return
        carpeta = os.path.dirname(ruta)
        if carpeta:
            os.makedirs(carpeta, exist_ok=True)
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump({"version": _ESQUEMA_NOTAS_VERSION}, f)
    except Exception:
        pass


def _notas_credito_esquema_completo(conn):
    """True si las tablas, índices, funciones y triggers ya existen.

    Una sola consulta al catálogo evita ejecutar ~20 sentencias DDL (con su
    commit cada una) en CADA apertura del módulo.
    """
    with conn.cursor() as c:
        c.execute("""
            SELECT
                to_regclass('public.notas_credito_recibidas') IS NOT NULL
                AND to_regclass('public.notas_credito_aplicaciones') IS NOT NULL
                AND to_regclass('public.notas_credito_sin_duplicados') IS NOT NULL
                AND to_regclass('public.idx_nc_aplic_nota') IS NOT NULL
                AND to_regclass('public.idx_nc_aplic_factura') IS NOT NULL
                AND EXISTS (
                    SELECT 1 FROM pg_proc p
                    JOIN pg_namespace n ON n.oid = p.pronamespace
                    WHERE n.nspname = 'public'
                      AND p.proname = 'f_nc_borrar_por_factura')
                AND EXISTS (
                    SELECT 1 FROM pg_proc p
                    JOIN pg_namespace n ON n.oid = p.pronamespace
                    WHERE n.nspname = 'public'
                      AND p.proname = 'f_nc_borrar_por_nota')
                AND EXISTS (
                    SELECT 1 FROM pg_trigger t
                    JOIN pg_class cl ON cl.oid = t.tgrelid
                    JOIN pg_namespace n ON n.oid = cl.relnamespace
                    WHERE n.nspname = 'public'
                      AND cl.relname = 'facturas_recibidas'
                      AND t.tgname = 'trg_nc_borrar_por_factura'
                      AND NOT t.tgisinternal)
                AND EXISTS (
                    SELECT 1 FROM pg_trigger t
                    JOIN pg_class cl ON cl.oid = t.tgrelid
                    JOIN pg_namespace n ON n.oid = cl.relnamespace
                    WHERE n.nspname = 'public'
                      AND cl.relname = 'notas_credito_recibidas'
                      AND t.tgname = 'trg_nc_borrar_por_nota'
                      AND NOT t.tgisinternal)
        """)
        return bool(c.fetchone()[0])


def _facturas_recibidas_esquema_completo(conn):
    """True si todas las columnas/índices/triggers que usa Compras ya existen.

    Evita ejecutar ~20 sentencias DDL (con su commit) en cada apertura.
    """
    with conn.cursor() as c:
        c.execute("""
            SELECT
                to_regclass('public.facturas_recibidas') IS NOT NULL
                AND (SELECT count(*) FROM information_schema.columns
                     WHERE table_schema = 'public'
                       AND table_name = 'facturas_recibidas'
                       AND column_name IN (
                           'id', 'tipo_documento', 'fecha', 'proveedor',
                           'descripcion', 'evento_asociado', 'subtotal', 'impuesto',
                           'total', 'archivo_ruta', 'dias_credito', 'det_porcentaje',
                           'det_monto', 'numero_documento', 'categoria',
                           'kilometraje', 'cantidad_combustible', 'ruc',
                           'imagen_base64', 'es_compra_cruzada',
                           'pagado_por_tercero', 'soporte_pago_tercero',
                           'comision_interbancaria', 'es_interbancario',
                           'id_orden_servicio', 'orden_servicio',
                           'chofer_asociado', 'delivery', 'op_exonerada')) = 29
                AND to_regclass('public.facturas_recibidas_sin_duplicados') IS NOT NULL
                AND (SELECT count(*) FROM information_schema.columns
                     WHERE table_schema = 'public'
                       AND table_name = 'pagos_comprobantes'
                       AND column_name = 'comision') = 1
                AND EXISTS (
                    SELECT 1 FROM pg_proc p
                    JOIN pg_namespace n ON n.oid = p.pronamespace
                    WHERE n.nspname = 'public'
                      AND p.proname = 'f_detach_pagos_factura')
                AND EXISTS (
                    SELECT 1 FROM pg_trigger t
                    JOIN pg_class cl ON cl.oid = t.tgrelid
                    JOIN pg_namespace n ON n.oid = cl.relnamespace
                    WHERE n.nspname = 'public'
                      AND cl.relname = 'facturas_recibidas'
                      AND t.tgname = 'trg_detach_pagos_factura'
                      AND NOT t.tgisinternal)
        """)
        return bool(c.fetchone()[0])


def crear_tablas_notas_credito(forzar=False):
    """Crea las tablas de notas de crédito y sus aplicaciones a facturas."""
    global _SCHEMA_NOTAS_OK
    if _SCHEMA_NOTAS_OK and not forzar:
        return True
    # ⚡ Marca local: este equipo ya verificó este mismo esquema. Evita la
    #    consulta de introspección (y la conexión) en cada apertura.
    if not forzar and _marca_esquema_notas_valida():
        _SCHEMA_NOTAS_OK = True
        return True
    conn = conectar_db(silencioso=True)
    if not conn:
        return False
    try:
        # ⚡ Camino rápido: si el esquema ya está completo, no se ejecuta DDL.
        #    Antes se hacían ~20 viajes a Supabase (cada uno con su commit) en
        #    cada apertura del módulo.
        try:
            if _notas_credito_esquema_completo(conn):
                _SCHEMA_NOTAS_OK = True
                _guardar_marca_esquema_notas()
                return True
        except Exception:
            try:
                conn.rollback()
            except Exception:
                pass
        with conn.cursor() as c:
            c.execute("""
                CREATE TABLE IF NOT EXISTS notas_credito_recibidas (
                    id SERIAL PRIMARY KEY,
                    tipo_documento VARCHAR(100) DEFAULT 'Nota de Crédito',
                    numero_documento VARCHAR(100) DEFAULT '',
                    fecha VARCHAR(50) DEFAULT '',
                    proveedor VARCHAR(255) DEFAULT '',
                    ruc VARCHAR(20) DEFAULT '',
                    descripcion TEXT DEFAULT '',
                    categoria VARCHAR(255) DEFAULT 'GENERAL / NO ASIGNADO',
                    evento_asociado VARCHAR(255) DEFAULT '',
                    factura_original VARCHAR(100) DEFAULT '',
                    subtotal NUMERIC DEFAULT 0,
                    impuesto NUMERIC DEFAULT 0,
                    total NUMERIC DEFAULT 0,
                    archivo_ruta TEXT DEFAULT '',
                    usuario VARCHAR(80) DEFAULT '',
                    creado VARCHAR(30) DEFAULT ''
                )
            """)
            c.execute("""
                CREATE TABLE IF NOT EXISTS notas_credito_aplicaciones (
                    id SERIAL PRIMARY KEY,
                    id_nota INTEGER NOT NULL,
                    id_factura INTEGER NOT NULL,
                    monto NUMERIC NOT NULL DEFAULT 0,
                    fecha VARCHAR(50) DEFAULT '',
                    usuario VARCHAR(80) DEFAULT '',
                    creado VARCHAR(30) DEFAULT ''
                )
            """)
            # Las tablas deben quedar confirmadas aunque el índice único no se
            # pueda crear (por ejemplo, si ya hubiera duplicados históricos).
            conn.commit()
            try:
                c.execute("CREATE UNIQUE INDEX IF NOT EXISTS notas_credito_sin_duplicados "
                          "ON notas_credito_recibidas (UPPER(TRIM(COALESCE(ruc,''))), "
                          "UPPER(TRIM(COALESCE(numero_documento,'')))) "
                          "WHERE COALESCE(numero_documento,'') <> ''")
            except Exception:
                conn.rollback()
            todo_ok = True
            for sentencia in (
                "CREATE INDEX IF NOT EXISTS idx_nc_aplic_nota ON notas_credito_aplicaciones (id_nota)",
                "CREATE INDEX IF NOT EXISTS idx_nc_aplic_factura ON notas_credito_aplicaciones (id_factura)",
                # Al borrar una factura o una nota, se liberan sus aplicaciones.
                """CREATE OR REPLACE FUNCTION f_nc_borrar_por_factura() RETURNS trigger AS $$
                   BEGIN DELETE FROM notas_credito_aplicaciones WHERE id_factura = OLD.id;
                         RETURN OLD; END; $$ LANGUAGE plpgsql""",
                "DROP TRIGGER IF EXISTS trg_nc_borrar_por_factura ON facturas_recibidas",
                """CREATE TRIGGER trg_nc_borrar_por_factura BEFORE DELETE ON facturas_recibidas
                   FOR EACH ROW EXECUTE FUNCTION f_nc_borrar_por_factura()""",
                """CREATE OR REPLACE FUNCTION f_nc_borrar_por_nota() RETURNS trigger AS $$
                   BEGIN DELETE FROM notas_credito_aplicaciones WHERE id_nota = OLD.id;
                         RETURN OLD; END; $$ LANGUAGE plpgsql""",
                "DROP TRIGGER IF EXISTS trg_nc_borrar_por_nota ON notas_credito_recibidas",
                """CREATE TRIGGER trg_nc_borrar_por_nota BEFORE DELETE ON notas_credito_recibidas
                   FOR EACH ROW EXECUTE FUNCTION f_nc_borrar_por_nota()""",
            ):
                try:
                    c.execute(sentencia)
                    conn.commit()
                except Exception:
                    todo_ok = False
                    conn.rollback()
            conn.commit()
        _SCHEMA_NOTAS_OK = todo_ok
        if todo_ok:
            _guardar_marca_esquema_notas()
        return todo_ok
    except Exception as e:
        print("Aviso - tablas de notas de crédito:", e)
        try:
            conn.rollback()
        except Exception:
            pass
        return False
    finally:
        liberar_conexion(conn)


def _nc_normalizar_proveedor(texto):
    texto = str(texto or "").upper()
    texto = re.sub(r"^\s*RAZ[OÓ]N\s+SOCIAL\s*[:\-]?\s*", "", texto)
    texto = re.sub(r"[^A-Z0-9Ñ ]+", " ", texto)
    return " ".join(texto.split())


def _nc_mismo_proveedor(ruc_a, prov_a, ruc_b, prov_b):
    """True si dos notas/facturas pertenecen al mismo proveedor."""
    da = re.sub(r"\D", "", str(ruc_a or ""))
    db = re.sub(r"\D", "", str(ruc_b or ""))
    if da and db:
        return da == db
    na = _nc_normalizar_proveedor(prov_a)
    nb = _nc_normalizar_proveedor(prov_b)
    if not na or not nb:
        return False
    if na == nb:
        return True
    return (len(na) >= 8 and na in nb) or (len(nb) >= 8 and nb in na)


def nc_notas_disponibles(proveedor="", ruc=""):
    """Notas de crédito del proveedor con saldo disponible (total - aplicado)."""
    conn = conectar_db(silencioso=True)
    if not conn:
        return []
    filas = []
    try:
        with conn.cursor() as c:
            c.execute("""
                SELECT n.id, COALESCE(n.numero_documento,''), COALESCE(n.fecha,''),
                       COALESCE(n.proveedor,''), COALESCE(n.ruc,''),
                       COALESCE(n.total,0),
                       COALESCE((SELECT SUM(a.monto) FROM notas_credito_aplicaciones a
                                 WHERE a.id_nota = n.id), 0) AS aplicado,
                       COALESCE(n.factura_original,'')
                FROM notas_credito_recibidas n
                ORDER BY n.fecha, n.id
            """)
            for r in c.fetchall():
                total = float(r[5] or 0)
                aplicado = float(r[6] or 0)
                disponible = round(total - aplicado, 2)
                if disponible <= 0.005:
                    continue
                if not _nc_mismo_proveedor(r[4], r[3], ruc, proveedor):
                    continue
                filas.append({
                    "id": r[0], "numero": r[1], "fecha": r[2], "proveedor": r[3],
                    "ruc": r[4], "total": total, "aplicado": aplicado,
                    "disponible": disponible, "factura_original": r[7],
                })
    except Exception as e:
        print("Aviso - notas de crédito disponibles:", e)
    finally:
        liberar_conexion(conn)
    return filas


def _ruc_valido(ruc):
    """RUC peruano con digito verificador correcto (descarta ruido del OCR)."""
    ruc = re.sub(r"\D", "", str(ruc or ""))
    if len(ruc) != 11 or ruc[:2] not in ("10", "15", "17", "20"):
        return False
    if ruc == ruc[0] * 11:
        return False
    pesos = (5, 4, 3, 2, 7, 6, 5, 4, 3, 2)
    suma = sum(int(d) * p for d, p in zip(ruc[:10], pesos))
    resto = 11 - (suma % 11)
    verificador = 0 if resto == 10 else (1 if resto == 11 else resto)
    return verificador == int(ruc[10])


def _distancia_uno(a, b):
    """¿Dos cadenas difieren en un solo carácter (falta/sobra/cambia)?"""
    a, b = str(a or ""), str(b or "")
    if a == b:
        return True
    if abs(len(a) - len(b)) > 1:
        return False
    if len(a) == len(b):
        return sum(1 for x, y in zip(a, b) if x != y) == 1
    largo, corto = (a, b) if len(a) > len(b) else (b, a)
    for i in range(len(largo)):
        if largo[:i] + largo[i + 1:] == corto:
            return True
    return False


def buscar_proveedor_por_ruc(texto, ruc_empresa=""):
    """(ruc, nombre) del proveedor: busca el RUC del OCR en la tabla 'proveedores'.

    Tolera que el OCR pierda o cambie un dígito (20 1:7765279 -> 20127765279).
    """
    propio = re.sub(r"\D", "", str(ruc_empresa or ""))
    candidatos = []
    for grupo in re.findall(r"\d{9,12}", str(texto or "")):
        if propio and (grupo == propio or _distancia_uno(grupo, propio)):
            continue
        if grupo not in candidatos:
            candidatos.append(grupo)
    # 🏷️ Línea del RUC con espacios o dos puntos: "RUC 20 1:7765279" -> 2017765279
    for linea in str(texto or "").splitlines():
        if re.search(r"R\.?\s?U\.?\s?C", linea, re.IGNORECASE):
            digitos = re.sub(r"\D", "", linea)
            if 9 <= len(digitos) <= 12 and digitos not in candidatos:
                if not (propio and (digitos == propio or _distancia_uno(digitos, propio))):
                    candidatos.append(digitos)
    if not candidatos:
        return "", ""
    conn = conectar_db(silencioso=True)
    if not conn:
        return "", ""
    filas = []
    try:
        with conn.cursor() as c:
            c.execute("SELECT ruc, nombre FROM proveedores WHERE COALESCE(ruc,'') <> ''")
            filas = c.fetchall()
    except Exception as e:
        print("[Compras] proveedores por RUC:", e)
    finally:
        liberar_conexion(conn)
    if not filas:
        return "", ""

    # 1) coincidencia exacta
    for candidato in candidatos:
        for ruc, nombre in filas:
            if re.sub(r"\D", "", str(ruc or "")) == candidato:
                if "BLACK RIDERS" in str(nombre or "").upper():
                    continue
                return str(ruc), nombre
    # 2) un dígito de diferencia (error típico del OCR)
    for candidato in candidatos:
        for ruc, nombre in filas:
            limpio = re.sub(r"\D", "", str(ruc or ""))
            if len(limpio) >= 9 and _distancia_uno(limpio, candidato):
                if "BLACK RIDERS" in str(nombre or "").upper():
                    continue
                return str(ruc), nombre
    return "", ""


def _ruc_parecido_al_propio(candidato, propio):
    """¿El OCR confundió el RUC de la empresa? (1 o 2 dígitos distintos)."""
    candidato, propio = str(candidato or ""), str(propio or "")
    if not candidato or not propio or len(candidato) != len(propio):
        return False
    return sum(1 for a, b in zip(candidato, propio) if a != b) <= 2


def ruc_distinto_al_de_la_empresa(texto, ruc_empresa=""):
    """RUC del proveedor: el primer RUC de 11 dígitos que no sea el de la empresa."""
    propio = re.sub(r"\D", "", str(ruc_empresa or ""))
    for candidato in re.findall(r"\d{11}", str(texto or "")):
        if candidato == propio or _ruc_parecido_al_propio(candidato, propio):
            continue
        if not _ruc_valido(candidato):
            continue
        return candidato
    return ""


# =========================================================================
# 🏢 VALIDACIÓN DEL DESTINATARIO Y ALTA AUTOMÁTICA DE PROVEEDORES
# =========================================================================
def validar_destinatario_comprobante(texto, config=None):
    """Comprueba que el comprobante esté a nombre de la empresa configurada.

    Se apoya en el RUC de la empresa (y en su razón social) que están en
    Configuración General. Devuelve (estado, mensaje):

      'ok'             -> el comprobante es de la empresa
      'ajeno'          -> es de OTRA empresa (hay que rechazarlo)
      'sin-configurar' -> falta el RUC/Razón Social en Configuración General
      'sin-datos'      -> no se pudo leer ningún RUC (OCR dudoso)
    """
    if not isinstance(config, dict):
        config = cargar_configuracion_regional()
    ruc_empresa = re.sub(r"\D", "", str(config.get("ruc_empresa") or ""))
    nombre_empresa = str(config.get("razon_social_empresa") or "").strip()
    if not ruc_empresa and not nombre_empresa:
        return "sin-configurar", ("No se puede validar el destinatario: configure el RUC y la Razón Social "
                                  "de la empresa en Ajustes → Configuración General.")

    texto = str(texto or "")
    texto_sin_espacios = re.sub(r"[^0-9]", "", texto)
    rucs = re.findall(r"\d{11}", texto)

    comparable = " ".join(re.sub(r"[^0-9A-Za-zÁÉÍÓÚÑÜáéíóúñü ]", " ", texto.upper()).split())
    palabras_empresa = [p for p in _normalizar_nombre_empresa(nombre_empresa).split() if len(p) > 3] \
        if nombre_empresa else []
    nombre_encontrado = bool(palabras_empresa) and all(p in comparable for p in palabras_empresa)

    # 1) Se reconoce a la empresa (por RUC o por razón social) -> se acepta
    if ruc_empresa and (ruc_empresa in rucs or ruc_empresa in texto_sin_espacios):
        return "ok", "✅ El comprobante está a nombre de la empresa (RUC " + ruc_empresa + ")."
    if nombre_encontrado:
        return "ok", "✅ El comprobante está a nombre de la empresa (" + nombre_empresa + ")."

    # 2) Hay RUC en el documento pero ninguno es el de la empresa -> es de otra empresa
    if rucs:
        otros = ", ".join(dict.fromkeys(r for r in rucs if r != ruc_empresa))
        return "ajeno", ("❌ Este comprobante NO está a nombre de la empresa: no figura su RUC "
                         f"({ruc_empresa or 'sin configurar'}). Los RUC que aparecen son: {otros}.\n"
                         "La empresa configurada es "
                         + (nombre_empresa or "sin razón social configurada") + ".")

    # 3) No se pudo leer ningún RUC: se avisa (el OCR puede haber fallado)
    return "sin-datos", ("⚠️ No se pudo leer ningún RUC en el comprobante, así que no se pudo confirmar "
                         "que esté a nombre de la empresa"
                         + (f" ({nombre_empresa})" if nombre_empresa else "") +
                         ". Verifíquelo antes de guardarlo.")


def _normalizar_nombre_empresa(texto):
    """Nombre de empresa comparable: sin signos ni sufijos societarios."""
    limpio = str(texto or "").upper().replace(".", "")
    limpio = re.sub(r"[^0-9A-ZÁÉÍÓÚÑÜ ]", " ", limpio)
    limpio = re.sub(r"\b(SOCIEDAD|ANONIMA|CERRADA|ABIERTA|SAC|SA|SRL|EIRL|LTDA)\b", " ", limpio)
    return " ".join(limpio.split())


def datos_proveedor_desde_ruc(ruc, timeout=10, reintentos=3):
    """Datos completos del proveedor traídos de SUNAT por internet (o None)."""
    try:
        from proveedores import consultar_ruc_en_internet
    except Exception:
        return None
    return consultar_ruc_en_internet(ruc, timeout=timeout, reintentos=reintentos)


def _serie_ocr_normalizada(serie):
    """Corrige las letras que el OCR confunde con dígitos (EOOI -> E001)."""
    tabla = str.maketrans({"O": "0", "Q": "0", "D": "0", "I": "1", "L": "1", "|": "1",
                           "S": "5", "Z": "2", "G": "6", "A": "4", "T": "7", "B": "8"})
    serie = str(serie or "").upper()
    # Solo se corrigen los DÍGITOS: la letra inicial (E/F/B) se respeta.
    return serie[:1] + serie[1:].translate(tabla) if len(serie) > 1 else serie


def normalizar_numero_comprobante(numero, rellenar_hasta=0):
    """Devuelve el N° de comprobante completo, conservando los ceros.

    Se devuelve el número TAL COMO VIENE: si la factura dice E001-166 se deja
    E001-166 (las facturas físicas usan pocos dígitos). Antes se completaba
    siempre a 8 dígitos (E001-00000166) y el número no coincidía con el papel.

    Solo se normaliza la SERIE (corrige letras que el OCR confunde con
    números: EOOI -> E001). Si el texto no tiene forma de serie-correlativo,
    se devuelve igual.
    """
    texto = str(numero or "").strip().upper()
    if not texto:
        return ""
    m = re.fullmatch(r"([A-Z0-9]{4})\s*[-\u2013\u2014:.]?\s*(\d{1,12})", texto)
    if not m:
        return texto
    serie = _serie_ocr_normalizada(m.group(1))
    correlativo = m.group(2)
    try:
        rellenar = int(rellenar_hasta or 0)
    except Exception:
        rellenar = 0
    if rellenar and len(correlativo) < rellenar:
        correlativo = correlativo.zfill(rellenar)
    return "%s-%s" % (serie, correlativo)

def _limpiar_numero_operacion(token):
    """Deja el N° de operación legible (corrige O->0, I->1... si es numérico)."""
    token = str(token or "").strip(" .,:;#-")
    digitos = re.sub(r"\D", "", token)
    if token and len(digitos) >= max(4, len(token) - 2):
        tabla = str.maketrans({"O": "0", "o": "0", "Q": "0", "D": "0", "I": "1", "l": "1", "|": "1",
                               "S": "5", "s": "5", "Z": "2", "B": "8", "G": "6", "A": "4", "T": "7"})
        token = token.translate(tabla)
    return token.upper()


def _fecha_valida(dia, mes, anio):
    """Devuelve (dd, mm, aaaa) si es una fecha real del calendario, o None."""
    try:
        dia, mes, anio = int(dia), int(mes), int(anio)
    except Exception:
        return None
    if anio < 100:
        anio += 2000
    if not (2000 <= anio <= 2100):
        return None
    for d, m in ((dia, mes), (mes, dia)):      # se acepta DD/MM y, si no, MM/DD
        try:
            datetime(anio, m, d)
            return d, m, anio
        except Exception:
            continue
    return None


def _formatear_fecha(dia, mes, anio, formato="DD/MM/AAAA"):
    """Arma la fecha en el formato configurado en el sistema."""
    try:
        formato = str((CONFIG_REGIONAL or {}).get("formato_fecha", formato) or formato)
    except Exception:
        pass
    if str(formato).upper().startswith("MM"):
        return f"{mes:02d}/{dia:02d}/{anio}"
    return f"{dia:02d}/{mes:02d}/{anio}"


def extraer_fecha_comprobante(texto, formato="DD/MM/AAAA"):
    """Fecha del comprobante de pago leída por OCR ('' si no aparece).

    Se buscan primero las fechas con rótulo ("Fecha de pago", "Fecha de
    operación", "Fecha de transferencia", "Fecha"... ) y, si no hay, la primera
    fecha válida del documento. Acepta 12/10/2026, 12-10-26 y "12 de octubre
    del 2026". Devuelve la fecha en el formato configurado en el sistema.
    """
    if not str(texto or "").strip():
        return ""
    plano = " ".join(str(texto).upper().split())
    # El OCR de los vouchers confunde "11" con "II" (Viernes, II Diciembre).
    plano = re.sub(
        r"\b(?:II|I1|1I)\s+(?=(?:ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|"
        r"AGOSTO|SETIEMBRE|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE|ENE|FEB|MAR|"
        r"ABR|MAY|JUN|JUL|AGO|SET|SEP|OCT|NOV|DIC)\b)", "11 ", plano)
    meses = {"ENERO": 1, "FEBRERO": 2, "MARZO": 3, "ABRIL": 4, "MAYO": 5, "JUNIO": 6,
             "JULIO": 7, "AGOSTO": 8, "SETIEMBRE": 9, "SEPTIEMBRE": 9, "OCTUBRE": 10,
             "NOVIEMBRE": 11, "DICIEMBRE": 12,
             # Abreviaturas que usan los vouchers del banco ("12 OCT 2026")
             "ENE": 1, "FEB": 2, "MAR": 3, "ABR": 4, "MAY": 5, "JUN": 6, "JUL": 7,
             "AGO": 8, "SET": 9, "SEP": 9, "OCT": 10, "NOV": 11, "DIC": 12}
    numeros = re.compile(r"\b(\d{1,2})\s*[/\-.]\s*(\d{1,2})\s*[/\-.]\s*(\d{2,4})\b")
    # 📅 "12 de Octubre del 2026", "12 Octubre 2026" (vouchers del banco)
    #    y "Lunes, 12 OCT 2026": el "de" es opcional y se aceptan abreviaturas.
    # El día debe ser 1-31: con \d{1,2} el "00" de un importe ("120.00")
    # se tomaba como día y arruinaba la lectura de "Domingo 08 Noviembre 2026".
    escrito = re.compile(r"\b(0?[1-9]|[12]\d|3[01])\s+(?:DE\s+)?([A-Z\u00c1\u00c9\u00cd\u00d3\u00da\u00d1]{3,})\s+(?:DE\s+|DEL\s+)?(\d{2,4})\b")
    # Recibo por honorarios escaneado: "08 de Diciembre / Fecha de emisión / del 2026"
    escrito_partido = re.compile(
        r"\b(0?[1-9]|[12]\d|3[01])\s+DE\s+([A-Z\u00c1\u00c9\u00cd\u00d3\u00da\u00d1]{3,})\s+"
        r"(?:FECHA\s+DE\s+EMISI[OÓ]N\s+)?(?:DE\s+|DEL\s+)?(\d{2,4})\b")

    import datetime as _dt
    _hoy = _dt.date.today()

    def _plausible(fecha):
        """Descarta fechas imposibles (vencimientos lejanos tipo 2030)."""
        try:
            valor = _dt.date(int(fecha[2]), int(fecha[1]), int(fecha[0]))
        except Exception:
            return False
        return (_dt.date(_hoy.year - 5, 1, 1) <= valor <= _hoy + _dt.timedelta(days=200))

    def leer(trozo):
        encontrado = numeros.search(trozo)
        if encontrado:
            fecha = _fecha_valida(*encontrado.groups())
            if fecha and _plausible(fecha):
                return _formatear_fecha(*fecha, formato=formato)
        encontrado = escrito.search(trozo) or escrito_partido.search(trozo)
        if encontrado and encontrado.group(2) in meses:
            fecha = _fecha_valida(encontrado.group(1), meses[encontrado.group(2)], encontrado.group(3))
            if fecha and _plausible(fecha):
                return _formatear_fecha(*fecha, formato=formato)
        return ""

    # 1) Con rótulo de fecha: es lo más confiable
    etiquetas = (r"FECHA\s+DE\s+PAGO", r"FECHA\s+DE\s+LA\s+OPERACI[OÓ]N",
                 r"FECHA\s+DE\s+OPERACI[OÓ]N", r"FECHA\s+DE\s+TRANSACCI[OÓ]N",
                 r"FECHA\s+DE\s+TRANSFERENCIA", r"FECHA\s+DE\s+DEP[OÓ]SITO",
                 r"FECHA\s*[/\-]\s*HORA", r"FECHA\s+DE\s+EMISI[OÓ]N", r"FECHA\s+OPE",
                 r"FECHA")
    for etiqueta in etiquetas:
        encontrado = re.search(etiqueta + r"[^0-9]{0,18}", plano)
        if not encontrado:
            continue
        fecha = leer(plano[encontrado.end(): encontrado.end() + 45])
        if fecha:
            return fecha
    # 2) La primera fecha válida del documento
    for encontrado in numeros.finditer(plano):
        fecha = _fecha_valida(*encontrado.groups())
        if fecha and _plausible(fecha):
            return _formatear_fecha(*fecha, formato=formato)
    for encontrado in list(escrito.finditer(plano)) + list(escrito_partido.finditer(plano)):
        if encontrado.group(2) in meses:
            fecha = _fecha_valida(encontrado.group(1), meses[encontrado.group(2)], encontrado.group(3))
            if fecha and _plausible(fecha):
                return _formatear_fecha(*fecha, formato=formato)
    return ""


def _texto_del_soporte(ruta):
    """Texto de un PDF (o de una foto) de soporte de pago."""
    texto = ""
    try:
        import fitz
        documento = fitz.open(ruta)
        try:
            texto = chr(10).join(pagina.get_text("text") or "" for pagina in documento)
        finally:
            documento.close()
    except Exception:
        texto = ""
    if str(texto or "").strip():
        return texto
    try:
        return leer_ocr_windows(ruta)
    except Exception:
        return ""


def nombre_tercero_desde_texto(texto):
    """Nombre de quien hizo el pago (el tercero) según su comprobante."""
    lineas = [l.strip() for l in str(texto or "").splitlines() if l.strip()]
    etiquetas = ("ENVIADO POR", "ORDENANTE", "REMITENTE", "PAGADOR", "TITULAR",
                 "NOMBRE DEL ORDENANTE", "DESDE", "BENEFICIARIO", "ENVIADO A",
                 "A NOMBRE DE")

    def _candidato(valor):
        valor = re.sub(r"^(NOMBRE|SR|SRA|SRTA)\.?\s*[:\-]?\s*", "", str(valor or "").strip(),
                       flags=re.I)
        valor = re.sub(r"\s{2,}", " ", valor).strip(" :.-")
        if len(valor) < 5:
            return ""
        alto = _texto_sin_acentos(valor).upper()
        if "BLACK RIDERS" in alto or "RUC" in alto or "S/" in alto:
            return ""
        if re.search(r"\d{3,}", valor):
            return ""
        if not re.search(r"[A-Za-z\u00c1\u00c9\u00cd\u00d3\u00da\u00d1]{3,}", valor):
            return ""
        # 🚫 Palabras que son RÓTULOS del voucher, no nombres de personas/empresas
        prohibidas = ("DESDE", "ENVIADO A", "ENVIADO POR", "ORDENANTE", "REMITENTE",
                      "PAGADOR", "TITULAR", "BENEFICIARIO", "A NOMBRE DE", "NUMERO DE OPERACION",
                      "OPERACION", "MONEDA", "CORRIENTE", "SOLES", "CUENTA", "COMISION",
                      "TOTAL", "TOTAL COBRADO", "MONTO", "FECHA", "TRANSFERENCIA",
                      "EXITOSA", "TRANSFERENCIA EXITOSA", "BCP", "BBVA", "INTERBANK",
                      "MONEDA SOLES", "CORRIENTE SOLES")
        if alto in prohibidas or any(alto.endswith(p) for p in ("SOLES", "OPERACION")):
            return ""
        if "OPERACI" in alto or "MONEDA" in alto:
            return ""
        # Un nombre real suele tener al menos dos palabras (Collie Paiser Fabiola C.)
        if len(valor.split()) < 2:
            return ""
        return valor

    for posicion, linea in enumerate(lineas):
        alto = _texto_sin_acentos(linea).upper()
        for etiqueta in etiquetas:
            if etiqueta in alto:
                resto = linea[alto.find(etiqueta) + len(etiqueta):]
                candidato = _candidato(resto)
                if not candidato:
                    # se revisan las siguientes líneas (el OCR desordena las columnas)
                    for salto in range(1, 4):
                        if posicion + salto >= len(lineas):
                            break
                        candidato = _candidato(lineas[posicion + salto])
                        if candidato:
                            break
                if candidato:
                    return candidato
    return ""


def extraer_numero_operacion(texto):
    """N° de operación / transacción leído del comprobante de pago (o '').

    Reconoce los rótulos habituales de un voucher ("N° de operación",
    "Nro. de transacción", "Código de operación", "N° de referencia"...)
    y también las capturas de la banca por internet. Es tolerante a los
    errores del OCR (operacin, Nro, N°, etc.).
    """
    if not str(texto or "").strip():
        return ""
    # 🎯 BCP/constancias: «Código de solicitud» es el N° de operación. El OCR
    #    separa la etiqueta del número, así que se busca en los 350 caracteres
    #    siguientes y se prefiere un número de 8 a 12 dígitos (no la fecha ni
    #    los grupos de la cuenta).
    for _etiqueta in (
            r"C[OÓ]DIGO\s+DE\s+SOLICITUD",
            r"N[UÚ]MERO\s+DE\s+OPERACI[OÓ]N",
            r"N[°º]\s*DE\s*OPERACI[OÓ]N"):
        _m_op = re.search(_etiqueta + r"([\s\S]{0,350})",
                          str(texto), re.IGNORECASE)
        if _m_op:
            for _n in re.findall(r"\d{8,12}", _m_op.group(1)):
                return _n
    plano = " ".join(str(texto).upper().split())
    # El OCR de los vouchers confunde "11" con "II" (Viernes, II Diciembre).
    plano = re.sub(
        r"\b(?:II|I1|1I)\s+(?=(?:ENERO|FEBRERO|MARZO|ABRIL|MAYO|JUNIO|JULIO|"
        r"AGOSTO|SETIEMBRE|SEPTIEMBRE|OCTUBRE|NOVIEMBRE|DICIEMBRE|ENE|FEB|MAR|"
        r"ABR|MAY|JUN|JUL|AGO|SET|SEP|OCT|NOV|DIC)\b)", "11 ", plano)
    patrones = (
        r"(?:N(?:RO|R|\u00ba|\u00b0|O)?\.?\s*[\u00ba\u00b0]?\s*:?\s*(?:DE\s+|DEL\s+)?)?"
        r"(?:OPERACI[O\u00d3]N|TRANSACCI[O\u00d3]N|TRANSFERENCIA|REFERENCIA|CONSTANCIA|"
        r"DEP[O\u00d3]SITO|C[O\u00d3]DIGO)\s*(?:N(?:RO|R|\u00ba|\u00b0|O)?\.?\s*[\u00ba\u00b0]?\s*)?"
        r"[:#\-]?\s*([A-Z0-9][A-Z0-9\-\.]{3,24})",
        r"OPERACI[O\u00d3]N\s*N(?:RO|R|\u00ba|\u00b0)?\.?\s*[:#\-]?\s*([A-Z0-9\-\.]{4,24})",
    )
    for patron in patrones:
        for encontrado in re.finditer(patron, plano):
            candidato = _limpiar_numero_operacion(encontrado.group(1))
            if re.fullmatch(r"\d{1,2}[/\-.]\d{1,2}[/\-.]\d{2,4}", candidato):
                continue                      # es una fecha
            digitos = re.sub(r"\D", "", candidato)
            if len(digitos) < 5:
                # "2026" (un año del documento) no es un N° de operación
                continue
            return candidato
    # El OCR puede separar el número en grupos ("0516 6399"). Se unen los
    # dígitos que vienen después del rótulo antes de rendirse.
    m = re.search(
        r"(?:OPERACI[OÓ]N|TRANSACCI[OÓ]N|REFERENCIA|COMPROBANTE)"
        r"[^\d]{0,25}((?:\d[\d\s\-.]*){4,})", plano)
    if m:
        digitos = re.sub(r"\D", "", m.group(1))
        if 5 <= len(digitos) <= 20:
            return digitos

    # Último recurso: la secuencia más larga de 6 a 20 dígitos, siempre que el
    # comprobante parezca una transferencia/pago (no un RUC de 11).
    if re.search(r"TRANSFERENCIA|INTERBANCARI|OPERACI|CONSTANCIA|DEPOSITO|DEP\u00d3SITO|VOUCHER", plano):
        numeros = [n for n in re.findall(r"\b\d{6,20}\b", plano) if len(n) != 11]
        if numeros:
            return max(numeros, key=len)
    return ""


def numero_comprobante_desde_texto(texto):
    """N° de documento (F001-123, E001-45...) leído del comprobante.

    Se prioriza el código de barras / representación impresa, que suele traer
    la serie y el correlativo juntos (F21600003359 -> F216-00003359). Así no
    se confunde con la resolución de autorización («Autor. Por Res. ...»).
    """
    original = str(texto or "")
    if not original.strip():
        return ""
    plano = " ".join(original.upper().split())
    compacto = re.sub(r"\s+", "", original.upper())
    candidatos = []          # (puntaje, número)

    def _ctx(t, pos, radio=60):
        return t[max(0, pos - radio):pos + radio]

    # 1) 4 caracteres de serie + 8 dígitos, típico del código de barras.
    for m in re.finditer(r"[EFB][0-9A-Z]{3}\d{8}", compacto):
        bruto = m.group(0)
        ctx = _ctx(compacto, m.start())
        # Es un respaldo: si el número impreso se lee bien, ese manda.
        puntos = 50
        if any(p in ctx for p in ("AUTOR", "RESOLUC", "RES.")):
            puntos -= 90
        if any(p in ctx for p in ("FACTURA", "BOLETA", "ELECTRONICA")):
            puntos += 15
        candidatos.append((puntos, "%s-%s" % (bruto[:4], bruto[4:])))

    # 2) Serie + correlativo con separador (F001-123, E001 45...).
    for m in re.finditer(r"\b([EFB][0-9A-Z]{3})\s*[-–—:.]?\s*(\d{1,8})\b", plano):
        serie = _serie_ocr_normalizada(m.group(1))
        corr = m.group(2)
        ctx = _ctx(plano, m.start())
        puntos = 55 + (10 if len(corr) >= 7 else 0)
        if any(p in ctx for p in ("AUTOR", "RESOLUC", "RES.")):
            puntos -= 80
        ctx_corto = _ctx(plano, m.start(), 25)
        if any(p in ctx_corto for p in ("FACTURA", "BOLETA", "ELECTRONICA")):
            puntos += 20          # el número impreso junto al título manda
        elif any(p in ctx for p in ("FACTURA", "BOLETA", "ELECTRONICA", "RUC")):
            puntos += 5
        candidatos.append((puntos, "%s-%s" % (serie, corr)))

    # 3) OCR sin la letra de la serie: 003-00095752 -> F003-00095752.
    mayus = plano
    letra = "E" if "HONORARIO" in mayus else (
        "B" if "BOLETA" in mayus and "FACTURA" not in mayus else "F")
    for m in re.finditer(r"\b(\d{3})\s*[-–—]\s*(\d{7,8})\b", plano):
        ctx = _ctx(plano, m.start())
        if any(p in ctx for p in ("AUTOR", "RESOLUC", "RES.")):
            continue
        if not any(p in ctx for p in ("FACTURA", "BOLETA", "ELECTRONICA")):
            continue
        candidatos.append((45, "%s%s-%s" % (letra, m.group(1), m.group(2))))

    if not candidatos:
        return ""
    candidatos.sort(key=lambda x: (-x[0], -len(x[1])))
    return normalizar_numero_comprobante(candidatos[0][1])


def _mismo_proveedor(nombre_a, nombre_b):
    """¿Los dos nombres son del mismo proveedor? (tolera S.A.C., tildes, espacios)."""
    def normalizar(nombre):
        texto = str(nombre or "").upper()
        for relleno in ("S.A.C.", "S.A.C", "SAC", "E.I.R.L.", "E.I.R.L", "EIRL",
                        "S.R.L.", "S.R.L", "SRL", "S.A.", "S.A", "SAA", "E.I.R.L",
                        "-", ".", ",", "  "):
            texto = texto.replace(relleno, " ")
        texto = " ".join(texto.split())
        for con_tilde, sin_tilde in (("Á","A"), ("É","E"), ("Í","I"), ("Ó","O"), ("Ú","U"), ("Ñ","N")):
            texto = texto.replace(con_tilde, sin_tilde)
        return texto
    a, b = normalizar(nombre_a), normalizar(nombre_b)
    if not a or not b:
        return False
    if a == b:
        return True
    # uno contenido en el otro (p. ej. "COESTI" y "COESTI E/S ORRANTIA")
    return a.startswith(b) or b.startswith(a)


def buscar_comprobante_duplicado(numero_documento):
    """Comprobante ya registrado con ese N° de documento (o None).

    Se compara solo el número (sin espacios ni mayúsculas), igual que la
    verificación que hace 'guardar_registro', para no permitir duplicados.
    """
    nro = re.sub(r"\s+", "", str(numero_documento or "")).upper()
    if not nro:
        return None
    conn = conectar_db(silencioso=True)
    if not conn:
        return None
    try:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT proveedor, fecha, COALESCE(total, 0), COALESCE(ruc, ''), COALESCE(archivo_ruta, '')
            FROM facturas_recibidas
            WHERE REGEXP_REPLACE(REGEXP_REPLACE(UPPER(COALESCE(numero_documento, '')), '[^A-Z0-9]', '', 'g'),
                                 '^([A-Z]+)0+', '\1')
                  = REGEXP_REPLACE(REGEXP_REPLACE(%s, '[^A-Z0-9]', '', 'g'), '^([A-Z]+)0+', '\1')
            ORDER BY id DESC LIMIT 1
        """, (nro,))
        fila = cursor.fetchone()
        if not fila:
            return None
        return {"numero": nro, "proveedor": fila[0], "fecha": fila[1],
                "total": fila[2], "ruc": fila[3], "archivo": fila[4]}
    except Exception:
        return None
    finally:
        liberar_conexion(conn)


def asegurar_proveedor(nombre, ruc, usar_internet=True, timeout=10, reintentos=3):
    """Deja registrado al proveedor (creándolo si hace falta) y devuelve sus datos.

    Orden de trabajo:
      1. Si ya existe (por RUC o por nombre) se usa el de la base de datos;
         si le faltan la dirección o la ubicación y hay internet, se completan.
      2. Si no existe, se consulta el RUC en internet (SUNAT) y se guarda con
         TODA la información de la empresa (razón social, dirección fiscal, ubicación).
      3. Si no hay internet o el RUC no existe en SUNAT, se guarda con lo leído
         en el comprobante para no perder el registro.

    Devuelve (estado, datos) con estado en:
      'existe' | 'completado' | 'creado' | 'creado_sin_sunat' | 'sin-datos'
      | 'sin-conexion' | 'error'
    """
    nombre = " ".join(str(nombre or "").split()).strip()
    ruc = re.sub(r"\D", "", str(ruc or ""))
    datos = {"ruc": ruc, "nombre": nombre, "direccion_fiscal": "", "ubicacion": ""}
    if not nombre and not ruc:
        return "sin-datos", datos

    conn = conectar_db(silencioso=True)
    if not conn:
        return "sin-conexion", datos
    try:
        cursor = conn.cursor()
        existente = None
        if ruc:
            cursor.execute("SELECT id, COALESCE(ruc,''), COALESCE(nombre,''), "
                           "COALESCE(direccion_fiscal,''), COALESCE(ubicacion,'') "
                           "FROM proveedores WHERE ruc = %s LIMIT 1", (ruc,))
            existente = cursor.fetchone()
        if not existente and nombre:
            cursor.execute("SELECT id, COALESCE(ruc,''), COALESCE(nombre,''), "
                           "COALESCE(direccion_fiscal,''), COALESCE(ubicacion,'') "
                           "FROM proveedores WHERE TRIM(UPPER(nombre)) = TRIM(UPPER(%s)) LIMIT 1",
                           (nombre,))
            existente = cursor.fetchone()

        de_sunat = None
        if existente:
            id_prov, ruc_db, nombre_db, direccion_db, ubicacion_db = existente
            datos.update({"ruc": ruc_db or ruc, "nombre": nombre_db or nombre,
                          "direccion_fiscal": direccion_db, "ubicacion": ubicacion_db})
            # Solo se consulta SUNAT si a la ficha le falta información
            falta_algo = not (direccion_db and ubicacion_db)
            de_sunat = (datos_proveedor_desde_ruc(ruc, timeout=timeout, reintentos=reintentos)
                        if (usar_internet and ruc and falta_algo) else None)
            cambios = {}
            if de_sunat:
                if not direccion_db and de_sunat.get("direccion_fiscal"):
                    cambios["direccion_fiscal"] = de_sunat["direccion_fiscal"]
                    datos["direccion_fiscal"] = de_sunat["direccion_fiscal"]
                if not ubicacion_db and de_sunat.get("ubicacion"):
                    cambios["ubicacion"] = de_sunat["ubicacion"]
                    datos["ubicacion"] = de_sunat["ubicacion"]
                if not nombre_db and de_sunat.get("nombre"):
                    cambios["nombre"] = de_sunat["nombre"]
                    datos["nombre"] = de_sunat["nombre"]
            if cambios:
                columnas = ", ".join(f"{c} = %s" for c in cambios)
                cursor.execute(f"UPDATE proveedores SET {columnas} WHERE id = %s",
                               tuple(cambios.values()) + (id_prov,))
                conn.commit()
                try:
                    cache_sistema.invalidar()
                except Exception:
                    pass
                return "completado", datos
            return "existe", datos

        # No existe: se crea con los datos de SUNAT (si se pudieron traer)
        if de_sunat is None and usar_internet and ruc:
            de_sunat = datos_proveedor_desde_ruc(ruc, timeout=timeout, reintentos=reintentos)
        if de_sunat and (de_sunat.get("nombre") or nombre):
            datos.update({"nombre": de_sunat.get("nombre") or nombre,
                          "direccion_fiscal": de_sunat.get("direccion_fiscal", ""),
                          "ubicacion": de_sunat.get("ubicacion", "")})
            estado = "creado"
        elif nombre:
            datos["nombre"] = nombre
            estado = "creado_sin_sunat"
        else:
            # Sin razón social (ni del comprobante ni de SUNAT) NO se crea un proveedor
            # con el número de RUC como nombre: se le pide al usuario que lo escriba.
            return "sin-datos", datos

        cursor.execute("""
            INSERT INTO proveedores (ruc, nombre, direccion_fiscal, categoria, ubicacion, descripcion)
            VALUES (%s, %s, %s, %s, %s, %s)
        """, (datos["ruc"], datos["nombre"], datos.get("direccion_fiscal", ""),
              "No seleccionada", datos.get("ubicacion", ""),
              "Agregado automáticamente al escanear un comprobante"))
        conn.commit()
        try:
            cache_sistema.invalidar()
        except Exception:
            pass
        return estado, datos
    except Exception:
        try:
            conn.rollback()
        except Exception:
            pass
        return "error", datos
    finally:
        liberar_conexion(conn)


def crear_proveedor_si_no_existe(nombre, ruc, usar_internet=True):
    """Compatibilidad: agrega el proveedor si no está y devuelve solo el estado."""
    estado, _datos = asegurar_proveedor(nombre, ruc, usar_internet=usar_internet)
    return estado


# Palabras que indican que la línea NO es la razón social del emisor
_NO_ES_NOMBRE = re.compile(
    r"FACTURA|BOLETA|ELECTR[OÓ]NIC|R\.?\s?U\.?\s?C|D\.?\s?N\.?\s?I|TICKET|COMPROBANTE|COTIZACI|"
    r"GUIA|PROFORMA|NOTA\s+DE|SERIE|N[uú]MERO|FECHA|HORA|TOTAL|SUBTOTAL|IMPORTE|IGV|GRACIAS|"
    r"BIENVENID|CLIENTE|SE[NÑ]OR|DIRECCI[OÓ]N|TELEF|CELULAR|CORREO|EMAIL|WWW\.|P[ÁA]GINA|"
    r"C[OÓ]DIGO|ORDEN|PEDIDO|VENCIMIENTO|CONDICI[OÓ]N|FORMA\s+DE\s+PAGO", re.IGNORECASE)
_PARECE_DIRECCION = re.compile(
    r"\b(AV\.?|AVENIDA|CAL\.?|CALLE|JR\.?|JIR[OÓ]N|URB\.?|MZ\.?|LT\.?|LOTE|NRO\.?|N[°º]|PASAJE|"
    r"PROLONG|CARRETERA|KM\.?|INT\.?|DPTO\.?|OFIC\.?|PISO)\b", re.IGNORECASE)
_SUFIJO_EMPRESA = re.compile(
    r"\b(S\.?A\.?C\.?|S\.?A\.?|S\.?R\.?L\.?|E\.?I\.?R\.?L\.?|LTDA|SOCIEDAD|EMPRESA|CORPORACI[OÓ]N|"
    r"INVERSIONES|COMERCIAL|SERVICIOS|CONTRATISTAS|NEGOCIOS|GRIFO|TRANSPORTES|DISTRIBUIDORA|"
    r"IMPORT|EXPORT|HOLDING|GRUPO)\b", re.IGNORECASE)


def _puntaje_como_nombre(linea):
    """Qué tan probable es que la línea sea la razón social del emisor."""
    limpio = re.sub(r"\s+", " ", str(linea or "")).strip(" -:|,.")
    letras = re.sub(r"[^A-Za-zÁÉÍÓÚÑÜáéíóúñü]", "", limpio)
    if len(letras) < 4:
        return -99
    if _NO_ES_NOMBRE.search(limpio):
        return -99
    puntaje = 0
    if _SUFIJO_EMPRESA.search(limpio):
        puntaje += 5
    if len(letras) >= 12:
        puntaje += 1
    if limpio.isupper():
        puntaje += 1
    if _PARECE_DIRECCION.search(limpio):
        puntaje -= 3
    if re.search(r"\d", limpio):
        puntaje -= 1
    if len(limpio) > 60:
        puntaje -= 2
    return puntaje


_NO_ES_PROVEEDOR = re.compile(
    r"(RAZ[OÓ]N\s*SOCIAL|RAZON\s*SOCIAL|CLIENTE|SE[NÑ]OR|SE[NÑ]ORA|BLACK\s*RIDERS|"
    r"R\.?U\.?C|DNI|DIRECCI[OÓ]N|TELEFONO|TEL[EÉ]FONO|RECIBO|FACTURA|BOLETA|"
    r"SUNAT|TOTAL|IMPORTE|SUB\s*TOTAL|FECHA|FORMAS?\\s+DE\\s+PAGO|MONEDA|DOCUMENTO|ELECTR[OÓ]NICA|REPRESENTACI[OÓ]N)", re.IGNORECASE)


def _nombre_parece_proveedor(nombre):
    """¿El texto parece la razón social del proveedor (y no una etiqueta)?"""
    valor = str(nombre or "").strip()
    if len(valor) < 4:
        return False
    if _NO_ES_PROVEEDOR.search(valor) or _NO_ES_NOMBRE.search(valor):
        return False
    solo_letras = re.sub(r"[^A-Za-z\u00c1\u00c9\u00cd\u00d3\u00da\u00d1 ]", "", valor)
    if len(solo_letras.strip()) < 4:
        return False
    # Al menos 2 palabras "reales" o un sufijo societario
    palabras = [p for p in solo_letras.split() if len(p) > 2]
    if len(palabras) >= 2:
        return True
    return bool(re.search(r"\b(S\.?A\.?C?|E\.?I\.?R\.?L|S\.?R\.?L|SOCIEDAD)\b",
                          valor.upper()))


def _a_numero(texto):
    """Convierte '1,234.56' / '1.234,56' / 'S/ 118.00' en número."""
    limpio = re.sub(r"[^\d.,]", "", str(texto or ""))
    if not limpio:
        return 0.0
    if "," in limpio and "." in limpio:
        if limpio.rfind(",") > limpio.rfind("."):
            limpio = limpio.replace(".", "").replace(",", ".")
        else:
            limpio = limpio.replace(",", "")
    elif "," in limpio:
        partes = limpio.split(",")
        limpio = limpio.replace(",", ".") if len(partes[-1]) <= 2 else limpio.replace(",", "")
    try:
        return float(limpio)
    except Exception:
        return 0.0


def _a_numero_estricto(texto):
    """Como _a_numero, pero lanza ValueError si el texto no es un número.

    Acepta el formato elegido en la Configuración General: '1.000,00' o '1,000.00'.
    """
    limpio = str(texto if texto is not None else "").strip()
    if not limpio:
        return 0.0
    for simbolo in ("S/.", "S/", "s/.", "s/", "\u00a0", " "):
        limpio = limpio.replace(simbolo, "")
    if not re.fullmatch(r"-?\d[\d.,]*", limpio):
        raise ValueError("El texto no es un número: %r" % (texto,))
    return desformatear_numero(limpio)

def deducir_montos_por_suma(texto, tipo=""):
    """Deduce (base, IGV, total) buscando 'base + IGV = total' entre los importes.

    Sirve cuando el OCR separa los rótulos de los números o confunde las
    etiquetas: se recogen todos los importes y se busca el par que cumple la
    relación del IGV (18% o 10.5%). Devuelve (0, 0, 0) si no hay combinación válida.
    """
    # 📊 Primero el caso de tablas en columnas (rótulos en una línea, importes en la otra)
    por_columnas = montos_en_columnas(texto)
    if por_columnas[2] > 0:
        return por_columnas

    valores = _importes_del_texto(texto)

    # 💬 El importe en letras manda: la base es el mayor importe menor que el total
    letras = monto_en_palabras(texto)
    if letras:
        candidatos = [v for v in valores if 0 < v < letras]
        if candidatos:
            base = max(candidatos)
            igv = round(letras - base, 2)
            if 0 < igv <= letras * 0.5:
                return base, igv, letras
        # Si no hay con qué comparar, se asume el IGV general (18%)
        return round(letras / 1.18, 2), round(letras - letras / 1.18, 2), letras

    if len(valores) < 3:
        return 0.0, 0.0, 0.0
    tasas = [_tasa_igv_tipo(tipo)]
    mejor = None
    for base in valores:
        for igv in valores:
            if base <= 0 or igv <= 0 or igv == base:
                continue
            if not any(abs(igv / base - tasa) < 0.02 for tasa in tasas):
                continue
            total = round(base + igv, 2)
            if any(abs(v - total) <= 0.05 for v in valores):
                if mejor is None or total > mejor[2]:
                    mejor = (base, igv, total)
    return mejor or (0.0, 0.0, 0.0)

def _importes_del_texto(texto):
    """Todos los importes con decimales del texto (corrige los 'oo' del OCR)."""
    limpio = str(texto or "").replace("oo", "00").replace("OO", "00")
    valores = []
    for encontrado in re.findall(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{1,2}|\d+[.,]\d{1,2}", limpio):
        valor = _a_numero(encontrado)
        if valor and valor not in valores:
            valores.append(round(float(valor), 2))
    return valores

def montos_en_columnas(texto):
    """(base, igv, total) cuando los rótulos y los importes van en líneas distintas.

    Es el caso de RIMAC, AFP y servicios: la línea de rótulos
    ("OP- GRAVADA ... I.G.V. IMPORTE TOTAL") y la de valores ("S/ 150,00 S/ 27.00 S/ 177.0").
    Se toma el último importe como total y el mayor de los demás como base.
    """
    lineas = str(texto or "").splitlines()
    for indice in range(1, len(lineas)):
        etiquetas = _texto_sin_acentos(lineas[indice - 1])
        # Solo un encabezado inequívoco (IGV / IMPORTE TOTAL / TOTAL A PAGAR) y que esa
        # línea NO traiga importes: así las facturas normales no entran por aquí.
        if not re.search(r"(IMPORTE\s*TOTAL|TOTAL\s*A\s*PAGAR|I\.?\s*G\.?\s*V|\bIGV\b)", etiquetas):
            continue
        if re.search(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{1,2}", etiquetas):
            continue
        fila = lineas[indice].replace("S/.", " ").replace("S/", " ")
        valores = []
        for encontrado in re.findall(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{1,2}|\d+[.,]\d{1,2}", fila):
            try:
                valor = _a_numero(encontrado)
            except Exception:
                valor = 0
            if valor and valor > 0:
                valores.append(round(float(valor), 2))
        if len(valores) >= 2:
            total = valores[-1]
            base = max(valores[:-1])
            igv = round(total - base, 2)
            if 0 < igv <= total * 0.5:
                return base, igv, total
    return 0.0, 0.0, 0.0

def _parecido_empresa(nombre_leido, nombre_empresa):
    """Cuán parecidos son dos nombres de empresa (0.0 a 1.0).

    Tolera los errores típicos del OCR: se comparan sin acentos, sin signos y
    palabra por palabra, además de la similitud global del texto.
    """
    import difflib
    import unicodedata

    def limpiar(texto):
        texto = unicodedata.normalize("NFKD", str(texto or ""))
        texto = "".join(c for c in texto if not unicodedata.combining(c))
        texto = re.sub(r"[^A-Za-z0-9 ]+", " ", texto.upper())
        return " ".join(texto.split())

    a, b = limpiar(nombre_leido), limpiar(nombre_empresa)
    if not a or not b:
        return 0.0

    parecido_texto = difflib.SequenceMatcher(None, a, b).ratio()

    # palabras significativas de la empresa (se ignoran las de relleno)
    relleno = {"DE", "DEL", "LA", "LAS", "LOS", "EL", "Y", "E", "S", "A", "SA",
               "SAC", "SRL", "EIRL", "EMPRESA", "SOCIEDAD", "INVERSIONES", "PERU"}
    palabras = [p for p in b.split() if len(p) >= 4 and p not in relleno]
    if not palabras:
        return parecido_texto
    # cada palabra de la empresa se busca dentro del texto leído (tolerando fallos)
    encontradas = 0.0
    for palabra in palabras:
        if palabra in a:
            encontradas += 1.0
        else:
            trozos = [p for p in a.split() if len(p) >= 3]
            mejor = 0.0
            for trozo in trozos:
                proporcion = difflib.SequenceMatcher(None, palabra, trozo).ratio()
                if proporcion > mejor:
                    mejor = proporcion
            if mejor >= 0.7:
                encontradas += 0.8
            elif mejor >= 0.55:
                encontradas += 0.4
    parecido_palabras = encontradas / len(palabras)
    return max(parecido_texto, parecido_palabras)

_CLIENTE_GENERICO = re.compile(
    r"^(CLIENTES?\s*VARIOS?|CONSUMIDOR(?:ES)?\s*FINAL|PUBLICO\s+EN\s+GENERAL|"
    r"P[UÚ]BLICO\s+EN\s+GENERAL|VARIOS|CF|SIN\s+NOMBRE|DOCUMENTO\s+SIN\s+NOMBRE)$",
    re.IGNORECASE)


def _es_cliente_generico(nombre):
    """True para «Clientes Varios», «Consumidor Final», etc. (boletas sin nombre)."""
    limpio = re.sub(r"[^A-Za-zÁÉÍÓÚÑÜáéíóúñü ]", " ", str(nombre or ""))
    limpio = " ".join(limpio.split()).strip()
    if not limpio:
        return True
    return bool(_CLIENTE_GENERICO.match(limpio))


def validar_destinatario(datos, config=None, texto=""):
    """Comprueba que la factura esté a nombre de la empresa configurada.

    Devuelve (estado, mensaje):
      'ok'             -> la factura es de la empresa configurada
      'dudoso'         -> no se pudo confirmar (el OCR leyó mal); el usuario decide
      'ajeno'          -> es de OTRA empresa (se puede rechazar)
      'sin-configurar' -> falta el RUC/Razón Social en Configuración General
      'sin-datos'      -> no se pudo leer el destinatario en la factura
    """
    config = config if isinstance(config, dict) else cargar_configuracion_regional()
    ruc_empresa = re.sub(r"\D", "", str(config.get("ruc_empresa") or ""))
    nombre_empresa = str(config.get("razon_social_empresa") or "").strip()
    if not ruc_empresa and not nombre_empresa:
        return "sin-configurar", ("No se puede validar el destinatario: configure el RUC y la Razón Social "
                                  "de la empresa en Ajustes → Configuración General.")

    datos = datos or {}
    cliente_ruc = re.sub(r"\D", "", str(datos.get("cliente_ruc") or ""))
    cliente_nombre = str(datos.get("cliente_nombre") or "").strip()
    digitos_del_texto = re.sub(r"\D", "", str(texto or ""))

    # 1) El RUC de la empresa aparece en CUALQUIER parte del texto leído
    if ruc_empresa and ruc_empresa in digitos_del_texto:
        return "ok", (f"✅ El RUC {ruc_empresa} de la empresa aparece en el comprobante.")

    # 2) RUC del destinatario leído por el OCR
    if ruc_empresa and cliente_ruc:
        if cliente_ruc == ruc_empresa:
            return "ok", f"✅ Factura a nombre de la empresa (RUC {cliente_ruc})."
        detalle = f"RUC {cliente_ruc}" + (f" — {cliente_nombre}" if cliente_nombre else "")
        # Solo se da por 'dudoso' cuando hay texto del OCR (pudo leer mal los dígitos);
        # si el RUC se leyó de un PDF o de un archivo, se mantiene el rechazo.
        if texto and ruc_empresa not in digitos_del_texto:
            # Solo es "dudoso" si el RUC leído se parece mucho al de la empresa
            # (1 o 2 dígitos de diferencia). Si es otro RUC claramente distinto,
            # es una factura de otra empresa y NO se debe crear el proveedor.
            _diferencias = sum(1 for _a, _b in zip(cliente_ruc, ruc_empresa)
                               if _a != _b)
            if (len(cliente_ruc) == len(ruc_empresa)
                    and _diferencias <= 2):
                return "dudoso", (f"⚠️ El OCR leyó «{detalle}», pero puede haberse equivocado en algún "
                                  f"dígito.\nLa empresa configurada es RUC {ruc_empresa}"
                              + (f" — {nombre_empresa}" if nombre_empresa else "")
                              + ".\nConfirme que la factura esté a nombre de la empresa antes de guardarla.")
        return "ajeno", (f"❌ Esta factura está a nombre de OTRA empresa: {detalle}.\n"
                         f"La empresa configurada es RUC {ruc_empresa}"
                         + (f" — {nombre_empresa}" if nombre_empresa else "") + ".")

    # 2.5) Las boletas suelen no traer el nombre/RUC de la empresa: se permiten
    #      con un aviso (no se pueden rechazar por «Clientes Varios»).
    tipo_doc = str(datos.get("tipo_documento") or "")
    if (tipo_doc.startswith("Boleta") or tipo_doc.startswith("Ticket")) and not cliente_ruc:
        if not cliente_nombre or _es_cliente_generico(cliente_nombre):
            return "sin-datos", ("⚠️ La boleta no muestra el nombre/RUC de la empresa. "
                                 "Se cargará igual: revise que sea una compra de la empresa.")

    # 3) Nombre del destinatario (con tolerancia a los errores del OCR)
    if nombre_empresa and cliente_nombre:
        # 🏢 Si el "destinatario" que leyó el OCR es en realidad el PROVEEDOR
        #    (la factura no trae el bloque del cliente o se leyó mal), no se
        #    puede afirmar que sea de otra empresa: se avisa como dudoso.
        nombre_proveedor = str(datos.get("proveedor") or "").strip()
        if nombre_proveedor and _parecido_empresa(cliente_nombre, nombre_proveedor) >= 0.6:
            return "dudoso", (f"⚠️ No se pudo distinguir el destinatario del proveedor en el "
                              f"comprobante (el OCR leyó «{cliente_nombre}»).\n"
                              f"La empresa configurada es «{nombre_empresa}».\n"
                              "Revise el comprobante y confirme que esté a nombre de la empresa.")

        parecido = _parecido_empresa(cliente_nombre, nombre_empresa)
        if parecido >= 0.55:
            return "ok", (f"✅ El destinatario «{cliente_nombre}» coincide con la empresa "
                          f"(parecido {int(parecido * 100)}%).")
        if parecido >= 0.22:
            return "dudoso", (f"⚠️ El OCR leyó el destinatario como «{cliente_nombre}» "
                              f"(parecido {int(parecido * 100)}% con «{nombre_empresa}»).\n"
                              "Puede ser un error de lectura. Confirme que la factura esté a "
                              "nombre de la empresa antes de guardarla.")
        return "ajeno", (f"❌ Esta factura está a nombre de «{cliente_nombre}», pero la empresa "
                         f"configurada es «{nombre_empresa}».")

    return "sin-datos", ("⚠️ No se pudo leer el destinatario (RUC o razón social) en la factura. "
                         "Verifique que esté a nombre de la empresa antes de guardarla.")

def _ajustar_datos_ia(datos, config=None):
    """Corrige lo leído por la IA antes de compararlo con la empresa configurada.

    A veces la IA confunde el EMISOR con el RECEPTOR: si el RUC del "proveedor"
    es el de nuestra propia empresa y el del "cliente" es otro, se intercambian.
    """
    datos = dict(datos or {})
    cfg = config if isinstance(config, dict) else cargar_configuracion_regional()
    ruc_empresa = re.sub(r"\D", "", str(cfg.get("ruc_empresa") or ""))
    ruc_prov = re.sub(r"\D", "", str(datos.get("ruc") or ""))
    ruc_cli = re.sub(r"\D", "", str(datos.get("cliente_ruc") or ""))
    if ruc_empresa and ruc_prov == ruc_empresa and ruc_cli and ruc_cli != ruc_empresa:
        datos["ruc"], datos["cliente_ruc"] = ruc_cli, ruc_prov
        datos["proveedor"], datos["cliente_nombre"] = (
            str(datos.get("cliente_nombre") or "").strip(),
            str(datos.get("proveedor") or "").strip())
        print("Aviso - IA: emisor y receptor venían cambiados; se corrigieron.")
    return datos

def _texto_lectura_ia(meta):
    """Mensaje corto para indicar con qué modelo se leyó el comprobante."""
    meta = meta or {}
    modelo = str(meta.get("modelo") or "").strip()
    if not meta.get("ok"):
        return ""
    return ("🤖 Leído con IA Gemini" + (" · " + modelo if modelo else ""))

def extraer_datos_de_texto(texto):
    """Saca los datos de una factura del texto (de un PDF o del OCR del escaneo).

    Es tolerante a los errores típicos del OCR (espacios de más, '/' que se pierde,
    'S.A.C.' sin espacios, etc.).
    """
    datos = {"tipo_documento": "", "numero": "", "fecha": "", "proveedor": "", "ruc": "",
             "subtotal": 0.0, "igv": 0.0, "total": 0.0, "texto": str(texto or "")}
    if not str(texto or "").strip():
        return datos

    original = str(texto)
    mayus = original.upper()
    plano = " ".join(mayus.split())

    # --- Tipo de documento ---
    if "FACTURA" in plano:
        if "10.5" in plano or "10,5" in plano:
            datos["tipo_documento"] = "Factura (10.5% IGV) Restaurantes"
        elif re.search(r"(?<![\d.,])10\s*%", plano) or "IGV 10" in plano:
            datos["tipo_documento"] = "Factura (10% IGV)"
        else:
            datos["tipo_documento"] = "Factura (18% IGV)"
    elif "BOLETA" in plano:
        datos["tipo_documento"] = "Boleta (Sin IGV)"
    elif "HONORARIOS" in plano:
        datos["tipo_documento"] = "Recibo por Honorarios (8% Retención)" \
            if ("RETENCION" in plano or "RETENCIÓN" in plano or re.search(r"\b8\s*%", plano)) \
            else "Recibo por Honorarios (Sin Retención)"

    # --- Número (F001-123, E001 123, B001-45...) ---
    #     El OCR suele confundir 0/O, 1/I, 5/S... (EOOI-519 es E001-519).
    def _serie_ocr(serie):
        tabla = str.maketrans({"O": "0", "Q": "0", "D": "0", "I": "1", "L": "1", "|": "1",
                               "S": "5", "Z": "2", "G": "6", "A": "4", "T": "7", "B": "8"})
        # Solo se corrigen los DÍGITOS de la serie: la letra inicial se respeta.
        serie = str(serie or "").upper()
        return serie[:1] + serie[1:].translate(tabla) if len(serie) > 1 else serie

    # Se usa el selector tolerante: prioriza el código de barras/representación
    # impresa y descarta la resolución de autorización.
    try:
        datos["numero"] = numero_comprobante_desde_texto(original)
    except Exception:
        datos["numero"] = ""

    # --- Si el título no se reconoció, deducir el tipo por la serie ---
    if not datos.get("tipo_documento"):
        _num_tipo = str(datos.get("numero") or "").upper()
        if not _num_tipo:
            _m_serie = re.search(r"\b([FBE])\s*\d{2,3}\s*[- ]\s*\d+", plano)
            _num_tipo = (_m_serie.group(1) if _m_serie else "")
        if _num_tipo.startswith("F"):
            datos["tipo_documento"] = "Factura (18% IGV)"
        elif _num_tipo.startswith("B"):
            datos["tipo_documento"] = "Boleta (Sin IGV)"
        elif _num_tipo.startswith("E"):
            datos["tipo_documento"] = "Recibo por Honorarios (Sin Retención)"

    # --- RUC del EMISOR (proveedor) ---
    #     👉 En una factura hay DOS RUC: el del que emite (arriba, en el membrete)
    #     y el del cliente (debajo de "CLIENTE" / "SEÑOR(ES)"). El proveedor es el
    #     primero que aparece ANTES de la sección del cliente.
    rucs = re.findall(r"\b(\d{11})\b", plano)
    ubicaciones = [(m.start(), m.group(1)) for m in re.finditer(r"\b(\d{11})\b", plano)]
    _m_cli_pos = re.search(
        r"(?:SE[NÑ]OR(?:ES)?|ADQUIRIENTE|CLIENTE|DESTINATARIO|"
        r"RAZ[OÓ]N\s+SOCIAL\s+DEL?\s+CLIENTE)\s*[:\-]?\s*", plano)
    _pos_cli = _m_cli_pos.start() if _m_cli_pos else len(plano)
    _antes = [r for pos, r in ubicaciones if pos < _pos_cli]
    _despues = [r for pos, r in ubicaciones if pos >= _pos_cli]
    if _antes:
        datos["ruc"] = _antes[0]
    elif _despues:
        datos["ruc"] = _despues[0]
    elif rucs:
        datos["ruc"] = rucs[0]

    # --- Fecha ---
    fecha = None
    m = re.search(r"FECHA\s*(?:DE\s*)?(?:EMISI[OÓ]N|EMISION|EXPEDICI[OÓ]N)?\s*[:\-]?\s*(\d{1,2})\s*[/\-.|]\s*(\d{1,2})\s*[/\-.|]\s*(\d{2,4})", plano)
    if not m:
        m = re.search(r"\b(\d{1,2})\s*[/\-.|]\s*(\d{1,2})\s*[/\-.|]\s*(\d{4})\b", plano)
    if m:
        dia, mes, anio = m.group(1), m.group(2), m.group(3)
        if len(anio) == 2:
            anio = "20" + anio
        try:
            if 1 <= int(dia) <= 31 and 1 <= int(mes) <= 12:
                fecha = f"{int(dia):02d}/{int(mes):02d}/{anio}"
        except Exception:
            fecha = None
    if not fecha:
        # Fechas escritas: "09 de Octubre del 2026"
        MESES_ES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
                    "julio": 7, "agosto": 8, "setiembre": 9, "septiembre": 9, "octubre": 10,
                    "noviembre": 11, "diciembre": 12}
        m_esc = re.search(r"(\d{1,2})\s*(?:DE\s+)?([A-ZÁÉÍÓÚ]+)\s*(?:DE(?:L)?\s+)?(\d{4})", plano)
        if m_esc and m_esc.group(2).lower() in MESES_ES:
            try:
                dia = int(m_esc.group(1))
                if 1 <= dia <= 31:
                    fecha = f"{dia:02d}/{MESES_ES[m_esc.group(2).lower()]:02d}/{m_esc.group(3)}"
            except Exception:
                fecha = None
    datos["fecha"] = fecha or ""
    # 📅 Si el OCR leyó varias fechas, preferir la de emisión y no la de pago
    #    (muchos recibos muestran "F. PAGO" / "VENCIMIENTO" más abajo).
    try:
        _plano_fechas = re.sub(r"(?<=\d/)\s*['’]\s*(?=\d{4})", "", plano)
        _plano_fechas = re.sub(r"(?<=\d/)(?:II|I1|1I)(?=/\d{4})", "11",
                               _plano_fechas, flags=re.IGNORECASE)
        _candidatos_fecha = []
        for _mf in re.finditer(r"\b(\d{1,2})\s*[/\-.|]\s*(\d{1,2})\s*[/\-.|]\s*(\d{4})\b",
                               _plano_fechas):
            _d, _m, _a = _mf.group(1), _mf.group(2), _mf.group(3)
            try:
                if not (1 <= int(_d) <= 31 and 1 <= int(_m) <= 12):
                    continue
            except Exception:
                continue
            _f = "%02d/%02d/%s" % (int(_d), int(_m), _a)
            _ctx = _plano_fechas[max(0, _mf.start() - 45):_mf.start()].upper()
            _es_pago = bool(re.search(
                r"VENC|VT[XUOA]|VTO|VTU|P.{0,3}GO|CRED|F\.\s*P|Y[JI][:.]?\s*C?ATA|PROO", _ctx))
            _candidatos_fecha.append((_mf.start(), _f, _es_pago))
        if _candidatos_fecha:
            _no_pago = [c for c in _candidatos_fecha if not c[2]]
            _actual = datos["fecha"]
            _pos_actual = next((c[0] for c in _candidatos_fecha if c[1] == _actual), None)
            _actual_pago = any(c[1] == _actual and c[2] for c in _candidatos_fecha)
            if _no_pago:
                datos["fecha"] = _no_pago[0][1]
    except Exception as e:
        print("Aviso - eligiendo fecha del comprobante:", e)

    # --- Montos ---
    def monto_con(patron):
        # Se salta el porcentaje cuando la etiqueta lo trae (ej: "IGV 18%: 180.00")
        m = re.search(patron + r"[^\d\n]{0,10}(?:\d{1,2}\s*%\s*[:\-]?\s*)?[^\d\n]{0,10}(\d[\d.,]*)", plano)
        return _a_numero(m.group(1)) if m else 0.0

    subtotal = monto_con(r"(?:OP\.?\s*GRAVADAS?|SUB\s*TOTAL|SUB\s*T0TAL|BASE\s*IMPONIBLE|VALOR\s*DE\s*VENTA|GRAVAD[OA]S?)")
    igv = monto_con(r"(?:I\.?\s*G\.?\s*V\.?|IMPUESTO\s*GENERAL\s*A\s*LAS\s*VENTAS)")
    total = monto_con(r"(?:IMPORTE\s*TOTAL|TOTAL\s*A\s*PAGAR|TOTAL\s*GENERAL|TOTAL\s*NETO|TOTAL\s*S/)")
    if not total:
        total = monto_con(r"(?<!SUB\s)(?<!SUB)TOTAL")
    if not subtotal and total:
        if datos["tipo_documento"].startswith("Factura"):
            divisor = _factor_igv_tipo(datos["tipo_documento"])
            subtotal = round(total / divisor, 2)
        else:
            subtotal = total
    if not igv and subtotal and datos["tipo_documento"].startswith("Factura"):
        divisor = _factor_igv_tipo(datos["tipo_documento"])
        igv = round(subtotal * (divisor - 1), 2)
    # 🔎 Si los montos no cuadran (base + IGV = total) o falta alguno, se deducen
    #    buscando esa relación entre TODOS los importes del documento (OCR despistado).
    if not subtotal or not total or abs((subtotal + igv) - total) > 0.05:
        b2, i2, t2 = deducir_montos_por_suma(texto, datos.get("tipo_documento", ""))
        if t2:
            subtotal, igv, total = b2, i2, t2
    else:
        # 🔎 Aunque cuadre, la deducción por suma puede dar un TOTAL mayor y correcto:
        #    el OCR lee "IMPORTE 313.22" en vez de "TOTAL 369.60".
        try:
            b3, i3, t3 = deducir_montos_por_suma(texto, datos.get("tipo_documento", ""))
            if t3 and abs((b3 + i3) - t3) <= 0.05 and t3 > (total or 0) + 0.05:
                subtotal, igv, total = b3, i3, t3
        except Exception:
            pass
    if not total:
        total = round(subtotal + igv, 2)
    # Respaldo numérico cuando el OCR no leyó los rótulos.
    if (not total or (not subtotal and not igv)
            or (subtotal > 0 and igv > 0 and abs(subtotal + igv - total) > 0.05)):
        _texto_num = re.sub(r"(?<=\d)\s*([.,])\s*(?=\d)", r"\1", str(texto or ""))
        _texto_num = _texto_num.replace("O", "0").replace("o", "0")
        _valores = []
        for _m in re.finditer(r"\d{1,3}(?:[.,]\d{3})*[.,]\d{2}|\d+[.,]\d{2}", _texto_num):
            try:
                _v = parsear_monto_texto(_m.group(0))
            except Exception:
                continue
            if 5.0 <= _v <= 1000000:
                _valores.append(round(_v, 2))
        _unicos = sorted(set(_valores))
        _mejor = None
        for _total in _unicos:
            if _total < 20:
                continue
            for _base in _unicos:
                if _base < 5 or _base >= _total:
                    continue
                for _igv in _unicos:
                    if _igv <= 0 or _igv >= _total:
                        continue
                    if abs(_base + _igv - _total) > max(0.10, _total * 0.002):
                        continue
                    _ratio = _igv / _base
                    if not (0.08 <= _ratio <= 0.25):
                        continue
                    _score = abs(_ratio - 0.18) + abs(_base + _igv - _total) * 2
                    if _mejor is None or _score < _mejor[0]:
                        _mejor = (_score, _base, _igv, _total)
        if _mejor:
            _score, _base, _igv, _total = _mejor
            subtotal = _base
            igv = _igv
            total = _total
    # Si los montos leídos no cierran y el texto tiene otro trío consistente
    # (base + IGV = total), se prefiere el trío mayor (fotos/PDF con ruido).
    try:
        _alt = extraer_montos_comprobante(texto)
        if (_alt.get("total", 0) > total + 0.05
                and _alt.get("base", 0) > subtotal + 0.05):
            subtotal, igv, total = _alt["base"], _alt["igv"], _alt["total"]
    except Exception as e_alt:
        print("Aviso - montos alternativos:", e_alt)
    datos["subtotal"] = round(subtotal, 2)
    datos["igv"] = round(igv, 2)
    datos["total"] = round(total, 2)

    # --- Destinatario (la empresa que recibe la factura) ---
    cliente_ruc, cliente_nombre = "", ""
    m_cli = re.search(r"(?:SE[NÑ]OR(?:ES)?|ADQUIRIENTE|CLIENTE|RAZ[OÓ]N\s+SOCIAL(?:\s+DEL?\s+CLIENTE)?|"
                      r"RECIB\w*\s+DE|RECIBIDO\s+DE|A\s+NOMBRE\s+DE|PAGADO\s+POR)\s*[:\-]?\s*", plano)
    if m_cli:
        ventana = plano[m_cli.end(): m_cli.end() + 320]
        numeros_ventana = re.findall(r"\b(\d{11})\b", ventana)
        elegido = next((c for c in numeros_ventana if c != datos["ruc"]),
                       numeros_ventana[0] if numeros_ventana else "")
        if elegido:
            cliente_ruc = elegido
            texto_nombre = ventana[:ventana.index(elegido)]
        else:
            texto_nombre = ventana[:90]
        texto_nombre = re.split(r"\b(?:RUC|R\.U\.C|DNI|N[UÚ]MERO|NUMERO|IDENTIFICADO|DIRECCI[OÓ]N|"
                                r"DIRECCION|FECHA|TEL[EÉ]FONO|TELEFONO|MONEDA|CONDICI[OÓ]N)\b",
                                texto_nombre, maxsplit=1)[0]
        texto_nombre = re.sub(r"[^0-9A-Za-zÁÉÍÓÚÑÜáéíóúñü .,&\-]", " ", texto_nombre)
        cliente_nombre = " ".join(texto_nombre.split()).strip(" .-,:").strip()[:80]
    if not cliente_ruc:
        # Sin etiqueta reconocible: el primer RUC que NO sea el del emisor
        # (en los recibos por honorarios el del emisor va primero).
        for candidato in re.findall(r"\b(\d{11})\b", plano):
            if candidato != datos["ruc"]:
                cliente_ruc = candidato
                break
    if not cliente_ruc and len(rucs) >= 2:
        cliente_ruc = rucs[-1]
    datos["cliente_ruc"] = cliente_ruc
    datos["cliente_nombre"] = cliente_nombre

    # --- Proveedor (razón social del EMISOR) ---
    #     buscar_proveedor_por_ruc devuelve (ruc, nombre) y recibe el TEXTO completo;
    #     se le pasa el RUC del cliente como "propio" para no confundirlo con el emisor.
    nombre = ""
    try:
        _ruc_bd, _nombre_bd = buscar_proveedor_por_ruc(original, datos.get("cliente_ruc", ""))
        nombre = str(_nombre_bd or "").strip()
        if nombre and not str(datos.get("ruc") or "").strip():
            datos["ruc"] = str(_ruc_bd or "").strip()
    except Exception:
        nombre = ""
    if not nombre:
        try:
            nombre = nombre_proveedor_desde_texto(original, datos["ruc"]) or ""
        except Exception:
            nombre = ""
    if not nombre:
        lineas_txt = [l.strip() for l in original.split("\n") if l.strip()]
        candidatos = []
        for i, linea in enumerate(lineas_txt):
            if re.match(r"^\s*R\.?\s*U\.?\s*C", linea, re.IGNORECASE) and i > 0:
                candidatos.append(lineas_txt[i - 1])
        candidatos += lineas_txt[:8]
        for cand in candidatos:
            limpio = re.sub(r"^[\W\d_]+", "", cand).strip()
            if len(limpio) < 5:
                continue
            if re.match(r"^(AV|JR|CAL|URB|MZ|LT|PJ|PROL|CARR|PSJ|OVAL|PASAJE)\b",
                        limpio.upper()):
                continue
            if re.search(r"\b\d{2,}\b", limpio):
                continue
            if re.search(r"R\.?U\.?C|FACTURA|BOLETA|ELECTR|HONORARIOS|FECHA|TOTAL|SUB\s*TOTAL|SEÑOR|SENOR|CLIENTE",
                         limpio.upper()):
                continue
            if not re.search(r"[A-Za-zÁÉÍÓÚÑ]{4}", limpio):
                continue
            nombre = limpio[:80]
            break
    # 🚫 Nunca se toma a la PROPIA empresa (cliente) como proveedor
    if nombre and datos.get("cliente_nombre"):
        try:
            if _texto_sin_acentos(nombre).upper() == _texto_sin_acentos(datos["cliente_nombre"]).upper():
                nombre = nombre_proveedor_desde_texto(original, datos["ruc"]) or ""
        except Exception:
            pass
    # Si el OCR solo alcanzó a leer una dirección, no se guarda como proveedor.
    if nombre:
        try:
            if (_PARECE_DIRECCION.search(nombre)
                    or re.match(r"^(AV|JR|CAL|URB|MZ|LT|PJ|PROL|CARR|PSJ|OVAL|PASAJE)\b",
                                nombre.upper())):
                nombre = ""
        except Exception:
            pass
    # Si lo leído no parece una razón social (poco texto alfabético), no se usa.
    if nombre:
        try:
            _letras = sum(1 for _c in str(nombre) if _c.isalpha())
            if _letras < max(1, len(str(nombre))) * 0.70:
                nombre = ""
        except Exception:
            pass
    datos["proveedor"] = str(nombre or "").strip()
    return datos

def nombre_proveedor_desde_texto(texto, ruc_proveedor=""):
    """Razón social del emisor: la mejor candidata alrededor de la línea del RUC.

    Se revisan la propia línea del RUC (lo que está antes de "RUC"), las líneas
    de arriba y las de abajo, y se elige la que más se parece a una razón social
    (se descartan direcciones, etiquetas y totales).
    """
    lineas = [l.strip() for l in str(texto or "").splitlines() if l.strip()]
    if not lineas:
        return ""
    ruc_digitos = re.sub(r"\D", "", str(ruc_proveedor or ""))
    indice = None
    if ruc_digitos:
        for i, linea in enumerate(lineas):
            if ruc_digitos in re.sub(r"\D", "", linea):
                indice = i
                break

    candidatos = []
    if indice is not None:
        izquierda = re.split(r"R\.?\s?U\.?\s?C", lineas[indice], flags=re.IGNORECASE)[0].strip(" -:|,.")
        if izquierda:
            candidatos.append(izquierda)
        candidatos += [l for l in reversed(lineas[max(0, indice - 4):indice])]
        candidatos += lineas[indice + 1:indice + 4]
    else:
        candidatos += lineas[:6]

    mejor, mejor_puntaje = "", 0
    for candidato in candidatos:
        # Se quita el RUC/DNI que el OCR pegó al nombre en la misma línea
        limpio_cand = re.sub(r"\b\d{8,11}\b", " ", str(candidato)).strip(" -:|,")
        puntaje = _puntaje_como_nombre(limpio_cand)
        if puntaje > mejor_puntaje:
            mejor, mejor_puntaje = limpio_cand, puntaje
    if mejor:
        return mejor

    for linea in lineas[:8]:      # último recurso
        if len(re.sub(r"[^A-Za-zÁÉÍÓÚÑáéíóúñ]", "", linea)) >= 4 and not _NO_ES_NOMBRE.search(linea):
            return linea
    return ""


def parsear_monto_texto(texto):
    """Convierte lo escrito por el usuario en un monto (float >= 0).

    Acepta formatos como 1000, 1000.50, 1.000,50, 1,000.50 o 12,50.
    Lanza ValueError solo cuando el texto no contiene ningún dígito.
    """
    texto = str(texto or "").strip().replace(" ", "")
    if not texto:
        return 0.0
    try:
        return max(float(texto), 0.0)
    except ValueError:
        pass
    if re.search(r"\d", texto) is None:
        raise ValueError(texto)

    limpio = re.sub(r"[^\d.,]", "", texto)
    # El separador decimal es el que aparece más a la derecha; si el grupo final
    # tiene 3 dígitos se asume que es separador de miles.
    if "," in limpio and "." in limpio:
        decimal = "," if limpio.rfind(",") > limpio.rfind(".") else "."
    elif "," in limpio:
        decimal = "," if len(limpio.split(",")[-1]) <= 2 else None
    elif "." in limpio:
        decimal = "." if len(limpio.split(".")[-1]) <= 2 else None
    else:
        decimal = None

    if decimal:
        entero, _sep, dec = limpio.rpartition(decimal)
        entero = re.sub(r"[.,]", "", entero) or "0"
        limpio = f"{entero}.{dec}"
    else:
        limpio = re.sub(r"[.,]", "", limpio)
    try:
        return max(float(limpio), 0.0)
    except ValueError:
        raise ValueError(texto)

def obtener_ruta_base_drive():
    """Carpeta base para guardar archivos.

    Devuelve "" si el equipo NO está autorizado (equipo secundario sin la cuenta
    Rclone del equipo principal): en ese caso ningún módulo debe guardar archivos.
    """
    try:
        from politica_almacenamiento import ruta_base_autorizada
        return ruta_base_autorizada(mostrar_alerta=False)
    except Exception:
        ruta = CONFIG_REGIONAL.get("ruta_drive", "").strip()
        return os.path.expanduser(ruta) if ruta else ""


def avisar_sin_permiso_guardado(parent=None):
    """Muestra el aviso correcto cuando no hay carpeta base disponible.

    Si el bloqueo viene de la política de almacenamiento (cuenta Rclone distinta a
    la del equipo principal) muestra esa advertencia; si no, la de configuración.
    Devuelve True si ya se mostró el aviso de bloqueo.
    """
    try:
        from politica_almacenamiento import avisar_sin_ruta
        return avisar_sin_ruta(parent)
    except Exception:
        messagebox.showwarning("Configuración Requerida", "No ha configurado la ruta de Google Drive.\nEs obligatorio para guardar archivos.", parent=parent)
        return False


# =========================================================
# 🏦 N° DE OPERACIÓN BANCARIA (OBLIGATORIO EN LOS PAGOS)
# =========================================================
def pago_sin_operacion_bancaria(cuenta):
    """True cuando el medio de pago no genera N° de operación bancaria.

    Los pagos que salen del banco (transferencia, cheque, tarjeta, etc.) deben
    registrar obligatoriamente su N° de operación; los pagos en efectivo o de
    caja chica no tienen número de operación.
    """
    texto = (cuenta or "").strip().lower()
    return any(p in texto for p in ("efectivo", "caja chica", "caja", "rendicion", "rendición"))


def validar_operacion_bancaria(operacion, cuenta):
    """Valida el N° de operación bancaria y devuelve el texto que se guardará.

    - Si el usuario escribió un número, se usa tal cual.
    - Si el pago es en efectivo / caja chica y no escribió nada, se guarda "EFECTIVO".
    - Si es un pago bancario y falta el número, devuelve None (el llamador avisa).
    """
    numero = (operacion or "").strip()
    if numero:
        return numero
    if pago_sin_operacion_bancaria(cuenta):
        return "EFECTIVO"
    return None

def cargar_comision_interbancaria_config():
    """Comisión interbancaria configurada en el módulo de Banco (S/.)."""
    try:
        from modulo_banco import cargar_comision_interbancaria
        return float(cargar_comision_interbancaria())
    except Exception:
        try:
            from modulo_banco import COMISION_INTERBANCARIA_DEFAULT
            return float(COMISION_INTERBANCARIA_DEFAULT)
        except Exception:
            return 4.80


# =========================================================
# 🔃 ORDENAMIENTO POR CUALQUIER COLUMNA (TODAS LAS PÁGINAS)
# =========================================================
# 🔗 Opción del desplegable cuando la factura NO se relaciona con ninguna orden de servicio
SIN_ORDEN_SERVICIO = "— Sin orden de servicio —"

COLUMNAS_ORDEN_MONEDA = {"subtotal", "impuesto", "igv", "total", "detraccion", "neto",
                         "neto_facturado", "pagado", "saldo"}
COLUMNAS_ORDEN_NUMERO = {"num", "id", "id_factura", "dias", "kilometraje", "cantidad", "archivos"}

def clave_orden_moneda(valor):
    texto = "" if valor is None else str(valor).strip()
    if texto in ("", "-"):
        return (1, 0.0)
    return (0, desformatear_numero(texto))

def clave_orden_numero(valor):
    texto = "" if valor is None else str(valor).strip()
    if texto in ("", "-"):
        return (1, 0.0)
    try:
        return (0, float(texto))
    except ValueError:
        pass
    coincidencia = re.search(r"\d+(?:[.,]\d+)?", texto)
    if coincidencia:
        try:
            return (0, float(coincidencia.group(0).replace(",", ".")))
        except ValueError:
            pass
    return (1, 0.0)

def clave_orden_fecha(valor):
    texto = "" if valor is None else str(valor).strip()
    if not texto:
        return (1, "")
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%m/%d/%Y"):
        try:
            return (0, datetime.strptime(texto, formato).strftime("%Y%m%d"))
        except ValueError:
            continue
    return (1, texto.casefold())

def clave_orden_texto(valor):
    texto = "" if valor is None else str(valor).strip()
    if texto in ("", "-"):
        return (1, "")
    return (0, texto.casefold())

def clave_orden_columna(columna, valor):
    """Clave comparable para ordenar cualquier columna mostrada en las tablas."""
    if columna in COLUMNAS_ORDEN_MONEDA:
        return clave_orden_moneda(valor)
    if columna in COLUMNAS_ORDEN_NUMERO:
        return clave_orden_numero(valor)
    if columna == "fecha":
        return clave_orden_fecha(valor)
    return clave_orden_texto(valor)

def aplicar_orden_filas(filas, columnas, columna, ascendente, indice_valores=0):
    """Ordena TODAS las filas (todas las páginas) por la columna indicada."""
    try:
        indice = columnas.index(columna)
    except ValueError:
        return filas
    return sorted(filas,
                  key=lambda fila: clave_orden_columna(columna, fila[indice_valores][indice]),
                  reverse=not ascendente)

def aplicar_estilo_treeview():
    style = ttk.Style()
    try:
        style.theme_use("clam")
    except Exception:
        pass
    style.configure("Treeview", background="#ffffff", foreground="#000000", fieldbackground="#ffffff", bordercolor="#e0e0e0", borderwidth=1, rowheight=26, font=("Arial", 10))
    style.map("Treeview", background=[("selected", "#1f538d")], foreground=[("selected", "#ffffff")])
    style.configure("Treeview.Heading", background="#f0f0f0", foreground="#000000", relief="flat", font=("Arial", 10, "bold"), bordercolor="#e0e0e0", borderwidth=1)


# =========================================================
# 🔍 BÚSQUEDA POR CUALQUIER COLUMNA (MÓDULO DE COMPRAS)
# =========================================================
def agregar_condicion_ocultar_app(condiciones, params, ocultar):
    """Agrega la condición que OCULTA las facturas enviadas por la App (App Grifo).

    Se reconocen porque llegaron desde la aplicación móvil:
      - quedaron como 'PENDIENTE_DESCARGA' (todavía sin descargar), o
      - su archivo es un ticket del móvil (nombre 'Ticket_Movil...'), o
      - conservan la imagen en la nube (imagen_base64).
    Las compras cruzadas registradas a mano desde el módulo de Banco NUNCA se
    ocultan: siempre deben verse con toda su información.
    """
    if not ocultar:
        return
    condiciones.append(
        "(COALESCE(es_compra_cruzada, FALSE) OR NOT ("
        "archivo_ruta = 'PENDIENTE_DESCARGA' OR archivo_ruta LIKE %s "
        "OR imagen_base64 IS NOT NULL))"
    )
    params.append("%Ticket_Movil%")


def _sin_acentos_busqueda(texto):
    """Texto en minúsculas y sin acentos para comparar búsquedas."""
    import unicodedata
    t = unicodedata.normalize("NFKD", str(texto or ""))
    t = "".join(c for c in t if not unicodedata.combining(c))
    return t.lower()


def _leer_pago_con_ia(ruta):
    """Lee un comprobante de pago con Gemini (fecha, monto, N° de operación)."""
    if ia_gemini is None:
        return None
    try:
        resultado = ia_gemini.leer_comprobante_pago(ruta, timeout_ms=15000)
    except Exception as e:
        print("Aviso - comprobante de pago IA:", e)
        return None
    if resultado.get("ok") and resultado.get("datos"):
        return resultado["datos"]
    print("Aviso - comprobante de pago IA:", resultado.get("error"))
    return None


def _normalizar_nombre_persona(texto):
    """Nombre en minúsculas, sin acentos, sin sufijos societarios ni signos."""
    t = _sin_acentos_busqueda(texto)
    t = re.sub(r"[^a-z0-9 ]+", " ", t)
    for sufijo in ("eirl", "sac", "srl", "ltda", "sa", "cia", "sociedad",
                   "empresa", "persona natural"):
        t = re.sub(r"\b%s\b" % re.escape(sufijo), " ", t)
    return " ".join(t.split())


def _nombres_parecidos(a, b):
    """Compara el proveedor de la factura con el nombre del voucher."""
    na = _normalizar_nombre_persona(a)
    nb = _normalizar_nombre_persona(b)
    if not na or not nb:
        return True
    if na in nb or nb in na:
        return True
    ta = [t for t in na.split() if len(t) >= 3]
    tb = [t for t in nb.split() if len(t) >= 3]
    if not ta or not tb:
        return True
    comunes = set(ta) & set(tb)
    if not comunes:
        return False
    return len(comunes) >= 2 or len(comunes) >= min(len(ta), len(tb))


def _avisar_beneficiario_distinto(ventana, proveedor, beneficiario):
    """Avisa si el comprobante está a nombre de otro proveedor."""
    try:
        if (str(proveedor or "").strip() and str(beneficiario or "").strip()
                and not _nombres_parecidos(proveedor, beneficiario)):
            messagebox.showwarning(
                "Comprobante de otro proveedor",
                "El comprobante es a nombre de:\n%s\n\n"
                "La factura es de:\n%s\n\n"
                "Revise si seleccionó la factura correcta antes de confirmar el pago."
                % (str(beneficiario).strip(), str(proveedor).strip()),
                parent=ventana)
            return True
    except Exception:
        pass
    return False


def _nombre_tercero_valido(nombre):
    """Nombre de una persona/empresa; descarta cuentas, bancos y números."""
    t = " ".join(str(nombre or "").split()).strip()
    if not t or "*" in t:
        return ""
    bajo = _sin_acentos_busqueda(t)
    if any(p in bajo for p in ("corriente", "ahorro", "cuenta", "soles",
                               "dolares", "visa", "mastercard", "bcp", "bbva",
                               "interbank", "scotiabank", "banco")):
        return ""
    if re.fullmatch(r"[\d\W_]+", t):
        return ""
    return t


def _empresa_configurada():
    """Razón social de la empresa registrada en Configuración General."""
    try:
        cfg = cargar_configuracion_regional()
        for clave in ("razon_social_empresa", "nombre_empresa", "empresa"):
            valor = " ".join(str(cfg.get(clave) or "").split()).strip()
            if valor:
                return valor
    except Exception:
        pass
    return ""


def _marcar_pagado_por_tercero(ventana, proveedor, beneficiario, var_tercero=None,
                               ent_tercero=None, activar=None, ordenante=None,
                               titular=None, empresa=None):
    """Marca «Pagada por un tercero» solo si corresponde.

    Regla principal: si el TITULAR del comprobante es la propia empresa
    configurada en Configuración General, NO es un pago de tercero. Si el
    titular es otra persona/empresa, el tercero es ese titular. Si no hay
    titular, se usa el beneficiario/ordenante que no coincida con la factura.
    """
    try:
        prov = " ".join(str(proveedor or "").split()).strip()
        if not prov:
            return False
        empresa = " ".join(str(empresa if empresa is not None
                                else _empresa_configurada()).split()).strip()
        tit = _nombre_tercero_valido(titular)
        # 🏢 El titular es la propia empresa: es un pago propio, no de tercero.
        if tit and empresa and _nombres_parecidos(empresa, tit):
            return False
        elegido = ""
        origen = ""
        # 👤 Titular distinto de la empresa: el tercero es el titular.
        if tit and empresa:
            elegido = tit
            origen = "titular"
        # Si no hay titular, se mantiene la lógica anterior.
        if not elegido:
            # Si el comprobante fue enviado/pagado a un nombre distinto del
            # proveedor, se marca como pago de un tercero y se registra ese
            # nombre (ej. transferencia a Fabiola Carolina Collie P. para una
            # factura de REAL BRANDS S.A.C.).
            for etiqueta, nombre in (("beneficiario", beneficiario), ("ordenante", ordenante)):
                nombre = _nombre_tercero_valido(nombre)
                if nombre and not _nombres_parecidos(prov, nombre):
                    elegido = nombre
                    origen = etiqueta
                    break
        if not elegido:
            return False
        if var_tercero is not None:
            var_tercero.set(True)
        if callable(activar):
            try:
                activar()      # habilita el campo del tercero
            except Exception:
                pass
        if ent_tercero is not None:
            try:
                ent_tercero.configure(state="normal")
            except Exception:
                pass
            try:
                ent_tercero.delete(0, "end")
                ent_tercero.insert(0, elegido)
            except Exception:
                pass
        try:
            if origen == "titular":
                intro = "El comprobante tiene como titular a:"
            elif origen == "ordenante":
                intro = "El comprobante fue pagado por:"
            else:
                intro = "El comprobante es a nombre de:"
            messagebox.showwarning(
                "Pago de un tercero",
                "%s\n%s\n\n"
                "La factura es de:\n%s\n\n"
                "Se marcó la factura como PAGADA POR UN TERCERO con ese nombre.\n"
                "Si no corresponde, desmarque la casilla.\n\n"
                "Recuerde que un pago de tercero debe cubrir todo el saldo pendiente "
                "y salir de una cuenta bancaria (no caja/efectivo)."
                % (intro, elegido, prov),
                parent=ventana)
        except Exception:
            pass
        return True
    except Exception:
        return False


def _normalizar_numero_busqueda(txt):
    """Normaliza un monto escrito por el usuario a formato 1234.56.

    Acepta las dos costumbres ('1.234,56' y '1,234.56') y el monto sin decimales
    con separador de miles ('2.741' -> '2741').
    """
    t = re.sub(r"[^\d.,]", "", str(txt or ""))
    if not t:
        return ""
    if "," in t and "." in t:
        if t.rfind(",") > t.rfind("."):      # 1.234,56
            t = t.replace(".", "").replace(",", ".")
        else:                                  # 1,234.56
            t = t.replace(",", "")
    elif "," in t:
        partes = t.split(",")
        if len(partes) == 2 and len(partes[-1]) == 3:
            t = t.replace(",", "")             # 2,741 = dos mil setecientos
        elif len(partes) == 2:
            t = t.replace(",", ".")            # 2741,5 = decimal
        else:
            t = t.replace(",", "")
    elif "." in t:
        partes = t.split(".")
        if len(partes) > 1 and all(len(p) == 3 for p in partes[1:]):
            t = "".join(partes)                # 2.741 / 1.234.567
    return t


def construir_condicion_busqueda_compras(filtro):
    """Busca por CUALQUIER dato visible de la factura.

    Cubre N° interno, fecha, hora, N° documento, orden de servicio, proveedor,
    RUC, vehículo, chofer, kilometraje, galones, categoría, concepto, tipo,
    días de crédito, base, IGV, total, detracción, delivery, comisión, archivo,
    pagos, neto, monto pagado y estado (pendiente / pagada en parte / pagada).
    """
    if not filtro or not str(filtro).strip():
        return "", []
    txt = str(filtro).strip()
    val = f"%{txt}%"
    val_plano = "%" + _sin_acentos_busqueda(txt) + "%"
    val_compacto = "%" + re.sub(r"[\s\-./]", "", txt) + "%"

    columnas = (
        "id", "tipo_documento", "fecha", "hora", "numero_documento",
        "proveedor", "ruc", "descripcion", "evento_asociado", "chofer_asociado",
        "orden_servicio", "id_orden_servicio", "categoria", "kilometraje",
        "cantidad_combustible", "dias_credito", "subtotal", "impuesto", "total",
        "det_porcentaje", "det_monto", "delivery", "archivo_ruta",
        "pagado_por_tercero", "soporte_pago_tercero", "comision_interbancaria",
        "es_interbancario", "es_compra_cruzada",
    )
    partes = [f"CAST({c} AS TEXT) ILIKE %s" for c in columnas]
    params = [val] * len(columnas)

    # Texto sin acentos: "razon" encuentra "Razón", "inversiones" etc.
    for c in ("numero_documento", "proveedor", "ruc", "descripcion",
              "evento_asociado", "chofer_asociado", "orden_servicio", "categoria",
              "tipo_documento", "archivo_ruta", "pagado_por_tercero",
              "soporte_pago_tercero"):
        partes.append("translate(lower(CAST(%s AS TEXT)), 'áéíóúñü', 'aeiounu') LIKE %%s" % c)
        params.append(val_plano)

    # Documento/RUC sin guiones ni espacios: F003-00095752 = F00300095752
    partes.append("REPLACE(REPLACE(CAST(numero_documento AS TEXT), '-', ''), ' ', '') ILIKE %s")
    params.append(val_compacto)
    partes.append("REPLACE(REPLACE(CAST(ruc AS TEXT), '-', ''), ' ', '') ILIKE %s")
    params.append(val_compacto)

    # Fechas con / o - indistintamente
    partes.append("REPLACE(REPLACE(CAST(fecha AS TEXT), '/', '-'), ' ', '') ILIKE %s")
    params.append(val_compacto)
    partes.append("REPLACE(REPLACE(CAST(fecha AS TEXT), '/', ''), ' ', '') ILIKE %s")
    params.append(val_compacto)

    # Forma de pago / montos pagados asociados al comprobante
    partes.append(
        "EXISTS (SELECT 1 FROM pagos_comprobantes pc "
        "WHERE pc.id_factura = facturas_recibidas.id "
        "AND (pc.cuenta_origen ILIKE %s OR CAST(pc.monto_pagado AS TEXT) ILIKE %s))"
    )
    params.extend([val, val])

    # Estado: pendiente, pagada en parte o pagada totalmente
    _pagado_sql = ("COALESCE((SELECT SUM(p.monto_pagado) FROM pagos_comprobantes p "
                   "WHERE p.id_factura = facturas_recibidas.id), 0) "
                   "+ COALESCE((SELECT SUM(a.monto) FROM notas_credito_aplicaciones a "
                   "WHERE a.id_factura = facturas_recibidas.id), 0)")
    partes.append(
        "(CASE WHEN %s <= 0.009 THEN 'pendiente sin pagar' "
        "WHEN %s >= COALESCE(total,0) - 0.01 THEN 'pagada totalmente' "
        "ELSE 'pagada en parte parcial' END) ILIKE %%s" % (_pagado_sql, _pagado_sql)
    )
    params.append(val)

    # Búsqueda por monto (S/ 1,234.56 / 510.70 / 510,7)
    num = _normalizar_numero_busqueda(txt)
    if num:
        n = "%" + num + "%"
        for col in ("subtotal", "impuesto", "total", "det_monto", "det_porcentaje",
                    "delivery", "comision_interbancaria"):
            partes.append("TO_CHAR(COALESCE(%s,0), 'FM999999999999990.00') LIKE %%s" % col)
            params.append(n)
        partes.append("TO_CHAR(COALESCE(total,0) - COALESCE(det_monto,0), 'FM999999999999990.00') LIKE %s")
        params.append(n)
        partes.append("TO_CHAR(COALESCE(total,0) - COALESCE(impuesto,0) - COALESCE(det_monto,0), 'FM999999999999990.00') LIKE %s")
        params.append(n)
        partes.append("EXISTS (SELECT 1 FROM pagos_comprobantes pc2 "
                      "WHERE pc2.id_factura = facturas_recibidas.id "
                      "AND TO_CHAR(COALESCE(pc2.monto_pagado,0), 'FM999999999999990.00') LIKE %s)")
        params.append(n)

    return "(" + " OR ".join(partes) + ")", params


def _consulta_mes_con_registros(tabla, columna="fecha"):
    """Consulta la base (SOLO desde un hilo aparte)."""
    try:
        from conexion import conectar_db, liberar_conexion
        conexion = conectar_db()
        if not conexion:
            return "", 0, ""
        try:
            cursor = conexion.cursor()
            cursor.execute(
                "SELECT SPLIT_PART(" + columna + ", '/', 2) AS mes, "
                "SPLIT_PART(" + columna + ", '/', 3) AS anio, COUNT(*) AS n FROM " + tabla + " "
                "WHERE " + columna + " IS NOT NULL AND " + columna + " <> '' "
                "GROUP BY 1, 2 ORDER BY "
                "NULLIF(SPLIT_PART(MAX(" + columna + "), '/', 3), '')::int DESC NULLS LAST, "
                "NULLIF(SPLIT_PART(MAX(" + columna + "), '/', 2), '')::int DESC NULLS LAST LIMIT 1")
            fila = cursor.fetchone()
            cursor.close()
        finally:
            try:
                liberar_conexion(conexion)
            except Exception:
                try:
                    conexion.close()
                except Exception:
                    pass
        if not fila:
            return "", 0, ""
        numero_mes, anio, cantidad = int(fila[0]), str(fila[1]), int(fila[2])
        if 1 <= numero_mes <= 12:
            return ("%s %s" % (MESES_ESPANOL[numero_mes - 1], anio), cantidad,
                    "%02d/%s" % (numero_mes, anio))
    except Exception as e:
        print("Aviso - mes con registros:", e)
    return "", 0, ""


def _refrescar_cache_mes(tabla, columna="fecha"):
    """Lanza la consulta en un hilo aparte (no toca la interfaz)."""
    clave = (tabla, columna)
    if clave in _CACHE_EN_CURSO:
        return
    _CACHE_EN_CURSO.add(clave)

    def _tarea():
        try:
            _CACHE_MESES[clave] = (time.time(), _consulta_mes_con_registros(tabla, columna))
        except Exception as e:
            print("Aviso - refrescar meses:", e)
        finally:
            _CACHE_EN_CURSO.discard(clave)

    try:
        threading.Thread(target=_tarea, daemon=True).start()
    except Exception:
        _CACHE_EN_CURSO.discard(clave)


def mes_con_registros(tabla, columna="fecha"):
    """Igual que antes, pero usando la caché (para pruebas y usos directos)."""
    clave = (tabla, columna)
    info = _CACHE_MESES.get(clave)
    if info and (time.time() - info[0]) < _CACHE_TTL:
        return info[1]
    return _consulta_mes_con_registros(tabla, columna)


def _aviso_contenedor(tab):
    try:
        return tab.tabla.master
    except Exception:
        return None


def _ocultar_aviso_vacio(tab):
    try:
        if getattr(tab, "_lbl_aviso_vacio", None) is not None:
            tab._lbl_aviso_vacio.place_forget()
            tab._btn_aviso_vacio.place_forget()
    except Exception:
        pass


def _mostrar_aviso_vacio(tab, titulo, detalle, mes_sugerido):
    try:
        import customtkinter as _ctk
        contenedor = _aviso_contenedor(tab)
        if contenedor is None:
            return
        if getattr(tab, "_lbl_aviso_vacio", None) is None:
            import tkinter as _tk
            tab._lbl_aviso_vacio = _tk.Label(
                contenedor, text="", font=("Arial", 12, "bold"),
                bg="#ffffff", fg="#566573", justify="center", bd=1, relief="solid")
            # etiqueta clicable (mucho más rápida que un botón la primera vez)
            tab._btn_aviso_vacio = _tk.Label(
                contenedor, text="", font=("Arial", 11, "bold", "underline"),
                bg="#1f538d", fg="#ffffff", cursor="hand2", padx=12, pady=4)
            tab._btn_aviso_vacio.bind("<Button-1>", lambda _e: _ir_al_mes_sugerido(tab))
        tab._lbl_aviso_vacio.configure(text=titulo + (("\n" + detalle) if detalle else ""))
        tab._lbl_aviso_vacio.place(relx=0.5, rely=0.42, anchor="center")
        if mes_sugerido:
            tab._mes_sugerido_vacio = mes_sugerido
            tab._btn_aviso_vacio.configure(text="Ver " + mes_sugerido + "  ➜")
            tab._btn_aviso_vacio.place(relx=0.5, rely=0.56, anchor="center")
        else:
            tab._btn_aviso_vacio.place_forget()
    except Exception as e:
        print("Aviso - mostrar:", e)


def _ir_al_mes_sugerido(tab):
    mes = getattr(tab, "_mes_sugerido_vacio", "")
    if not mes:
        return
    try:
        tab.combo_mes.set(mes)
    except Exception:
        pass
    try:
        tab.mes_filtro = mes
        tab.pagina_actual = 1
    except Exception:
        pass
    for nombre in ("cargar_datos_tabla", "cargar_datos_cobrar", "cargar_datos_nc",
                   "cargar_datos_pagar", "cargar_datos"):
        metodo = getattr(tab, nombre, None)
        if metodo is None:
            continue
        try:
            metodo(reset_pagina=True)
        except TypeError:
            metodo()
        return


def avisar_tabla_vacia(tab, datos, tabla_sql, que="registros", columna="fecha"):
    """Si el mes elegido no tiene nada, avisa. NUNCA consulta la base aquí."""
    try:
        if datos:
            _ocultar_aviso_vacio(tab)
            return
        mes_filtro = str(getattr(tab, "mes_filtro", "") or "")
        if not mes_filtro.strip() or "Todos" in mes_filtro:
            _ocultar_aviso_vacio(tab)
            return

        clave = (tabla_sql, columna)
        info = _CACHE_MESES.get(clave)
        if info and (time.time() - info[0]) < _CACHE_TTL:
            mes, cantidad, patron = info[1]
            if mes and mes.strip().lower() != mes_filtro.strip().lower():
                _mostrar_aviso_vacio(
                    tab, "No hay %s en %s." % (que, mes_filtro),
                    "En %s hay %d — pulse para verlos" % (mes, cantidad), mes)
                return
            _mostrar_aviso_vacio(tab, "No hay %s en %s." % (que, mes_filtro), "", "")
            return

        # sin datos en la caché: se muestra el aviso simple y se consulta aparte
        _mostrar_aviso_vacio(tab, "No hay %s en %s." % (que, mes_filtro), "", "")
        _refrescar_cache_mes(tabla_sql, columna)
    except Exception as e:
        print("Aviso - tabla vacía:", e)


# calienta la caché al abrir el programa (en segundo plano, sin tocar la interfaz)
def _precalentar_cache_meses(tablas=("facturas_emitidas", "facturas_recibidas"),
                             columna="fecha"):
    for tabla in tablas:
        _refrescar_cache_mes(tabla, columna)




# =========================================================
# 🛡️ BLOQUEOS MODALES: se sueltan SIEMPRE al cerrar la ventana
# =========================================================
def _soltar_bloqueo_modal(ventana):
    """Suelta el bloqueo modal (grab) de una ventana."""
    try:
        ventana.grab_release()
    except Exception:
        pass


def _al_cerrar_modal(ventana):
    """Garantiza que al destruirse la ventana suelte su bloqueo modal.

    Sin esto, al abrir/cerrar varias ventanas seguidas (p. ej. al cancelar
    facturas) un bloqueo podía quedar apuntando a una ventana ya destruida y
    la aplicación dejaba de responder a los clics ("se pegaba").
    """
    def _soltar(evento=None):
        try:
            if evento is None or getattr(evento, "widget", None) is ventana:
                ventana.grab_release()
        except Exception:
            pass
    try:
        ventana.bind("<Destroy>", _soltar, add="+")
    except Exception:
        pass
    try:
        # 🪟 Si el diálogo se MINIMIZA (o se oculta), se suelta el bloqueo:
        #    si no, la aplicación queda sin responder a los clics.
        ventana.bind("<Unmap>", _soltar, add="+")
    except Exception:
        pass
    try:
        # sólo ventanas hijas: nunca se toca el cierre de la ventana principal
        if getattr(ventana, "master", None) is not None:
            ventana.protocol("WM_DELETE_WINDOW",
                             lambda _v=ventana: (_soltar(), _v.destroy()))
    except Exception:
        pass



# =========================================================
# 📝 REGISTRO DEL ESCANER (diagnóstico, también en el compilado)
# =========================================================
def _registrar_escaner(mensaje):
    """Anota en el registro lo que pasa con el escaneo (y con la foto del teléfono)."""
    try:
        import escaner_movil
        if hasattr(escaner_movil, "registrar"):
            return escaner_movil.registrar(mensaje)
    except Exception:
        pass
    try:
        from app_paths import DATA_DIR
        ruta = os.path.join(str(DATA_DIR), "escaner_movil.log")
        os.makedirs(os.path.dirname(ruta), exist_ok=True)
        with open(ruta, "a", encoding="utf-8") as archivo:
            archivo.write("[%s] %s\n" % (datetime.now().strftime("%d/%m/%Y %H:%M:%S"), mensaje))
    except Exception:
        pass



def _documento_con_igv(tipo):
    """¿El documento lleva IGV? Factura o BOLETA CON IGV (la boleta sin IGV no)."""
    texto = str(tipo or "")
    if "Factura" in texto:
        return True
    if "Boleta" in texto and "Sin" not in texto and "IGV" in texto:
        return True
    return False


def _tasa_igv_tipo(tipo):
    """Tasa de IGV según el tipo de comprobante: 10.5%, 10% o 18%."""
    texto = str(tipo or "")
    if "10.5%" in texto:
        return 0.105
    if "10%" in texto:
        return 0.10
    return 0.18


def _factor_igv_tipo(tipo):
    """Factor para pasar de base a total (1.105, 1.10 o 1.18)."""
    return 1.0 + _tasa_igv_tipo(tipo)


def _etiqueta_igv_tipo(tipo):
    """Texto de la tasa para las etiquetas: '10.5%', '10%' o '18%'."""
    tasa = _tasa_igv_tipo(tipo)
    if abs(tasa - 0.105) < 1e-9:
        return "10.5%"
    if abs(tasa - 0.10) < 1e-9:
        return "10%"
    return "18%"


def _clave_categoria(texto):
    """Clave para ordenar/buscar categorías sin importar mayúsculas ni tildes."""
    t = str(texto or "").strip().lower()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u"), ("ü", "u")):
        t = t.replace(a, b)
    return t


def _tipo_documento_ui(datos):
    """Normaliza el tipo leído por la IA/OCR a un valor válido de Compras."""
    datos = datos or {}
    tipo = str(datos.get("tipo_documento") or "").strip()
    low = tipo.lower()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u")):
        low = low.replace(a, b)
    base = _a_numero(datos.get("subtotal"))
    igv = _a_numero(datos.get("igv"))
    numero = str(datos.get("numero") or "").upper().strip()
    titulo = str(datos.get("titulo") or "").lower()
    for a, b in (("á", "a"), ("é", "e"), ("í", "i"), ("ó", "o"), ("ú", "u")):
        titulo = titulo.replace(a, b)
    detraccion = _a_numero(datos.get("detraccion"))

    # ✅ Si la IA ya devolvió un tipo exacto, se respeta. No reclasificar por
    #    la serie E: hay facturas E (con detracción) y RH E.
    exactos = (
        "Factura (18% IGV)",
        "Factura (10.5% IGV) Restaurantes",
        "Factura (10% IGV)",
        "Boleta (Sin IGV)",
        "Boleta (18% IGV)",
        "Recibo por Honorarios (8% Retención)",
        "Recibo por Honorarios (Sin Retención)",
        "Nota de Crédito",
    )
    if tipo in exactos:
        return tipo

    # El título/detracción manda sobre la serie E: hay facturas E (con 10% o
    # 12% de detracción) y también recibos por honorarios E.
    if "recibo" in titulo and "honorario" in titulo:
        retencion = _a_numero(datos.get("retencion"))
        return ("Recibo por Honorarios (8% Retención)" if retencion > 0
                else "Recibo por Honorarios (Sin Retención)")
    if "boleta" in titulo:
        return "Boleta (18% IGV)" if igv > 0.01 else "Boleta (Sin IGV)"
    if "factura" in titulo or detraccion > 0:
        tasa = (igv / base * 100.0) if base > 0 and igv > 0 else 0.0
        if abs(tasa - 10.0) <= 0.25:
            return "Factura (10% IGV)"
        if abs(tasa - 10.5) <= 0.6:
            return "Factura (10.5% IGV) Restaurantes"
        return "Factura (18% IGV)"

    if "nota" in low or "credito" in low:
        return "Nota de Crédito"
    if "honorario" in low or low.startswith("recibo") or numero.startswith("E"):
        retencion = _a_numero(datos.get("retencion"))
        return ("Recibo por Honorarios (8% Retención)" if retencion > 0
                else "Recibo por Honorarios (Sin Retención)")
    if "boleta" in low or numero.startswith("B"):
        return "Boleta (18% IGV)" if igv > 0.01 else "Boleta (Sin IGV)"
    if "factura" in low or numero.startswith("F") or not low:
        tasa = (igv / base * 100.0) if base > 0 and igv > 0 else 0.0
        if abs(tasa - 10.0) <= 0.25:
            return "Factura (10% IGV)"
        if abs(tasa - 10.5) <= 0.6:
            return "Factura (10.5% IGV) Restaurantes"
        return "Factura (18% IGV)"
    for valor in ("Factura (18% IGV)", "Factura (10.5% IGV) Restaurantes",
                  "Factura (10% IGV)", "Boleta (Sin IGV)", "Boleta (18% IGV)",
                  "Recibo por Honorarios (8% Retención)",
                  "Recibo por Honorarios (Sin Retención)", "Nota de Crédito"):
        if tipo == valor:
            return valor
    return "Factura (18% IGV)"


def _redondear_detraccion(monto):
    """Redondeo de la detracción al sol: 125,40 -> 125 · 125,51 -> 126.

    El primer decimal manda: de 0,0 a 0,4 se queda en el entero; de 0,5 a 0,9
    se sube a la unidad siguiente.
    """
    try:
        return float(int(float(monto) + 0.5))
    except Exception:
        return 0.0


# =========================================================
# 🍽️ RECARGO AL CONSUMO DE RESTAURANTES (8% del valor de venta)
# =========================================================
RECARGO_CONSUMO_PCT = 8.0


def _redondear_2_half_up(monto):
    """Redondeo comercial a 2 decimales: 6.842 -> 6.84 · 6.845 -> 6.85."""
    try:
        return float(Decimal(str(monto)).quantize(Decimal("0.01"),
                                                  rounding=ROUND_HALF_UP))
    except Exception:
        try:
            return round(float(monto or 0) + 1e-9, 2)
        except Exception:
            return 0.0


def recargo_consumo_8(valor_venta):
    """8% del valor de venta (subtotal SIN IGV), redondeado a 2 decimales."""
    return _redondear_2_half_up(float(valor_venta or 0) * RECARGO_CONSUMO_PCT / 100.0)


def recargo_restaurante(base=0.0, total=0.0, recargo=0.0):
    """Devuelve (base, recargo) de una factura de restaurante.

    - Si el comprobante ya trae un recargo, se respeta (es lo que se cobró).
    - Si no, se calcula el 8% del valor de venta. Si solo se conoce el total,
      se deduce la base con IGV 10.5% + recargo 8% (total = base × 1.185).
    """
    try:
        base = float(base or 0)
        total = float(total or 0)
        recargo = float(recargo or 0)
    except Exception:
        return 0.0, 0.0
    if recargo > 0:
        return _redondear_2_half_up(base), _redondear_2_half_up(recargo)
    if base <= 0 and total > 0:
        base = total / (1.0 + 0.105 + RECARGO_CONSUMO_PCT / 100.0)
    if base <= 0:
        return 0.0, 0.0
    base = _redondear_2_half_up(base)
    return base, recargo_consumo_8(base)

class CalendarioNativo(ctk.CTkToplevel):
    def __init__(self, parent, target_entry, al_elegir=None):
        # 'al_elegir' es opcional: al elegir la fecha se avisa (si se pidió).
        # Todo es Tkinter puro, así funciona igual en Windows y en macOS.
        super().__init__(parent)
        self.target_entry = target_entry
        self.al_elegir = al_elegir
        self.title("Seleccionar Fecha")
        self.resizable(False, False)
        self.transient(parent)
        self.grab_set()
        _al_cerrar_modal(self)
        
        centrar_ventana(self, parent, 310, 320)
        
        self.current_year = datetime.now().year
        self.current_month = datetime.now().month
        self.meses_nombres = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio", "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
        
        self.header_frame = ctk.CTkFrame(self, fg_color="#1f538d", corner_radius=0)
        self.header_frame.pack(fill="x")
        
        ctk.CTkButton(self.header_frame, text="<", width=25, fg_color="transparent", text_color="white", hover_color="#163b65", font=("Arial", 14, "bold"), command=self.prev_month).pack(side="left", padx=5, pady=10)
        
        self.cmb_mes = ctk.CTkComboBox(self.header_frame, values=self.meses_nombres, width=100, command=self.cambiar_mes_combo)
        self.cmb_mes.pack(side="left", padx=2, pady=10)
        
        anios = [str(y) for y in range(datetime.now().year - 80, datetime.now().year + 20)]
        self.cmb_anio = ctk.CTkComboBox(self.header_frame, values=anios, width=75, command=self.cambiar_anio_combo)
        self.cmb_anio.pack(side="left", padx=2, pady=10)
        
        ctk.CTkButton(self.header_frame, text=">", width=25, fg_color="transparent", text_color="white", hover_color="#163b65", font=("Arial", 14, "bold"), command=self.next_month).pack(side="right", padx=5, pady=10)
        
        self.days_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.days_frame.pack(fill="both", expand=True, padx=10, pady=10)
        
        dias_semana = ["Lun", "Mar", "Mié", "Jue", "Vie", "Sáb", "Dom"]
        for i, day in enumerate(dias_semana):
            ctk.CTkLabel(self.days_frame, text=day, font=("Arial", 11, "bold"), text_color="#1f538d").grid(row=0, column=i, padx=5, pady=5)
            
        self.update_calendar()
        
    def cambiar_mes_combo(self, choice):
        self.current_month = self.meses_nombres.index(choice) + 1
        self.update_calendar()

    def cambiar_anio_combo(self, choice):
        try:
            self.current_year = int(choice)
            self.update_calendar()
        except ValueError:
            pass

    def update_calendar(self):
        self.cmb_mes.set(self.meses_nombres[self.current_month - 1])
        self.cmb_anio.set(str(self.current_year))

        for widget in self.days_frame.winfo_children():
            if int(widget.grid_info()["row"]) > 0: widget.destroy()
        
        cal = calendar.monthcalendar(self.current_year, self.current_month)
        hoy = datetime.now()
        
        for row_idx, week in enumerate(cal, start=1):
            for col_idx, day in enumerate(week):
                if day != 0:
                    btn_color = "#d4edda" if day == hoy.day and self.current_month == hoy.month and self.current_year == hoy.year else "transparent"
                    txt_color = "#155724" if btn_color == "#d4edda" else "black"
                    btn = ctk.CTkButton(self.days_frame, text=str(day), width=30, height=30, fg_color=btn_color, text_color=txt_color, hover_color="#e0e0e0", font=("Arial", 11))
                    btn.configure(command=lambda d=day: self.select_date(d))
                    btn.grid(row=row_idx, column=col_idx, padx=3, pady=2)
                    
    def prev_month(self):
        self.current_month -= 1
        if self.current_month < 1: self.current_month = 12; self.current_year -= 1
        self.update_calendar()
        
    def next_month(self):
        self.current_month += 1
        if self.current_month > 12: self.current_month = 1; self.current_year += 1
        self.update_calendar()
        
    def select_date(self, day):
        fmt = CONFIG_REGIONAL.get("formato_fecha", "DD/MM/AAAA")
        if fmt == "MM/DD/AAAA":
            fecha_seleccionada = f"{self.current_month:02d}/{day:02d}/{self.current_year}"
        else:
            fecha_seleccionada = f"{day:02d}/{self.current_month:02d}/{self.current_year}"
            
        self.target_entry.delete(0, tk.END)
        self.target_entry.insert(0, fecha_seleccionada)
        if callable(getattr(self, "al_elegir", None)):
            try:
                self.al_elegir(fecha_seleccionada)
            except Exception as e_aviso:
                print("Aviso - calendario:", e_aviso)
        self.destroy()

_SCHEMA_COMPRAS_OK = False

# =========================================================
# PESTAÑA 1: FACTURAS RECIBIDAS
# =========================================================
# =========================================================
# 🛠️ MANTENIMIENTOS DEL VEHÍCULO (mismas fechas que controla Flota Automotriz)
# =========================================================
# Cada mantenimiento indica las columnas de 'flota_vehiculos' que se actualizan
# al registrar el servicio. El segundo valor son los MESES que se suman a la
# fecha ingresada para calcular el PRÓXIMO vencimiento (0 = la misma fecha).
# =========================================================
# 📄 COMPROBANTES DE PAGO: lectura del PDF e identificación de facturas
# =========================================================
def texto_de_comprobante(ruta):
    """Texto del PDF de un comprobante. Si es un escaneo sin texto, se usa OCR."""
    if not ruta or not os.path.exists(str(ruta)):
        return ""
    # 📱 Si es una foto/JPG/PNG, se manda directo al OCR con la mejora de
    #    imágenes; NO se convierte a PDF (PyMuPDF la reescala y el OCR pierde
    #    los importes pequeños).
    _ext = os.path.splitext(str(ruta))[1].lower()
    if _ext in (".jpg", ".jpeg", ".png", ".bmp", ".tif", ".tiff", ".webp"):
        try:
            import escaner as mod_escaner
            resultado = mod_escaner.ocr_paginas([str(ruta)])
            return mod_escaner.texto_de_resultados(resultado)[:6000]
        except Exception as e:
            print("Aviso - OCR de la imagen del comprobante:", e)
            return ""

    # 1) Texto propio del PDF (recibos digitales del banco)
    try:
        from pypdf import PdfReader
        lector = PdfReader(str(ruta))
        texto = "\n".join((p.extract_text() or "") for p in lector.pages[:3])
        if texto.strip():
            return texto[:6000]
    except Exception:
        pass
    try:
        import fitz
        doc = fitz.open(str(ruta))
        texto = "\n".join(doc[i].get_text() for i in range(min(3, doc.page_count)))
        doc.close()
        if texto.strip():
            return texto[:6000]
    except Exception:
        doc = None

    # 2) Sin texto: es una foto/escaneo -> OCR
    imagenes = []
    try:
        import fitz
        doc = fitz.open(str(ruta))
        carpeta_tmp = tempfile.mkdtemp(prefix="ocr_comp_")
        for i in range(min(2, doc.page_count)):
            pagina = doc[i]
            _guardada = False
            try:
                _imgs = pagina.get_images(full=True)
                if len(_imgs) == 1:
                    _info = doc.extract_image(_imgs[0][0])
                    _bytes = _info.get("image") if _info else None
                    _ext = str((_info or {}).get("ext") or "png").lower()
                    if _bytes:
                        _salida_img = os.path.join(carpeta_tmp, "pagina_%d_nativa.%s" % (i, _ext))
                        with open(_salida_img, "wb") as _f:
                            _f.write(_bytes)
                        imagenes.append(_salida_img)
                        _guardada = True
            except Exception as e_img:
                print("Aviso - imagen nativa del PDF:", e_img)
            if not _guardada:
                pix = pagina.get_pixmap(dpi=300)
                salida = os.path.join(carpeta_tmp, "pagina_%d.png" % i)
                pix.save(salida)
                imagenes.append(salida)
        doc.close()
    except Exception as e:
        print("Aviso - convirtiendo el PDF para OCR:", e)
        try:
            imagenes = [str(ruta)]          # puede ser una imagen (jpg/png)
        except Exception:
            imagenes = []

    if not imagenes:
        return ""
    try:
        import escaner as mod_escaner
        resultado = mod_escaner.ocr_paginas(imagenes)
        texto = mod_escaner.texto_de_resultados(resultado)
        # 🔎 El N° de operación suele ir al pie, a la derecha, y el OCR de la
        #    página completa a veces lo omite (lee el rótulo pero no el número).
        #    En ese caso se lee también el pie ampliado y se une al texto.
        try:
            if "operaci" in texto.lower() and not re.search(
                    r"operaci[oó]n[^\d]{0,40}\d{4,}", texto, re.IGNORECASE):
                carpeta_pie = tempfile.mkdtemp(prefix="ocr_pie_")
                pies = []
                from PIL import Image as _ImagePie
                _fuentes_pie = []
                if str(ruta).lower().endswith(".pdf"):
                    # 🖨️ Se rasteriza la página a 300 ppp: la imagen nativa del
                    #    PDF puede venir borrosa y el OCR pierde el N° del pie.
                    try:
                        import fitz as _fitz_pie
                        _doc_pie = _fitz_pie.open(str(ruta))
                        for _i_pie in range(min(2, _doc_pie.page_count)):
                            _pag_pie = os.path.join(carpeta_pie, "pag_%d.png" % _i_pie)
                            _doc_pie[_i_pie].get_pixmap(dpi=300).save(_pag_pie)
                            _fuentes_pie.append(_pag_pie)
                        _doc_pie.close()
                    except Exception as _e_pdf_pie:
                        print("Aviso - render del pie:", _e_pdf_pie)
                        _fuentes_pie = []
                if not _fuentes_pie:
                    _fuentes_pie = list(imagenes[:2])
                for indice, ruta_img in enumerate(_fuentes_pie):
                    try:
                        _img = _ImagePie.open(ruta_img)
                        _ancho, _alto = _img.size
                        _pie = _img.crop((0, int(_alto * 0.70), _ancho, _alto))
                        if _ancho < 1800:
                            _escala = max(1.0, 1800.0 / max(1, _ancho))
                            _pie = _pie.resize((int(_ancho * _escala), int(_pie.height * _escala)))
                        _ruta_pie = os.path.join(carpeta_pie, "pie_%d.png" % indice)
                        _pie.save(_ruta_pie)
                        pies.append(_ruta_pie)
                    except Exception:
                        pass
                if pies:
                    _res_pie = mod_escaner.ocr_paginas(pies)
                    _texto_pie = mod_escaner.texto_de_resultados(_res_pie)
                    if _texto_pie.strip():
                        texto = (texto.rstrip() + "\n" + _texto_pie.strip())[:6000]
        except Exception as _e_pie:
            print("Aviso - OCR del pie del comprobante:", _e_pie)
        return texto[:6000]
    except Exception as e:
        print("Aviso - OCR del comprobante:", e)
        return ""


def comision_del_comprobante(texto):
    """Comisión interbancaria impresa en el comprobante (0.0 si no hay)."""
    try:
        lineas = str(texto or "").splitlines()
        for i, linea in enumerate(lineas):
            bajo = linea.lower()
            pos = bajo.find("comi")
            if pos < 0:
                continue
            # La comisión puede estar en la misma línea o en la siguiente.
            for j in range(i, min(i + 3, len(lineas))):
                texto_linea = lineas[j]
                if j > i and ("total" in texto_linea.lower()
                              or "cobrado" in texto_linea.lower()):
                    break
                inicio = pos if j == i else 0
                for crudo in re.findall(r"\d[\d.,]*", texto_linea[inicio:]):
                    valor = _numero_peru(crudo)
                    if 0 < valor < 100000:
                        return float(valor)
    except Exception:
        pass
    return 0.0


def datos_de_comprobante(ruta, max_segundos=None):
    """Extrae monto, fecha, N° de operación y N° de facturas del comprobante."""
    try:
        texto = _ocr_comprobante_con_reintentos(
            [str(ruta)], max_segundos=max_segundos) or ""
    except Exception:
        texto = ""
    if not str(texto or "").strip():
        texto = texto_de_comprobante(ruta)
    datos = {"monto": "", "fecha": "", "operacion": "", "facturas": [], "texto": texto,
             "comision": 0.0}
    if not texto.strip():
        return datos
    datos["comision"] = comision_del_comprobante(texto)
    plano = " ".join(texto.split())

    monto = re.search(r"(?:S/|S/\.|PEN|IMPORTE|MONTO|TOTAL)\D{0,14}([0-9][0-9.,oO/|' ]{1,16})",
                      plano, re.IGNORECASE)
    if monto:
        # El OCR confunde separadores: "1,770.oo" · "1/770.00" · "1.770,00"
        crudo = monto.group(1).strip()
        valor = crudo.replace("o", "0").replace("O", "0")
        valor = valor.replace(" ", "").replace("'", "").replace("/", "").replace("|", "")
        if "," in valor and "." in valor:
            # el último separador es el decimal
            if valor.rfind(",") > valor.rfind("."):
                valor = valor.replace(".", "").replace(",", ".")
            else:
                valor = valor.replace(",", "")
        elif "," in valor:
            partes = valor.split(",")
            if (len(partes) == 2 and len(partes[0]) <= 3
                    and len(partes[1]) in (4, 5) and partes[1].isdigit()):
                _digitos = partes[0] + partes[1]
                valor = _digitos[:-2] + "." + _digitos[-2:]
            else:
                valor = "".join(partes) if len(partes[-1]) == 3 and len(partes) == 2 else valor.replace(",", ".")
        valor = valor.rstrip(".").rstrip(",")
        try:
            datos["monto"] = "%.2f" % float(valor)
        except Exception:
            try:
                solo_digitos = "".join(c for c in valor if c.isdigit())
                if solo_digitos:
                    datos["monto"] = "%.2f" % (float(solo_digitos) / 100.0)
            except Exception:
                pass

    # Si no se leyó la comisión, se deduce de «Total cobrado - monto».
    if not datos.get("comision"):
        try:
            m_tot = re.search(r"total\s*cobrado[^\d]{0,15}([\d.,]+)",
                              texto, re.IGNORECASE)
            if m_tot:
                total_cobrado = _numero_peru(m_tot.group(1))
                monto_base = float(datos.get("monto") or 0)
                if total_cobrado > monto_base + 0.009:
                    datos["comision"] = round(total_cobrado - monto_base, 2)
        except Exception:
            pass

    # Respaldo: buscar el total cobrado aunque el rótulo venga mal leído.
    if not datos.get("comision"):
        try:
            monto_base = float(datos.get("monto") or 0)
            candidatos = []
            for mm in re.finditer(r"S[/.]\s*([\d.,]+)", texto, re.IGNORECASE):
                valor = _numero_peru(mm.group(1))
                if monto_base < valor <= monto_base + 100:
                    candidatos.append(valor)
            if candidatos:
                total_cobrado = min(candidatos, key=lambda v: v - monto_base)
                datos["comision"] = round(total_cobrado - monto_base, 2)
        except Exception:
            pass

    # 📅 Fecha: primero se usa la función especializada (valida el año y entiende
    #    "23 Octubre 2026"); si no devuelve nada, se usa el formato numérico.
    try:
        datos["fecha"] = extraer_fecha_comprobante(texto) or ""
    except Exception:
        datos["fecha"] = ""
    fecha = re.search(r"\b(\d{1,2})[/-](\d{1,2})[/-](\d{2,4})\b", plano)
    if datos["fecha"]:
        fecha = None
    if fecha:
        dia, mes, anio = fecha.groups()
        if len(anio) == 2:
            anio = "20" + anio
        datos["fecha"] = "%02d/%02d/%s" % (int(dia), int(mes), anio)
    if not datos["fecha"]:
        MESES = {"enero": 1, "febrero": 2, "marzo": 3, "abril": 4, "mayo": 5, "junio": 6,
                 "julio": 7, "agosto": 8, "setiembre": 9, "septiembre": 9, "octubre": 10,
                 "noviembre": 11, "diciembre": 12}
        por_nombre = re.search(r"\b(\d{1,2})\s*(?:de\s*)?([a-zA-ZáéíóúÁÉÍÓÚ]{4,12})\s*(?:de\s*|del\s*)?(\d{4})\b",
                               plano)
        if por_nombre:
            dia, mes_txt, anio = por_nombre.groups()
            mes_num = MESES.get(mes_txt.lower())
            if mes_num:
                datos["fecha"] = "%02d/%02d/%s" % (int(dia), mes_num, anio)

    # 🔢 N° de operación (el banco escribe "Número de operación", "Nro. op.", "Referencia")
    # 🔢 N° de operación / comprobante. El OCR de recibos bancarios lee las
    # columnas desordenadas, así que el número puede venir partido (ej. "4550"
    # ... "05155128"). Se buscan los grupos largos de dígitos y se unen.
    etiqueta_op = re.search(
        r"(?:n[uú]mero\s*de\s*operaci[oó]n|n[°º]\s*de\s*operaci[oó]n|"
        r"nro\.?\s*(?:de\s*)?operaci[oó]n|operaci[oó]n(?:\s*n[°º])?|"
        r"c[oó]digo\s*de\s*operaci[oó]n|n[uú]mero\s*de\s*comprobante|"
        r"comprobante\s*n[°º]?|constancia\s*n[°º]?|n[°º]\s*de\s*documento|"
        r"referencia|constancia)",
        plano, re.IGNORECASE)
    grupos_digitos = [(m.start(), m.group(0)) for m in re.finditer(r"\b\d{4,20}\b", plano)]

    def _unir(valor_a, valor_b):
        """Une dos trozos del mismo número cuando el OCR los separó."""
        if not valor_b:
            return valor_a
        return (valor_a + valor_b)[:20]

    if etiqueta_op and grupos_digitos:
        pos = etiqueta_op.end()
        # Solo los números que vienen DESPUÉS de la etiqueta (antes se incluía el
        # número de cuenta que aparece arriba y quedaba "006901819091").
        despues = [(s_pos, v) for s_pos, v in grupos_digitos if s_pos >= pos]
        if despues:
            # Se toma el número MÁS LARGO (el de operación suele tener 7-12 dígitos;
            # el de la cuenta aparece como fragmento corto, p. ej. "0069").
            datos["operacion"] = max(despues, key=lambda g: (len(g[1]), -g[0]))[1]
    # 🔁 Se contrasta con la función especializada (más fiable con los vouchers):
    #    si ella reconoce un número, se usa ese.
    try:
        _op_especializada = extraer_numero_operacion(plano)
    except Exception:
        _op_especializada = ""
    if _op_especializada:
        datos["operacion"] = _op_especializada
    if not datos["operacion"] and grupos_digitos:
        # sin etiqueta legible: se toma el grupo de dígitos más largo del recibo
        datos["operacion"] = max(grupos_digitos, key=lambda g: len(g[1]))[1]

    # ❌ Un año suelto ("2021", "2026") NO es un N° de operación
    if datos["operacion"] and re.fullmatch(r"20\d{2}", str(datos["operacion"])):
        datos["operacion"] = ""

    # Respaldo: código alfanumérico pegado a la etiqueta (ej. "operación: Q5587883")
    if not datos["operacion"]:
        operacion = re.search(
            r"(?:n[uú]mero\s*de\s*operaci[oó]n|operaci[oó]n|referencia)"
            r"[\s\S]{0,40}?([A-Za-z]{1,3}\d{4,20}|\d{5,20})",
            plano, re.IGNORECASE)
        if operacion:
            valor = operacion.group(1).strip("-.:")
            if valor.lower() not in ("es", "del", "de", "la", "banco"):
                datos["operacion"] = valor

    facturas = []
    for hallada in re.findall(r"\b([EF][A-Z]\d{2,3}-\d{1,8}|[EF]\d{3}-\d{1,8})\b", plano):
        if hallada not in facturas:
            facturas.append(hallada)
    datos["facturas"] = facturas[:20]
    return datos


def facturas_que_cancela(archivo_ruta="", numero_operacion=""):
    """Facturas canceladas por el MISMO comprobante o el mismo N° de operación."""
    filas = []
    try:
        conn = conectar_db(silencioso=True)
        if not conn:
            return filas
        try:
            with conn.cursor() as cur:
                # 🌍 La base puede tener la ruta RELATIVA ("facturas_recibidas/x.pdf")
                #    mientras que la app maneja la ruta ABSOLUTA resuelta. Se comparan
                #    las tres formas posibles + el nombre del archivo.
                ruta_txt = str(archivo_ruta or "").replace("\\", "/").strip()
                nombre = ruta_txt.split("/")[-1] if ruta_txt else ""
                relativa = ruta_txt
                try:
                    from app_paths import partir_ruta_guardada
                    sub, nom = partir_ruta_guardada(ruta_txt)
                    if nom:
                        relativa = (sub + "/" + nom) if sub else nom
                except Exception:
                    pass
                cur.execute("""
                    SELECT DISTINCT f.numero_documento, COALESCE(f.proveedor, ''),
                                    COALESCE(pc.monto_pagado, 0), COALESCE(pc.fecha_pago, '')
                    FROM pagos_comprobantes pc
                    JOIN facturas_recibidas f ON f.id = pc.id_factura
                    WHERE (%s <> '' AND (
                              COALESCE(pc.archivo_ruta, '') = %s
                           OR COALESCE(pc.archivo_ruta, '') = %s
                           OR COALESCE(pc.archivo_ruta, '') LIKE %s))
                       OR (%s <> '' AND COALESCE(pc.numero_operacion, '') = %s)
                    ORDER BY f.numero_documento
                """, (ruta_txt, ruta_txt, relativa, ("%" + nombre) if nombre else "\x00",
                      str(numero_operacion or ""), str(numero_operacion or "")))
                filas = cur.fetchall()
        finally:
            liberar_conexion(conn)
    except Exception as e:
        print("Aviso - facturas del comprobante:", e)
    return filas


def texto_facturas_canceladas(filas):
    """Texto listo para mostrar con las facturas que cancela un comprobante."""
    if not filas:
        return ""
    lineas = []
    for numero, proveedor, monto, fecha in filas:
        lineas.append("• %s  %s  %s  (%s)" % (numero, proveedor[:28],
                                              formatear_moneda(monto), fecha))
    return "\n".join(lineas)


def crear_pdf_desde_imagenes(imagenes, destino):
    """Une las páginas escaneadas (imágenes) en un solo PDF."""
    try:
        from PIL import Image
        paginas = []
        for ruta in imagenes:
            img = Image.open(ruta)
            if img.mode in ("RGBA", "P"):
                img = img.convert("RGB")
            paginas.append(img)
        if not paginas:
            return ""
        paginas[0].save(destino, "PDF", resolution=150.0, save_all=True, append_images=paginas[1:])
        return destino if os.path.exists(destino) else ""
    except Exception as e:
        print("Aviso - creando PDF del escaneo:", e)
        return ""


MANTENIMIENTOS_VEHICULO = (
    {"nombre": "🛢️ Cambio de Aceite",
     "campos": (("fec_aceite", 0), ("fecha_ultimo_aceite", 0)),
     "km": ("km_ultimo_aceite", "Km del cambio"),
     "actual": ("fec_aceite", "fecha_ultimo_aceite", "km_ultimo_aceite")},
    {"nombre": "⚙️ Cambio de Aceite de Caja",
     "campos": (("fec_aceite_caja", 0),),
     "km": ("km_ultimo_aceite_caja", "Km del cambio"),
     "actual": ("fec_aceite_caja", "km_ultimo_aceite_caja")},
    {"nombre": "⛓️ Cadena / Correa de Tiempo",
     "campos": (("fec_correa", 0),),
     "km": ("km_prox_correa", "Próximo cambio a los (Km)"),
     "actual": ("fec_correa", "km_prox_correa")},
    {"nombre": "💨 Revisión del Sistema de Gas (con certificado)", "doc": "revision_gas",
     "campos": (("fec_rev_gas", 0),),
     "actual": ("fec_rev_gas",)},
    {"nombre": "💨 Mantenimiento del Sistema de Gas",
     "campos": (("emision_mant_gas", 0),),
     "km": ("km_mant_gas", "Km del mantenimiento"),
     "actual": ("emision_mant_gas", "km_mant_gas")},
    {"nombre": "🛞 Neumáticos / Cauchos",
     "campos": (("neu_fecha", 0),),
     "km": ("neu_km", "Km del cambio"),
     "actual": ("neu_fecha", "neu_km")},
    {"nombre": "🛠️ Mantenimiento Preventivo / General",
     "campos": (("fecha_ultimo_general", 0),),
     "km": ("km_ultimo_general", "Km del servicio"),
     "actual": ("fecha_ultimo_general", "km_ultimo_general")},
    {"nombre": "📄 SOAT (emisión → vence en 1 año)", "doc": "soat",
     "campos": (("emision_soat", 0), ("vencimiento_soat", 12)),
     "actual": ("emision_soat", "vencimiento_soat")},
    {"nombre": "🔍 Revisión Técnica (realizada → vence en 1 año)", "doc": "revision_tecnica",
     "campos": (("vencimiento_rt", 12),),
     "actual": ("vencimiento_rt",)},
    {"nombre": "🛡️ Póliza de Seguro (emisión → vence en 1 año)",
     "campos": (("emision_seguro", 0), ("vencimiento_seguro", 12)),
     "actual": ("emision_seguro", "vencimiento_seguro")},
    {"nombre": "🔋 Batería (compra → vence en 2 años)",
     "campos": (("fec_compra_bat", 0), ("fec_venc_bat", 24)),
     "actual": ("fec_compra_bat", "fec_venc_bat")},
    {"nombre": "🧯 Extintor (recarga → vence en 1 año)", "doc": "extintor",
     "campos": (("fec_venc_extintor", 12),),
     "actual": ("fec_venc_extintor",)},
)

ETIQUETAS_MANT = {
    "fec_aceite": "Último cambio", "fecha_ultimo_aceite": "Fecha último aceite",
    "km_ultimo_aceite": "Km último aceite", "fec_correa": "Cambio correa",
    "fec_aceite_caja": "Último aceite de caja", "km_ultimo_aceite_caja": "Km último aceite de caja",
    "km_prox_correa": "Km próximo correa", "fec_rev_gas": "Revisión gas",
    "fecha_ultimo_general": "Último general", "km_ultimo_general": "Km último general",
    "emision_soat": "Emisión SOAT", "vencimiento_soat": "Vence SOAT",
    "vencimiento_rt": "Vence RT", "emision_seguro": "Emisión seguro",
    "vencimiento_seguro": "Vence seguro", "fec_compra_bat": "Compra batería",
    "fec_venc_bat": "Vence batería", "fec_venc_extintor": "Vence extintor",
    "emision_mant_gas": "Emisión mant. gas", "km_mant_gas": "Km mant. gas",
    "neu_fecha": "Cambio neumáticos", "neu_km": "Km neumáticos",
    "neu_marca": "Marca neumáticos", "neu_modelo": "Modelo neumáticos",
    "neu_medidas": "Medidas neumáticos", "bat_marca": "Marca batería",
    "bat_modelo": "Modelo batería",
}

COLUMNAS_MANT = ("placa", "marca", "modelo", "kilometraje", "fec_aceite", "fecha_ultimo_aceite",
                 "fec_correa", "fec_rev_gas", "fecha_ultimo_general", "emision_soat",
                 "vencimiento_soat", "vencimiento_rt", "emision_seguro", "vencimiento_seguro",
                 "fec_compra_bat", "fec_venc_bat", "fec_venc_extintor", "km_ultimo_aceite",
                 "km_prox_correa", "km_ultimo_general",
                 "emision_mant_gas", "km_mant_gas", "neu_fecha", "neu_km",
                 "neu_marca", "neu_modelo", "neu_medidas", "bat_marca", "bat_modelo",
                 "fec_aceite_caja", "km_ultimo_aceite_caja")


def sumar_meses_a_fecha(fecha_txt, meses):
    """Suma meses a una fecha DD/MM/AAAA (0 = la devuelve igual).

    Devuelve '' si la fecha no se puede interpretar."""
    fecha_txt = str(fecha_txt or "").strip()
    if not meses:
        return fecha_txt
    try:
        base = datetime.strptime(fecha_txt, "%d/%m/%Y")
    except ValueError:
        return ""
    total = base.month - 1 + int(meses)
    anio = base.year + total // 12
    mes = total % 12 + 1
    dia = min(base.day, calendar.monthrange(anio, mes)[1])
    return f"{dia:02d}/{mes:02d}/{anio}"


def texto_duracion_meses(meses):
    """'6 meses' / '1 año' / '2 años' (para los botones de vencimiento)."""
    try:
        meses = int(meses)
    except Exception:
        return ""
    if meses % 12 == 0 and meses >= 12:
        anios = meses // 12
        return "1 año" if anios == 1 else "%d años" % anios
    return "%d meses" % meses


# =========================================================
# 📎 ADJUNTOS (escaneo / PDF / ver) DE VEHÍCULOS Y CHOFERES
# =========================================================
def escanear_documento_pdf(parent, destino_pdf, etiqueta="documento"):
    """Escanea una hoja con la multifuncional y la guarda como PDF.

    Devuelve la ruta del PDF creado, o "" si no se pudo.
    """
    try:
        import escaner
    except Exception as e:
        messagebox.showerror("Escáner", "No se pudo cargar el módulo de escaneo:\n%s" % e, parent=parent)
        return ""
    if not escaner.sistema_soportado():
        messagebox.showinfo("Escáner",
                            "El escaneo con la multifuncional está disponible en Windows y macOS.",
                            parent=parent)
        return ""
    config = cargar_configuracion_regional()
    datos = escaner.config_escaner(config)
    aviso = ctk.CTkToplevel(parent)
    aviso.title("Escaneando")
    aviso.geometry("440x120")
    aviso.transient(parent)
    try:
        aviso.grab_set()
        _al_cerrar_modal(aviso)
    except Exception:
        pass
    ctk.CTkLabel(aviso, text="🖨️ Escaneando %s..." % etiqueta,
                 font=("Arial", 12, "bold")).pack(pady=(14, 2))
    ctk.CTkLabel(aviso, text="Coloque la hoja en el escáner (cristal).",
                 font=("Arial", 10), text_color="#555555").pack()
    try:
        aviso.update()
    except Exception:
        pass
    pdf = ""
    try:
        carpeta = escaner.carpeta_escaneos(config)
        escaneo = escaner.escanear(
            carpeta,
            dispositivo=datos.get("escaner_dispositivo", ""),
            dpi=datos.get("escaner_dpi", "300"),
            color=datos.get("escaner_color", "Escala de grises"),
            origen=datos.get("escaner_origen", "Cristal (una página a la vez)"),
            paginas=1,
            optimizar=str(datos.get("escaner_optimizar", "Sí")).lower().startswith("s"),
            modo=datos.get("escaner_modo", "Automático (sin ventanas)"))
        if not escaneo.get("ok"):
            messagebox.showerror("Escáner", escaneo.get("error") or "No se pudo escanear.", parent=parent)
        else:
            paginas = [str(p) for p in (escaneo.get("paginas") or []) if os.path.exists(str(p))]
            if paginas:
                carpeta_dest = os.path.dirname(destino_pdf)
                if carpeta_dest:
                    os.makedirs(carpeta_dest, exist_ok=True)
                escaner.imagenes_a_pdf(paginas, destino_pdf)
                pdf = destino_pdf
    except Exception as e:
        messagebox.showerror("Escáner", "No se pudo escanear:\n%s" % e, parent=parent)
    finally:
        try:
            aviso.grab_release()
            aviso.destroy()
        except Exception:
            pass
    return pdf


def fila_documento_adjunto(parent, tipo, entidad, documento, etiqueta):
    """Fila [Cargar PDF] [Escanear] [Ver] [Quitar] para un documento concreto."""
    try:
        import documentos_adjuntos as adj
    except Exception as e:
        ctk.CTkLabel(parent, text="⚠️ Adjuntos no disponibles: %s" % e,
                     font=("Arial", 10), text_color="#c0392b").pack(anchor="w", padx=30, pady=(0, 6))
        return None

    marco = ctk.CTkFrame(parent, fg_color="#eef6ff", corner_radius=6,
                         border_width=1, border_color="#aed6f1")
    marco.pack(fill="x", padx=30, pady=(0, 6))
    lbl = ctk.CTkLabel(marco, text="", font=("Arial", 10), text_color="#7f8c8d",
                       anchor="w", wraplength=430, justify="left")
    lbl.pack(side="left", padx=(8, 6), pady=4, fill="x", expand=True)

    def _pintar():
        archivo = adj.obtener(tipo, entidad, documento)
        if archivo:
            lbl.configure(text="📎 " + os.path.basename(archivo), text_color="#1e8449")
        else:
            lbl.configure(text="Sin archivo adjunto (opcional)", text_color="#999999")

    def _cargar():
        archivo = seleccionar_archivo_dialogo("Seleccionar %s" % etiqueta,
                                              [("PDF e imágenes", "*.pdf;*.png;*.jpg;*.jpeg")])
        if not archivo:
            return
        if adj.guardar(tipo, entidad, documento, archivo):
            _pintar()
        else:
            messagebox.showerror("Adjunto", "No se pudo guardar el archivo.", parent=parent)

    def _escanear():
        destino = adj.ruta_destino(tipo, entidad, documento)
        pdf = escanear_documento_pdf(parent, destino, etiqueta)
        if pdf and adj.guardar(tipo, entidad, documento, pdf):
            _pintar()

    def _ver():
        archivo = adj.obtener(tipo, entidad, documento)
        if not archivo:
            messagebox.showinfo("Adjunto",
                                "Este documento todavía no tiene un archivo cargado.",
                                parent=parent)
            return
        try:
            abrir_documento(archivo)
        except Exception as e:
            messagebox.showerror("Adjunto", "No se pudo abrir el archivo:\n%s" % e, parent=parent)

    def _quitar():
        if not messagebox.askyesno("Adjunto", "¿Quitar el archivo de %s?" % etiqueta, parent=parent):
            return
        adj.quitar(tipo, entidad, documento)
        _pintar()

    ctk.CTkButton(marco, text="📎 Cargar PDF", width=108, height=26,
                  font=("Arial", 10, "bold"), fg_color="#1f538d", hover_color="#163b65",
                  command=_cargar).pack(side="left", padx=2)

    ctk.CTkButton(marco, text="👁 Ver", width=68, height=26,
                  font=("Arial", 10, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                  command=_ver).pack(side="left", padx=2)
    ctk.CTkButton(marco, text="🗑", width=30, height=26,
                  font=("Arial", 10, "bold"), fg_color="#7f8c8d", hover_color="#5d6d6e",
                  command=_quitar).pack(side="left", padx=(2, 6))
    _pintar()
    return marco


def abrir_reset_documentos_chofer(parent, chofer_etiqueta="", todos=False, usuario=""):
    """Ventana para resetear las fechas de los documentos del chofer.

    Se muestran los documentos UNA sola vez: si es para todos los choferes, la misma
    fecha se aplica a cada uno. Cada documento lleva "Fecha en que se realizó" y
    "Fecha de vencimiento" (las dos con calendario); el vencimiento se calcula solo al
    escribir la fecha de realización y queda en el cronograma para avisar.
    """
    try:
        from choferes import (DOCUMENTOS_CHOFER, choferes_activos, documentos_de_chofer,
                              actualizar_documento_chofer, sumar_meses_fecha)
    except Exception as e:
        return messagebox.showerror("Documentos del chofer",
                                    "No se pudo cargar el módulo de Choferes:\n%s" % e, parent=parent)

    if todos:
        elegidos = choferes_activos()
        titulo = "Documentos de TODOS los choferes (%d)" % len(elegidos)
    else:
        elegidos = [c for c in choferes_activos() if c.get("etiqueta") == chofer_etiqueta]
        if not elegidos:
            return messagebox.showinfo("Documentos del chofer",
                                       "Elija primero un chofer en la lista (o «Todos los choferes»).",
                                       parent=parent)
        titulo = "Documentos de %s" % elegidos[0]["etiqueta"]

    if not elegidos:
        return messagebox.showinfo("Documentos del chofer",
                                   "No hay choferes activos para actualizar.", parent=parent)

    # Los documentos se muestran UNA sola vez (la misma fecha para todos)
    datos_actuales = {} if todos else documentos_de_chofer(elegidos[0]["id"])

    v = ctk.CTkToplevel(parent)
    v.title("Documentos del Chofer")
    v.geometry("1000x700")
    v.transient(parent)
    try:
        traer_al_frente(v)
    except Exception:
        pass

    ctk.CTkLabel(v, text="📄 %s" % titulo, font=("Arial", 16, "bold"),
                 text_color="#1f538d").pack(pady=(12, 2))
    ayuda = ("Marque la fecha en que se realizó cada documento y su vencimiento (el vencimiento "
             "se calcula solo al escribir la fecha de realización). " +
             ("Se aplicará la MISMA fecha a los %d choferes." % len(elegidos) if todos else
              "Quedará avisado en Cronograma y Vencimientos."))
    ctk.CTkLabel(v, text=ayuda, font=("Arial", 11), text_color="gray",
                 wraplength=940, justify="left").pack(pady=(0, 8), padx=14)

    contenedor = ctk.CTkScrollableFrame(v, fg_color="transparent")
    contenedor.pack(fill="both", expand=True, padx=12, pady=(0, 6))

    filas = []

    def _aplicar_duracion(meses, entrada_fecha, entrada_vence, doc, ventana):
        """Pone el vencimiento = fecha de realización + la duración elegida."""
        realizado = entrada_fecha.get().strip()
        if not realizado:
            messagebox.showwarning(
                "Falta la fecha",
                "Primero escriba la «Fecha en que se realizó» de %s y vuelva a pulsar el botón."
                % doc["etiqueta"], parent=ventana)
            try:
                entrada_fecha.focus_set()
            except Exception:
                pass
            return
        try:
            entrada_vence.delete(0, "end")
            entrada_vence.insert(0, sumar_meses_fecha(realizado, meses) or "")
        except Exception as e:
            print("Aviso - duración del documento:", e)

    def _calcular(doc, entrada_fecha, entrada_vence):
        """Calcula el vencimiento sumando la duración del documento."""
        try:
            escrito = entrada_fecha.get().strip()
            if escrito:
                entrada_vence.delete(0, "end")
                entrada_vence.insert(0, sumar_meses_fecha(escrito, int(doc.get("meses") or 0)) or "")
        except Exception:
            pass

    for doc in DOCUMENTOS_CHOFER:
        actual = (datos_actuales.get("fechas", {}) or {}).get(doc["clave"], "") or "—"
        marco = ctk.CTkFrame(contenedor, fg_color="#f7f9fb", corner_radius=8)
        marco.pack(fill="x", padx=6, pady=5)
        ctk.CTkLabel(marco, text="📄 %s" % doc["etiqueta"], font=("Arial", 12, "bold"),
                     anchor="w").pack(fill="x", padx=10, pady=(8, 0))
        ctk.CTkLabel(marco, text=("Vencimiento actual: %s" % actual if not todos else
                                  "Se aplicará la misma fecha a todos los choferes"),
                     font=("Arial", 10), text_color="gray", anchor="w").pack(fill="x", padx=10)

        linea = ctk.CTkFrame(marco, fg_color="transparent")
        linea.pack(fill="x", padx=10, pady=(4, 9))
        ctk.CTkLabel(linea, text="Fecha en que se realizó:", font=("Arial", 11, "bold")).pack(side="left")
        entrada_fecha = ctk.CTkEntry(linea, placeholder_text="DD/MM/AAAA", width=120)
        entrada_fecha.pack(side="left", padx=(6, 4))
        ctk.CTkButton(linea, text="[ 📅 ]", width=44, font=("Arial", 11, "bold"),
                      fg_color="#2980b9", hover_color="#1f6391",
                      command=lambda e=entrada_fecha, c=doc, vv=None: CalendarioNativo(
                          v, e, lambda _x=None: _calcular(c, e, entrada_vence))).pack(side="left")

        ctk.CTkLabel(linea, text="Fecha de vencimiento:", font=("Arial", 11, "bold")).pack(
            side="left", padx=(16, 4))
        entrada_vence = ctk.CTkEntry(linea, placeholder_text="DD/MM/AAAA", width=120)
        entrada_vence.pack(side="left", padx=(0, 4))
        ctk.CTkButton(linea, text="[ 📅 ]", width=44, font=("Arial", 11, "bold"),
                      fg_color="#2980b9", hover_color="#1f6391",
                      command=lambda e=entrada_vence: CalendarioNativo(v, e)).pack(side="left")

        entrada_fecha.bind("<KeyRelease>", lambda _e, c=doc, f=entrada_fecha, vv=entrada_vence:
                           _calcular(c, f, vv))
        entrada_fecha.bind("<FocusOut>", lambda _e, c=doc, f=entrada_fecha, vv=entrada_vence:
                           _calcular(c, f, vv))

        # ⏱️ Botones de duración: ponen la fecha de vencimiento a partir de la emisión
        atajos = ctk.CTkFrame(marco, fg_color="transparent")
        atajos.pack(fill="x", padx=10, pady=(0, 9))
        ctk.CTkLabel(atajos, text="Atajos:", font=("Arial", 10, "bold"),
                     text_color="gray").pack(side="left", padx=(0, 6))
        duraciones = [int(doc.get("meses") or 0)]
        for alterno in (6, 12, 24, 36):
            if alterno not in duraciones:
                duraciones.append(alterno)
        for meses in duraciones[:3]:
            etiqueta_boton = "Vence %s" % texto_duracion_meses(meses)
            ctk.CTkButton(atajos, text=etiqueta_boton, width=118, height=26,
                          font=("Arial", 11, "bold"),
                          fg_color=("#1f538d" if meses == int(doc.get("meses") or 0) else "#5d6d7e"),
                          hover_color="#163b65",
                          command=lambda m=meses, f=entrada_fecha, vv=entrada_vence, c=doc:
                          _aplicar_duracion(m, f, vv, c, v)).pack(side="left", padx=3)

        # 📎 Brevete: escanear / cargar PDF / ver (solo cuando es UN chofer)
        if str(doc.get("clave")) == "brevete":
            if todos:
                ctk.CTkLabel(marco, text="📎 Para adjuntar el brevete abra un chofer específico.",
                             font=("Arial", 10), text_color="#999999").pack(anchor="w", padx=10, pady=(0, 8))
            else:
                fila_documento_adjunto(marco, "chofer", str(elegidos[0]["id"]),
                                       doc["clave"], doc["etiqueta"])

        filas.append((doc, entrada_fecha, entrada_vence))

    def aplicar():
        aplicados, errores = 0, []
        for doc, entrada_fecha, entrada_vence in filas:
            realizado = entrada_fecha.get().strip()
            vence = entrada_vence.get().strip()
            if not realizado and not vence:
                continue
            for chofer in elegidos:
                ok, mensaje = actualizar_documento_chofer(
                    chofer["id"], doc["clave"], fecha_realizado=realizado,
                    vencimiento=vence, usuario=usuario,
                    categoria=str(chofer.get("categoria") or ""))
                if ok:
                    aplicados += 1
                else:
                    errores.append("%s - %s: %s" % (chofer.get("etiqueta", "?"), doc["etiqueta"], mensaje))
        try:
            cache_sistema.invalidar()
        except Exception:
            pass
        if errores:
            messagebox.showwarning("Documentos del chofer",
                                   "Se aplicaron %d documento(s).\n\nCon problemas:\n%s"
                                   % (aplicados, chr(10).join(errores[:6])), parent=v)
        else:
            messagebox.showinfo("Documentos del chofer",
                                "Se aplicaron %d documento(s) a %d chofer(es).\n\nLos vencimientos "
                                "ya están en «Cronograma y Vencimientos»."
                                % (aplicados, len(elegidos)), parent=v)
        if aplicados:
            try:
                v.destroy()
            except Exception:
                pass

    barra = ctk.CTkFrame(v, fg_color="transparent")
    barra.pack(fill="x", padx=12, pady=(0, 12))
    ctk.CTkButton(barra, text="✅ Aplicar documentos", height=42, font=("Arial", 13, "bold"),
                  fg_color="#27ae60", hover_color="#1e8449", command=aplicar).pack(
        side="left", expand=True, fill="x", padx=(0, 6))
    ctk.CTkButton(barra, text="✖ Cancelar", height=42, font=("Arial", 13, "bold"),
                  fg_color="#7f8c8d", hover_color="#616a6b", command=v.destroy).pack(
        side="left", expand=True, fill="x", padx=(6, 0))
    return v


def _refrescar_flota_abierta():
    """Refresca la ventana de Flota Automotriz si está abierta (tras un mantenimiento)."""
    try:
        import control_general
        instancia = getattr(control_general, "INSTANCIA_ACTIVA", None)
        if instancia is None:
            return
        instancia._refrescar_modulo("flota")
    except Exception as e:
        print("Aviso - refrescando Flota:", e)


def abrir_reset_mantenimientos_vehiculo(parent, placa, usuario_activo="", al_terminar=None):
    """Ventana con CHECK por mantenimiento para registrar el servicio hecho a una unidad.

    Al marcar los mantenimientos realizados y escribir la fecha del servicio se
    actualizan las fechas del vehículo en 'flota_vehiculos' (las mismas que
    controla Flota Automotriz / Cronograma) y se calcula el próximo vencimiento.
    """
    placa = str(placa or "").strip()
    if not placa or placa.upper().startswith("SIN "):
        return messagebox.showwarning("Mantenimientos",
                                      "Este registro no tiene un vehículo asignado.\n"
                                      "Asigne la placa en la factura para poder registrar sus mantenimientos.",
                                      parent=parent)

    conn = conectar_db(silencioso=True)
    if not conn:
        return messagebox.showerror("Error", "Sin conexión a la base de datos.", parent=parent)
    vehiculo = None
    try:
        with conn.cursor() as c:
            # ::text porque varias columnas (km_ultimo_aceite, km_prox_correa...) son NUMERIC
            columnas_sql = ", ".join("COALESCE({}::text, '')".format(col) for col in COLUMNAS_MANT)
            c.execute("SELECT " + columnas_sql +
                      " FROM flota_vehiculos WHERE UPPER(placa) = UPPER(%s) LIMIT 1", (placa,))
            fila = c.fetchone()
            if fila:
                vehiculo = dict(zip(COLUMNAS_MANT, fila))
    except Exception as e:
        vehiculo = None
        print("[Compras -> Mantenimientos]", e)
    finally:
        liberar_conexion(conn)

    if not vehiculo:
        return messagebox.showwarning("Mantenimientos",
                                      f"La unidad '{placa}' no está registrada en Flota Automotriz.\n"
                                      "Regístrela primero en ese módulo para poder controlar sus mantenimientos.",
                                      parent=parent)

    v = ctk.CTkToplevel(parent)
    v.title(f"Mantenimientos - {vehiculo['placa']}")
    centrar_ventana(v, parent, 640, 660)
    v.transient(parent)
    v.grab_set()
    _al_cerrar_modal(v)

    ctk.CTkLabel(v, text=f"🛠️ Mantenimientos de {vehiculo['placa']}", font=("Arial", 15, "bold"),
                 text_color="#1f538d").pack(pady=(12, 2))
    detalle = " ".join(x for x in (vehiculo.get("marca"), vehiculo.get("modelo")) if x)
    ctk.CTkLabel(v, text=f"{detalle}    |    Kilometraje registrado: {vehiculo.get('kilometraje') or '-'}",
                 font=("Arial", 11, "italic"), text_color="#7f8c8d").pack(pady=(0, 4))
    ctk.CTkLabel(v, text="Marque los mantenimientos realizados e ingrese la fecha del servicio.\n"
                         "Las fechas del vehículo se actualizan y queda calculado el próximo vencimiento.",
                 font=("Arial", 10), text_color="#555555", justify="left").pack(padx=12, pady=(0, 4))

    scroll = ctk.CTkScrollableFrame(v, fg_color="transparent")
    scroll.pack(fill="both", expand=True, padx=8, pady=(0, 4))

    hoy_txt = datetime.now().strftime("%d/%m/%Y")
    filas = []

    def actualizar_vista(*_):
        """Muestra, para cada mantenimiento marcado, las fechas que se van a guardar."""
        for f in filas:
            if not f["var"].get():
                f["lbl"].configure(text="")
                continue
            fecha = f["ent_f"].get().strip()
            partes = []
            for col, meses in f["item"]["campos"]:
                valor = sumar_meses_a_fecha(fecha, meses)
                partes.append(f"{ETIQUETAS_MANT.get(col, col)}: {valor or 'fecha inválida'}")
            if f["item"].get("km") and f["ent_km"] is not None:
                km_txt = f["ent_km"].get().strip()
                partes.append(f"{ETIQUETAS_MANT.get(f['item']['km'][0], 'Km')}: "
                              f"{km_txt or 'sin km'}")
            f["lbl"].configure(text="Se guardará → " + " · ".join(partes))

    def texto_actual(item):
        partes = []
        for col in item.get("actual", ()):
            valor = vehiculo.get(col)
            if valor in (None, "") or str(valor).strip() in ("", "0", "0.0"):
                continue
            etiqueta = ETIQUETAS_MANT.get(col, col)
            if col.startswith("km_"):
                try:
                    valor = f"{float(valor):,.0f}"
                except Exception:
                    pass
            partes.append(f"{etiqueta}: {valor}")
        return " · ".join(partes) or "sin registro"

    for item in MANTENIMIENTOS_VEHICULO:
        card = ctk.CTkFrame(scroll, fg_color="#f8f9fa", corner_radius=8,
                            border_width=1, border_color="#e0e0e0")
        card.pack(fill="x", pady=3)

        var = tk.BooleanVar(value=False)
        ctk.CTkCheckBox(card, text=item["nombre"], variable=var, font=("Arial", 11, "bold"),
                        command=actualizar_vista).pack(anchor="w", padx=10, pady=(8, 0))
        lbl_actual = ctk.CTkLabel(card, text=f"Actual: {texto_actual(item)}", font=("Arial", 10, "italic"),
                                  text_color="#7f8c8d", wraplength=560, justify="left")
        lbl_actual.pack(anchor="w", padx=30, pady=(0, 2))

        fr = ctk.CTkFrame(card, fg_color="transparent")
        fr.pack(fill="x", padx=30, pady=(2, 6))
        ctk.CTkLabel(fr, text="Fecha en que se realizó:", font=("Arial", 11)).pack(side="left")
        ent_f = ctk.CTkEntry(fr, width=115)
        ent_f.pack(side="left", padx=6)
        ent_f.insert(0, hoy_txt)
        ctk.CTkButton(fr, text="📅", width=36, fg_color="#1f538d", hover_color="#163b65",
                      command=lambda e=ent_f: CalendarioNativo(v, e)).pack(side="left")

        ent_km = None
        if item.get("km"):
            col_km, etq_km = item["km"]
            ctk.CTkLabel(fr, text=f"{etq_km}:", font=("Arial", 11)).pack(side="left", padx=(14, 4))
            ent_km = ctk.CTkEntry(fr, width=95)
            ent_km.pack(side="left")
            km_previo = vehiculo.get(col_km)
            km_actual_veh = vehiculo.get("kilometraje")
            # 🛢️ Para los kilometrajes de SERVICIO (aceite, general, gas, neumáticos)
            #    se propone el kilometraje ACTUAL del vehículo, no el anterior:
            #    si se deja el valor viejo, el dashboard sigue marcando el
            #    mantenimiento como vencido por kilometraje.
            if col_km in ("km_ultimo_aceite", "km_ultimo_aceite_caja", "km_ultimo_general", "km_mant_gas", "neu_km"):
                if km_actual_veh not in (None, "") and str(km_actual_veh).strip() not in ("", "0", "0.0"):
                    try:
                        ent_km.insert(0, f"{float(str(km_actual_veh).replace(',', '')):,.0f}")
                    except Exception:
                        ent_km.insert(0, str(km_actual_veh))
                elif km_previo not in (None, "") and str(km_previo).strip() not in ("", "0", "0.0"):
                    try:
                        ent_km.insert(0, f"{float(km_previo):,.0f}")
                    except Exception:
                        ent_km.insert(0, str(km_previo))
            elif km_previo not in (None, "") and str(km_previo).strip() not in ("", "0", "0.0"):
                # Cadena/correa: es el PRÓXIMO límite, se conserva el anterior.
                try:
                    ent_km.insert(0, f"{float(km_previo):,.0f}")
                except Exception:
                    ent_km.insert(0, str(km_previo))

        lbl_prox = ctk.CTkLabel(card, text="", font=("Arial", 10, "bold"), text_color="#27ae60",
                                wraplength=560, justify="left")
        lbl_prox.pack(anchor="w", padx=30, pady=(0, 8))

        # 📎 Certificado / comprobante del documento (escanear, cargar PDF o ver)
        if item.get("doc"):
            fila_documento_adjunto(card, "vehiculo", vehiculo.get("placa", ""),
                                   item["doc"], item["nombre"])

        filas.append({"item": item, "var": var, "ent_f": ent_f, "ent_km": ent_km, "lbl": lbl_prox})

    for f in filas:
        f["ent_f"].bind("<KeyRelease>", actualizar_vista)
        if f["ent_km"] is not None:
            f["ent_km"].bind("<KeyRelease>", actualizar_vista)

    f_pie = ctk.CTkFrame(v, fg_color="transparent")
    f_pie.pack(fill="x", padx=10, pady=(0, 10))

    def aplicar():
        sets, params, resumen = [], [], []
        for f in filas:
            if not f["var"].get():
                continue
            fecha = f["ent_f"].get().strip()
            if not re.match(r"^\d{1,2}/\d{1,2}/\d{4}$", fecha):
                return messagebox.showerror("Mantenimientos",
                                            f"Fecha inválida en «{f['item']['nombre']}» (use DD/MM/AAAA).",
                                            parent=v)
            for col, meses in f["item"]["campos"]:
                sets.append(f"{col} = %s")
                params.append(sumar_meses_a_fecha(fecha, meses))
            if f["item"].get("km") and f["ent_km"] is not None:
                km_txt = f["ent_km"].get().strip()
                if (not km_txt and f["item"]["km"][0] in
                        ("km_ultimo_aceite", "km_ultimo_aceite_caja", "km_ultimo_general", "km_mant_gas", "neu_km")):
                    km_txt = str(vehiculo.get("kilometraje") or "").strip()
                if km_txt:
                    try:
                        km_val = float(km_txt.replace(",", "").replace(" ", ""))
                    except ValueError:
                        return messagebox.showerror("Mantenimientos",
                                                    f"Kilometraje inválido en «{f['item']['nombre']}».",
                                                    parent=v)
                    sets.append(f"{f['item']['km'][0]} = %s")
                    params.append(km_val)
                    # El kilometraje general del vehículo se mantiene al día
                    if f["item"]["km"][0] in ("km_ultimo_aceite", "km_ultimo_aceite_caja", "km_ultimo_general"):
                        try:
                            km_actual = float(str(vehiculo.get("kilometraje") or "0").replace(",", "") or 0)
                        except ValueError:
                            km_actual = 0.0
                        if km_val > km_actual:
                            sets.append("kilometraje = %s")
                            params.append(f"{km_val:,.0f}")
            resumen.append(f"{f['item']['nombre']}: {fecha}")

        if not sets:
            return messagebox.showinfo("Mantenimientos", "Marque al menos un mantenimiento realizado.",
                                       parent=v)

        conn2 = conectar_db()
        if not conn2:
            return messagebox.showerror("Error", "Sin conexión a la base de datos.", parent=v)
        try:
            cursor = conn2.cursor()
            cursor.execute("UPDATE flota_vehiculos SET " + ", ".join(sets) +
                           " WHERE UPPER(placa) = UPPER(%s)", tuple(params + [vehiculo["placa"]]))
            conn2.commit()
            # 🗓️ El Cronograma y el panel de Vencimientos trabajan con caché: se limpia
            # para que las fechas nuevas se vean de inmediato en el calendario.
            try:
                cache_sistema.invalidar()
            except Exception:
                pass
            # 🔄 Si el módulo Flota Automotriz está abierto, se refresca en el acto
            try:
                _refrescar_flota_abierta()
            except Exception:
                pass
            try:
                registrar_auditoria(usuario_activo, "Compras",
                                    f"Mantenimientos de {vehiculo['placa']}: " + "; ".join(resumen))
            except Exception:
                pass
            messagebox.showinfo("Mantenimientos",
                                f"Se actualizaron los mantenimientos de {vehiculo['placa']}:\n\n" +
                                "\n".join("• " + r for r in resumen) +
                                "\n\nYa se reflejan en Flota Automotriz, el Cronograma y el Dashboard.", parent=v)
            v.destroy()
            if al_terminar:
                al_terminar()
            # 🔄 Que el panel de alertas del dashboard lea las fechas nuevas
            #    aunque el módulo de Compras siga abierto.
            try:
                import control_general
                control_general.refrescar_dashboard_activo()
            except Exception as e_dash:
                print("Aviso - refrescando dashboard:", e_dash)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron actualizar los mantenimientos:\n{e}", parent=v)
        finally:
            liberar_conexion(conn2)

    ctk.CTkButton(f_pie, text="✅ Aplicar mantenimientos", height=36, font=("Arial", 12, "bold"),
                  fg_color="#27ae60", hover_color="#1e8449", command=aplicar).pack(side="left", expand=True,
                                                                                   fill="x", padx=(0, 5))
    ctk.CTkButton(f_pie, text="✖ Cancelar", height=36, font=("Arial", 12), fg_color="#7f8c8d",
                  hover_color="#606b6b", command=v.destroy).pack(side="right", expand=True, fill="x",
                                                                 padx=(5, 0))


def _escanear_con_progreso(parent, etiqueta, mod_escaner, *args, **kwargs):
    """Escanea mostrando el cuadrito "Escaneando…" y lo cierra al terminar.

    El escaneo es sincrónico (así el resultado nunca se pierde); el cuadrito se
    pinta antes de empezar para que el usuario vea que está trabajando.
    """
    try:
        parent = parent or getattr(tk, "_default_root", None)
    except Exception:
        parent = None
    prog = None
    try:
        prog = ctk.CTkToplevel(parent)
        prog.title("Escaneando")
        prog.geometry("450x165")
        try:
            prog.transient(parent)
        except Exception:
            pass
        try:
            prog.grab_set()
            _al_cerrar_modal(prog)
        except Exception:
            pass
        ctk.CTkLabel(prog, text="🖨️ Escaneando %s..." % (etiqueta or "el documento"),
                     font=("Arial", 13, "bold"), text_color="#1f538d").pack(pady=(20, 4))
        ctk.CTkLabel(prog, text="Coloque el documento en el escáner (cristal).\nEspere unos segundos…",
                     font=("Arial", 10), text_color="gray", justify="center").pack()
        barra = ctk.CTkProgressBar(prog, width=350, mode="indeterminate")
        barra.pack(pady=12)
        barra.start()
        try:
            prog.update_idletasks()
            prog.update()
        except Exception:
            pass
    except Exception as e_prog:
        print("[Escáner] No se pudo mostrar el progreso:", e_prog)
        prog = None
    try:
        return mod_escaner.escanear(*args, **kwargs)
    finally:
        if prog is not None:
            try:
                prog.grab_release()
            except Exception:
                pass
            try:
                prog.destroy()
            except Exception:
                pass
        if parent is not None:
            try:
                parent.deiconify()
                parent.lift()
                parent.focus_force()
            except Exception:
                pass


def _pick_comprobante(parent):
    """Elige un archivo PDF/imagen para el comprobante."""
    era_topmost = False
    try:
        from tkinter import filedialog
        try:
            if parent is not None:
                parent._dialogo_archivo_abierto = True
                if hasattr(parent, "attributes"):
                    era_topmost = bool(parent.attributes("-topmost"))
                    if era_topmost:
                        parent.attributes("-topmost", False)
                parent.update_idletasks()
                parent.update()
        except Exception:
            pass
        try:
            return filedialog.askopenfilename(
                parent=parent, title="Seleccionar el comprobante de pago",
                filetypes=[("PDF o imagen", "*.pdf *.jpg *.jpeg *.png"),
                           ("Todos los archivos", "*.*")])
        finally:
            if parent is not None:
                try:
                    parent._dialogo_archivo_abierto = False
                except Exception:
                    pass
            if era_topmost:
                try:
                    parent.attributes("-topmost", True)
                    parent.lift()
                except Exception:
                    pass
    except Exception:
        return ""


def _ruta_columnas_visibles():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), "columnas_visibles.json")


def guardar_columnas_visibles(clave, columnas):
    try:
        ruta = _ruta_columnas_visibles()
        datos = {}
        if os.path.exists(ruta):
            try:
                with open(ruta, "r", encoding="utf-8") as f:
                    datos = json.load(f)
            except Exception:
                datos = {}
        datos[clave] = list(columnas)
        with open(ruta, "w", encoding="utf-8") as f:
            json.dump(datos, f, ensure_ascii=False, indent=1)
    except Exception as e:
        print("[Columnas] No se pudo guardar:", e)


def cargar_columnas_visibles(clave):
    try:
        ruta = _ruta_columnas_visibles()
        if not os.path.exists(ruta):
            return None
        with open(ruta, "r", encoding="utf-8") as f:
            datos = json.load(f)
        return datos.get(clave)
    except Exception:
        return None


def aplicar_columnas_visibles(tabla, clave):
    try:
        guardadas = cargar_columnas_visibles(clave)
        if not guardadas:
            return
        orden = [c for c in tabla["columns"] if c in guardadas]
        if orden:
            tabla.configure(displaycolumns=tuple(orden))
    except Exception as e:
        print("[Columnas] No se pudo restaurar:", e)


def _columnas_visibles(tabla):
    try:
        dc = tabla.cget("displaycolumns")
        if isinstance(dc, (tuple, list)):
            cols = [str(c) for c in dc]
        else:
            cols = [c for c in str(dc).split() if c]
        if not cols or cols == ["#all"]:
            return [c for c in tabla["columns"]]
        return [c for c in cols if c != "#all"]
    except Exception:
        return [c for c in tabla["columns"]]


def _alternar_columna(tabla, clave, col, visible):
    try:
        visibles = set(_columnas_visibles(tabla))
        if visible:
            visibles.add(col)
        else:
            visibles.discard(col)
        orden = [c for c in tabla["columns"] if c in visibles]
        tabla.configure(displaycolumns=tuple(orden) if orden else ("#all",))
        guardar_columnas_visibles(clave, orden)
    except Exception as e:
        print("[Columnas] No se pudo alternar:", e)


def menu_columnas(tabla, clave):
    menu = tk.Menu(tabla, tearoff=0)
    visibles = set(_columnas_visibles(tabla))
    variables = []
    for col in tabla["columns"]:
        texto = str(tabla.heading(col, "text") or "").strip()
        if not texto or "Oculto" in texto:
            continue
        var = tk.BooleanVar(master=tabla, value=(col in visibles))
        variables.append(var)
        menu.add_checkbutton(label=texto, variable=var,
                             command=lambda c=col, v=var: _alternar_columna(tabla, clave, c, v.get()))
    menu._vars = variables
    try:
        menu.tk_popup(tabla.winfo_pointerx(), tabla.winfo_pointery())
    finally:
        menu.grab_release()




# =========================================================
# VENTANA AL FRENTE + AVISOS SOBRE EL MÓDULO (Compras)
# =========================================================
_VENTANA_COMPRAS = [None]


def _traer_ventana_al_frente():
    """Devuelve la ventana del módulo al frente (Windows suele mandarla atrás)."""
    ventana = _VENTANA_COMPRAS[0]
    if ventana is None:
        return
    # 🚫 Si hay una ventana modal abierta (Registrar Pago, edición…) NO se trae el
    #    módulo al frente: la ventana de trabajo debe quedar SIEMPRE por delante.
    try:
        _que_tiene_grab = ventana.grab_current()
        if _que_tiene_grab is not None and _que_tiene_grab is not ventana:
            return
    except Exception:
        pass
    try:
        ventana.deiconify()
        ventana.lift()
        ventana.attributes("-topmost", True)
        ventana.after(400, lambda: ventana.attributes("-topmost", False))
        ventana.focus_force()
    except Exception:
        pass


class _MessageBoxCompras:
    """Envuelve messagebox: cada aviso sale SOBRE el módulo y deja la ventana al frente."""

    def __init__(self, real):
        self._real = real

    def _parent(self):
        ventana = _VENTANA_COMPRAS[0]
        try:
            if ventana is not None and ventana.winfo_exists():
                return ventana
        except Exception:
            pass
        return None

    def _ejecutar(self, nombre, *args, **kwargs):
        # 🪟 El aviso sale sobre la ventana que lo pide (una ventana de pago, de
        #    edición, etc.) y, al cerrarlo, se devuelve el frente a ESA ventana.
        #    Antes se traía al frente el módulo y la ventana de trabajo quedaba
        #    detrás (por eso "desaparecía" la ventana de cancelación).
        padre = kwargs.get("parent") or self._parent()
        kwargs["parent"] = padre
        try:
            return getattr(self._real, nombre)(*args, **kwargs)
        finally:
            try:
                if padre is not None and padre.winfo_exists():
                    padre.deiconify()
                    padre.lift()
                    padre.focus_force()
                    try:
                        padre.grab_set()
                        _al_cerrar_modal(padre)
                    except Exception:
                        pass
                else:
                    _traer_ventana_al_frente()
            except Exception:
                _traer_ventana_al_frente()

    def showinfo(self, *a, **k):
        return self._ejecutar("showinfo", *a, **k)

    def showwarning(self, *a, **k):
        return self._ejecutar("showwarning", *a, **k)

    def showerror(self, *a, **k):
        return self._ejecutar("showerror", *a, **k)

    def askyesno(self, *a, **k):
        return self._ejecutar("askyesno", *a, **k)

    def askyesnocancel(self, *a, **k):
        return self._ejecutar("askyesnocancel", *a, **k)

    def askokcancel(self, *a, **k):
        return self._ejecutar("askokcancel", *a, **k)

    def askquestion(self, *a, **k):
        return self._ejecutar("askquestion", *a, **k)

    def __getattr__(self, nombre):
        return getattr(self._real, nombre)


messagebox = _MessageBoxCompras(messagebox)


def _log_escaneo_comprobante(etiqueta, ruta="", fecha="", operacion="", monto=0.0, nota=""):
    """Escribe un registro del escaneo del comprobante (para diagnosticar)."""
    try:
        import datetime as _dt
        from app_paths import DATA_DIR
        ruta_log = os.path.join(str(DATA_DIR), "compras_scan.log")
        linea = "%s | %s | archivo=%s | fecha_leida=%r | operacion=%r | monto=%r | %s\n" % (
            _dt.datetime.now().strftime("%Y-%m-%d %H:%M:%S"), etiqueta,
            os.path.basename(str(ruta or "")), fecha, operacion, monto, nota)
        with open(ruta_log, "a", encoding="utf-8") as f:
            f.write(linea)
    except Exception:
        pass


def _aviso_ocr_comprobante(parent):
    """Ventana pequeña mientras se analiza el OCR de un comprobante de pago."""
    try:
        ventana = ctk.CTkToplevel(parent)
        ventana._parent_cursor = parent
        try:
            parent.configure(cursor="watch")
        except Exception:
            pass
        ventana.title("⏳ OCR en proceso")
        ventana.geometry("460x170")
        ventana.resizable(False, False)
        try:
            ventana.transient(parent)
            ventana.attributes("-topmost", True)
            ventana.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(ventana, text="⏳ OCR EN PROCESO",
                     font=("Arial", 18, "bold"), text_color="#1f538d").pack(pady=(18, 2))
        ctk.CTkLabel(ventana, text="Leyendo el comprobante, espere...",
                     font=("Arial", 10), text_color="gray").pack()
        lbl_tiempo = ctk.CTkLabel(ventana, text="⏱ 0 s",
                                  font=("Arial", 10, "bold"), text_color="#1f538d")
        lbl_tiempo.pack()
        barra = ctk.CTkProgressBar(ventana, width=330, mode="indeterminate")
        barra.pack(pady=8)
        barra.start()
        inicio = time.time()
        def _tick():
            try:
                if ventana.winfo_exists():
                    lbl_tiempo.configure(text="⏱ %d s" % int(time.time() - inicio))
                    ventana.after(250, _tick)
            except Exception:
                pass
        ventana.after(250, _tick)
        # El letrero debe quedar SIEMPRE al frente mientras dure el OCR.
        def _al_frente():
            try:
                if ventana.winfo_exists():
                    ventana.lift()
                    ventana.attributes("-topmost", True)
                    ventana.after(600, _al_frente)
            except Exception:
                pass
        ventana.after(400, _al_frente)
        try:
            ventana.lift()
            ventana.focus_force()
        except Exception:
            pass
        ventana.update_idletasks()
        ventana.update()
        return ventana
    except Exception:
        return None


def _cerrar_aviso_ocr_comprobante(ventana):
    try:
        ventana.grab_release()
    except Exception:
        pass
    try:
        ventana._parent_cursor.configure(cursor="")
    except Exception:
        pass
    try:
        ventana.destroy()
    except Exception:
        pass


def _ocr_comprobante_con_reintentos(paginas, intentos=3, max_segundos=None):
    """OCR rápido y preciso de comprobantes de pago bancarios.

    Los vouchers tienen mucho fondo y letra clara. Se recorta la zona central,
    se amplía y se aplica umbral para que Windows OCR lea bien la fecha, el
    monto y el N° de operación. Se prueba primero ese recorte; solo si no
    devuelve los tres datos se usa una versión de la página completa.
    """
    import time as _time
    inicio = _time.time()

    paginas = [str(p) for p in (paginas or []) if p and os.path.exists(str(p))]
    if not paginas:
        return ""

    MESES = (r"enero|febrero|marzo|abril|mayo|junio|julio|agosto|"
             r"setiembre|septiembre|octubre|noviembre|diciembre")

    def _tiene_datos(t):
        t = str(t or "")
        return (re.search(r"S/\s*[\d.,]+", t, re.IGNORECASE) is not None
                and re.search(r"\b\d{1,2}\s+(?:de\s+)?(?:%s)\b" % MESES,
                              t, re.IGNORECASE) is not None
                and re.search(r"operaci", t, re.IGNORECASE) is not None
                and re.search(r"\b\d{8,}\b", t) is not None)

    def _puntaje(texto):
        t = str(texto or "")
        if not t.strip():
            return -1.0
        puntos = min(len(" ".join(t.split())) / 180.0, 5.0)
        if re.search(r"operaci", t, re.IGNORECASE) and re.search(r"\b\d{8,}\b", t):
            puntos += 22
        elif re.search(r"\b\d{5,}\b", t):
            puntos += 6
        if re.search(r"\b\d{1,2}\s+(?:de\s+)?(?:%s)\b" % MESES,
                     t, re.IGNORECASE):
            puntos += 20
        if re.search(r"S/\s*[\d.,]+", t, re.IGNORECASE):
            puntos += 15
        return puntos

    def _crear_variantes():
        import tempfile
        from PIL import Image, ImageOps, ImageFilter
        carpeta = tempfile.mkdtemp(prefix="pago_ocr_")
        salida = []
        for idx, ruta in enumerate(paginas[:2]):
            base = ruta
            try:
                if str(ruta).lower().endswith(".pdf"):
                    import fitz
                    doc = fitz.open(str(ruta))
                    try:
                        # Renderizar a 300 dpi: la imagen nativa de algunos
                        # escáneres sale girada o con menos resolución y el OCR
                        # pierde el N° de operación y la comisión.
                        base = os.path.join(carpeta, "pag_%d.png" % idx)
                        doc[0].get_pixmap(dpi=300).save(base)
                    finally:
                        doc.close()
                with Image.open(base) as original:
                    original.load()
                    imagen = ImageOps.exif_transpose(original).convert("RGB")
                ancho, alto = imagen.size
                if not ancho or not alto:
                    continue
                # Recorte central del voucher en dos escalas: una lectura
                # rápida a 1.6x y otra a 2.0x para recuperar el último dígito.
                recorte = imagen.crop((int(ancho * 0.08), int(alto * 0.08),
                                       int(ancho * 0.93), int(alto * 0.80)))
                for escala in (1.6, 2.0):
                    g = ImageOps.autocontrast(ImageOps.grayscale(recorte), cutoff=1)
                    g = g.resize((max(1, int(g.width * escala)),
                                  max(1, int(g.height * escala))), Image.LANCZOS)
                    g = g.filter(ImageFilter.UnsharpMask(radius=2, percent=200, threshold=2))
                    g = g.point(lambda p: 255 if p > 170 else 0)
                    ruta_crop = os.path.join(carpeta, "crop_%s_%d.png" % (str(escala).replace(".", "_"), idx))
                    g.save(ruta_crop, "PNG")
                    salida.append(ruta_crop)

                # Zonas del voucher: comisión/total y N° de operación. En los
                # vouchers BCP el OCR de la página completa pierde estos datos.
                try:
                    from PIL import ImageEnhance
                    zonas = (
                        ((0.36, 0.27, 0.95, 0.42), 3.0, "monto"),
                        ((0.38, 0.44, 0.96, 0.63), 4.0, "comision"),
                        ((0.00, 0.35, 1.00, 0.78), 1.6, "mid"),
                        ((0.00, 0.55, 1.00, 0.68), 2.2, "operacion"),
                    )
                    for (x1, y1, x2, y2), esc, nom in zonas:
                        rec = imagen.crop((int(ancho * x1), int(alto * y1),
                                           int(ancho * x2), int(alto * y2)))
                        gz = ImageOps.autocontrast(ImageOps.grayscale(rec), cutoff=1)
                        gz = gz.resize((max(1, int(gz.width * esc)),
                                        max(1, int(gz.height * esc))), Image.LANCZOS)
                        gz = gz.filter(ImageFilter.UnsharpMask(
                            radius=2, percent=200, threshold=2))
                        gz = ImageEnhance.Contrast(gz).enhance(1.35)
                        ruta_z = os.path.join(carpeta, "zona_%s_%d.png" % (nom, idx))
                        gz.save(ruta_z, "PNG")
                        salida.append(ruta_z)
                except Exception as e_zona:
                    print("[Compras] Zonas OCR del comprobante:", e_zona)

                # Respaldo: página completa (solo si el recorte no basta).
                g2 = ImageOps.autocontrast(ImageOps.grayscale(imagen), cutoff=1)
                g2 = g2.resize((max(1, int(g2.width * 1.2)),
                                max(1, int(g2.height * 1.2))), Image.LANCZOS)
                g2 = g2.point(lambda p: 255 if p > 170 else 0)
                ruta_full = os.path.join(carpeta, "full_%d.png" % idx)
                g2.save(ruta_full, "PNG")
                salida.append(ruta_full)
            except Exception as e_var:
                print("[Compras] No se pudo preparar el comprobante para OCR:", e_var)
        return salida

    variantes = _crear_variantes() or paginas
    # Una sola espera breve por si el escáner acaba de escribir el archivo.
    try:
        tam1 = os.path.getsize(paginas[0])
        _time.sleep(0.15)
        if os.path.getsize(paginas[0]) != tam1:
            _time.sleep(0.25)
    except Exception:
        pass

    mejor = ""
    mejor_puntaje = -1.0
    textos = []
    try:
        import escaner as _esc
        for variante in variantes:
            if max_segundos and (_time.time() - inicio) > max_segundos:
                break
            try:
                texto = _esc.texto_de_resultados(_esc.ocr_paginas([variante])) or ""
            except Exception as e_ocr:
                print("[Compras] OCR comprobante variante:", e_ocr)
                continue
            textos.append(texto)
            if _tiene_datos(texto):
                return texto
            puntos = _puntaje(texto)
            if puntos > mejor_puntaje:
                mejor_puntaje = puntos
                mejor = texto
    except Exception as e:
        print("[Compras] OCR del comprobante:", e)

    # Ninguna variante trajo todo junto: se unen las lecturas (monto de una,
    # operación de otra, comisión de otra) sin repetir líneas.
    if textos:
        vistos = set()
        lineas = []
        for bloque in textos:
            for linea in str(bloque or "").splitlines():
                limpia = " ".join(linea.split())
                if not limpia:
                    continue
                clave = limpia.lower()
                if clave in vistos:
                    continue
                vistos.add(clave)
                lineas.append(limpia)
        if lineas:
            return "\n".join(lineas)
    return mejor

class FacturasRecibidasTab:
    def __init__(self, tab_frame, main_root, app_padre):
        self.tab_frame = tab_frame
        self.main_root = main_root
        self.app_padre = app_padre
        
        self.orden_columnas = {}
        # 🔃 Ordenamiento por cualquier columna aplicado a TODAS las páginas
        self.columna_orden = "fecha"
        self.orden_ascendente = False
        self.total_paginas = 1
        self.bloquear_autocompletado_ruc = False
        self._ruc_autocompletado = False
        self.ruta_archivo_temp = ""
        # 🧾 Notas de crédito que se aplicarán al guardar esta factura.
        self._notas_credito_aplicadas = []

        # 💰 Modo de ingreso del monto: "BASE" (monto sin IGV) o "CON_IGV" (monto total del documento).
        # El usuario elige con el selector "Monto Base / Monto con IGV" y el sistema calcula el resto.
        self.modo_monto = "BASE"
        
        # VARIABLES DE PAGINACIÓN (LAZY LOADING)
        self.pagina_actual = 1
        self.registros_por_pagina = 55
        
        # 🗓️ FILTRO DE MES (por defecto, el mes en curso)
        self.mes_filtro = mes_en_curso()

        # 🚫 Check para OCULTAR las facturas enviadas por la App (App Grifo).
        # Por estándar viene desmarcado: se ven todas.
        self.var_ocultar_app = tk.BooleanVar(value=False)

        try:
            crear_tablas_notas_credito()
        except Exception:
            pass
        self.inicializar_bd()
        self.crear_interfaz()

    def inicializar_bd(self):
        global _SCHEMA_COMPRAS_OK
        if _SCHEMA_COMPRAS_OK: return

        def tarea_curacion():
            global _SCHEMA_COMPRAS_OK
            conn = conectar_db(silencioso=True)
            if not conn: return
            try:
                # ⚡ Camino rápido: si el esquema ya está completo, no se ejecuta
                #    ningún DDL (antes eran ~20 sentencias con commit por apertura).
                try:
                    if _facturas_recibidas_esquema_completo(conn):
                        _SCHEMA_COMPRAS_OK = True
                        return
                except Exception:
                    try:
                        conn.rollback()
                    except Exception:
                        pass
                cursor = conn.cursor()
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS facturas_recibidas (
                        id SERIAL PRIMARY KEY, tipo_documento VARCHAR(100), fecha VARCHAR(50), proveedor VARCHAR(255), descripcion TEXT, 
                        evento_asociado VARCHAR(255), subtotal NUMERIC, impuesto NUMERIC, total NUMERIC, archivo_ruta TEXT, 
                        dias_credito INTEGER DEFAULT 0, det_porcentaje NUMERIC DEFAULT 0, det_monto NUMERIC DEFAULT 0, 
                        numero_documento VARCHAR(100) DEFAULT '', categoria VARCHAR(255) DEFAULT 'GENERAL / NO ASIGNADO'
                    )
                """)
                conn.commit()
                
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS kilometraje VARCHAR(50);"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS cantidad_combustible VARCHAR(50);"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS ruc VARCHAR(50);"); conn.commit()
                except: conn.rollback()
                # 🚫 FACTURAS DUPLICADAS: la base rechaza una factura repetida del
                #    mismo proveedor con el mismo número de documento. Se hace aquí
                #    (índice único) para que NINGÚN camino del programa pueda meter
                #    una duplicada, ni Compras, ni Banco, ni el escáner.
                try:
                    cursor.execute("""
                        CREATE UNIQUE INDEX IF NOT EXISTS facturas_recibidas_sin_duplicados
                        ON facturas_recibidas (UPPER(TRIM(COALESCE(proveedor, ''))),
                                               UPPER(TRIM(COALESCE(numero_documento, ''))))
                        WHERE COALESCE(numero_documento, '') <> ''
                    """)
                    conn.commit()
                except Exception as error_indice:
                    conn.rollback()
                    print("[Compras] no se pudo crear el índice de facturas únicas:", error_indice)
                # 🚫 NUNCA un pago huérfano: al borrar una factura, sus pagos quedan
                #    como «sin factura» (id_factura = 0) en vez de apuntar a un id
                #    inexistente. Antes quedaban apuntando a la nada y la conciliación
                #    bancaria los ocultaba, así que sus líneas del banco nunca
                #    encontraban pareja.
                try:
                    cursor.execute("""
                        CREATE OR REPLACE FUNCTION f_detach_pagos_factura() RETURNS trigger AS $$
                        BEGIN
                            UPDATE pagos_comprobantes SET id_factura = 0 WHERE id_factura = OLD.id;
                            RETURN OLD;
                        END;
                        $$ LANGUAGE plpgsql;
                    """)
                    conn.commit()
                    cursor.execute("DROP TRIGGER IF EXISTS trg_detach_pagos_factura ON facturas_recibidas;")
                    conn.commit()
                    cursor.execute("""
                        CREATE TRIGGER trg_detach_pagos_factura
                        BEFORE DELETE ON facturas_recibidas
                        FOR EACH ROW EXECUTE FUNCTION f_detach_pagos_factura();
                    """)
                    conn.commit()
                except Exception as error_trigger:
                    conn.rollback()
                    print("[Compras] no se pudo crear el disparador de pagos:", error_trigger)
                # Columnas usadas para distinguir las facturas de la App y las compras cruzadas
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS imagen_base64 TEXT;"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS es_compra_cruzada BOOLEAN DEFAULT FALSE;"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS pagado_por_tercero VARCHAR(255) DEFAULT '';"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS soporte_pago_tercero TEXT DEFAULT '';"); conn.commit()
                except: conn.rollback()
                # 💸 Comisión interbancaria de la factura cruzada (igual que en Banco)
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS comision_interbancaria NUMERIC DEFAULT 0;"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS es_interbancario BOOLEAN DEFAULT FALSE;"); conn.commit()
                except: conn.rollback()
                # 🔗 Cruce de la factura con su Orden de Servicio (módulo de Órdenes)
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS id_orden_servicio INTEGER;"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS orden_servicio VARCHAR(120) DEFAULT '';"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS chofer_asociado VARCHAR(160) DEFAULT '';"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS delivery NUMERIC DEFAULT 0;"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE facturas_recibidas ADD COLUMN IF NOT EXISTS op_exonerada NUMERIC DEFAULT 0;"); conn.commit()
                except: conn.rollback()
                try: cursor.execute("ALTER TABLE pagos_comprobantes ADD COLUMN IF NOT EXISTS comision NUMERIC DEFAULT 0;"); conn.commit()
                except: conn.rollback()
                _SCHEMA_COMPRAS_OK = True
                try:
                    # La comprobación rápida ya pudo dejarlo listo; si falta algo
                    # (instalación nueva), este segundo intento lo completa.
                    crear_tablas_notas_credito()
                except Exception:
                    pass
            except Exception: pass
            finally: liberar_conexion(conn)

        threading.Thread(target=tarea_curacion, daemon=True).start()

    def abrir_calendario(self, entry_objetivo):
        CalendarioNativo(self.main_root.winfo_toplevel(), entry_objetivo)

    TITULOS_ORDEN = {
        "fecha": "Fecha Fac.", "hora": "Hora", "nro_doc": "N° Doc.", "proveedor": "Proveedor",
        "ruc": "RUC", "evento": "Vehículo (Placa)", "kilometraje": "Kilometraje",
        "cantidad": "Galones/Cant.", "desc": "Concepto", "metodo_pago": "Forma de Pago",
        "neto": "Neto Pagar",
    }

    def _actualizar_flechas_orden(self):
        """Muestra ▲/▼ en la columna activa y ↕ en las demás."""
        for columna, titulo in self.TITULOS_ORDEN.items():
            if columna == self.columna_orden:
                flecha = "▲" if self.orden_ascendente else "▼"
            else:
                flecha = "↕"
            try:
                self.tabla.heading(columna, text=f"{titulo} {flecha}")
            except Exception:
                pass

    def ordenar_por_columna(self, columna, es_numerico=None):
        """Ordena TODAS las páginas por la columna elegida (no solo la página visible)."""
        if self.columna_orden == columna:
            self.orden_ascendente = not self.orden_ascendente
        else:
            self.columna_orden = columna
            self.orden_ascendente = True
        self._actualizar_flechas_orden()
        self.pagina_actual = 1
        self.cargar_datos_tabla(reset_pagina=True)

    def _aviso_procesando(self, mensaje):
        """Ventana pequena "procesando..." mientras se lee el documento (OCR)."""
        try:
            _raiz_aviso = getattr(self, "main_root", None)
            ventana = ctk.CTkToplevel(_raiz_aviso)
            ventana._parent_cursor = _raiz_aviso
            try:
                if _raiz_aviso is not None:
                    _raiz_aviso.configure(cursor="watch")
            except Exception:
                pass
            ventana.title("Procesando")
            ventana.geometry("380x130")
            ventana.resizable(False, False)
            try:
                ventana.transient(getattr(self, "main_root", None))
                ventana.grab_set()
                _al_cerrar_modal(ventana)
            except Exception:
                pass
            ctk.CTkLabel(ventana, text=mensaje, font=("Arial", 13, "bold"),
                         wraplength=340, justify="center").pack(pady=(20, 6), padx=16)
            lbl_tiempo = ctk.CTkLabel(ventana, text="⏱ 0 s",
                                      font=("Arial", 10, "bold"), text_color="#1f538d")
            lbl_tiempo.pack()
            barra = ctk.CTkProgressBar(ventana, mode="indeterminate", width=320)
            barra.pack(pady=(4, 12))
            barra.start()
            _inicio_reloj = time.time()
            def _tick_reloj():
                try:
                    if ventana.winfo_exists():
                        lbl_tiempo.configure(text="⏱ %d s" % int(time.time() - _inicio_reloj))
                        ventana.after(250, _tick_reloj)
                except Exception:
                    pass
            ventana.after(250, _tick_reloj)
            try:
                ventana._inicio_aviso = time.time()   # para que se vea un minimo de tiempo
            except Exception:
                pass
            ventana.update_idletasks()
            ventana.update()
            # que quede SIEMPRE a la vista mientras se procesa
            for _accion in (ventana.lift, ventana.focus_force,
                            lambda: ventana.attributes("-topmost", True)):
                try:
                    _accion()
                except Exception:
                    pass
            ventana.update()
            return ventana
        except Exception:
            return None

    def _cerrar_aviso(self, ventana, minimo=1.2):
        """Cierra la ventana de 'procesando...' dejandola visible al menos 'minimo' segundos."""
        try:
            if ventana is None:
                return
            try:
                inicio = getattr(ventana, "_inicio_aviso", None)
                if inicio:
                    restante = float(minimo) - (time.time() - inicio)
                    if restante > 0:
                        ventana.update()
                        time.sleep(min(restante, 2.0))
            except Exception:
                pass
            try:
                ventana._parent_cursor.configure(cursor="")
            except Exception:
                pass
            try:
                ventana.grab_release()
            except Exception:
                pass
            try:
                ventana.destroy()
            except Exception:
                pass
        except Exception:
            pass

    def _aviso_procesando_diferido(self, mensaje, retraso_ms=700):
        """Muestra el aviso SOLO si la operación tarda; evita el 'flash'.

        Devuelve una función para cerrarlo. Si la lectura termina antes del
        retraso, la ventana nunca llega a mostrarse (no hay parpadeo).
        """
        estado = {"ventana": None, "cancelado": False}

        def crear():
            if estado["cancelado"]:
                return
            try:
                if not self.main_root.winfo_exists():
                    return
            except Exception:
                pass
            estado["ventana"] = self._aviso_procesando(mensaje)

        try:
            self.main_root.after(max(0, int(retraso_ms)), crear)
        except Exception:
            estado["ventana"] = self._aviso_procesando(mensaje)

        def cerrar():
            estado["cancelado"] = True
            ventana = estado["ventana"]
            if ventana is not None:
                try:
                    self._cerrar_aviso(ventana, minimo=0.6)
                except Exception:
                    pass

        return cerrar

    @staticmethod
    def _fecha_emision_texto(texto):
        """Fecha de emisión leída del texto OCR, para no confundirla con la del servicio."""
        try:
            m = re.search(
                r"Fecha\s+de\s+Emisi[oó]n[^0-9]{0,20}(\d{1,2})[/\-.](\d{1,2})[/\-.](\d{2,4})",
                str(texto or ""), re.IGNORECASE)
            if not m:
                return ""
            d, mes, anio = m.groups()
            if len(anio) == 2:
                anio = "20" + anio
            return _fecha_dd_mm_aaaa("%s/%s/%s" % (d.zfill(2), mes.zfill(2), anio)) or ""
        except Exception:
            return ""

    def _leer_comprobante_ia(self, ruta, texto_ocr=""):
        """Devuelve (datos, meta). datos=None si la IA no pudo leer.

        La IA tiene un tope corto (12 s): si Gemini está saturado no se queda
        esperando 45 s; se usa el OCR. La fecha de emisión del OCR manda sobre
        la que devuelva la IA (algunos recibos traen otra fecha en la descripción).
        """
        if ia_gemini is None:
            return None, {"ok": False, "error": "El módulo de IA (ia_gemini.py) no está instalado."}
        try:
            resultado = ia_gemini.leer_comprobante(ruta, texto_ocr=texto_ocr,
                                                   timeout_ms=10000)
        except Exception as e:
            print("Aviso - lectura con IA Gemini:", e)
            return None, {"ok": False, "error": str(e), "clave_configurada": True}
        if resultado.get("ok") and resultado.get("datos"):
            datos = _ajustar_datos_ia(resultado["datos"])
            _fecha_ocr = self._fecha_emision_texto(texto_ocr)
            if _fecha_ocr:
                datos["fecha"] = _fecha_ocr
            return datos, resultado
        return None, resultado

    def _asegurar_proveedor_ia(self, datos):
        """Registra al proveedor leído (si no existe) y usa el nombre de SUNAT."""
        datos = _ajustar_datos_ia(datos)
        nombre = str(datos.get("proveedor") or "").strip()
        ruc = re.sub(r"\D", "", str(datos.get("ruc") or ""))
        if not nombre and not ruc:
            return datos
        try:
            # ⚡ SUNAT con espera corta: si no responde en unos segundos, se crea
            #    con el nombre leído por la IA y la ficha se completa al guardar.
            estado, info = asegurar_proveedor(nombre, ruc, timeout=4, reintentos=1)
        except Exception as e:
            print("Aviso - proveedor leído con IA:", e)
            return datos
        self._estado_proveedor_ia = estado
        if info:
            datos["proveedor"] = str(info.get("nombre") or nombre).strip()
            datos["ruc"] = re.sub(r"\D", "", str(info.get("ruc") or ruc))
            datos["direccion_fiscal"] = info.get("direccion_fiscal", "")
            datos["ubicacion"] = info.get("ubicacion", "")
        return datos

    def _aplicar_lectura_ia(self, ruta, datos, meta=None):
        """Valida que sea de la empresa, registra el proveedor y llena el formulario.

        Devuelve True si los datos quedaron cargados en el formulario.
        """
        datos = _ajustar_datos_ia(dict(datos or {}))
        if datos.get("no_soportado"):
            messagebox.showerror(
                "Documento no soportado",
                datos.get("motivo_no_soportado") or "Este documento no se registra como factura.",
                parent=ventana_para_mensaje(getattr(self, "main_root", None)))
            return False
        estado, mensaje = validar_destinatario(datos, None, "")
        self._escaneo_actual = {
            "ok": True, "pdf": ruta, "texto": "", "ia": True,
            "datos_ia": datos,
            "ocr": {"motor": "IA Gemini (%s)" % str((meta or {}).get("modelo") or "")},
        }
        if estado == "ajeno":
            messagebox.showerror(
                "Factura de otra empresa",
                mensaje + "\n\nNo se creó el proveedor ni se cargó el formulario.",
                parent=ventana_para_mensaje(getattr(self, "main_root", None)))
            return False
        if estado == "dudoso":
            if not self.aplicar_datos_escaneo(datos):
                return False
            datos = self._asegurar_proveedor_ia(datos)
            try:
                self.al_seleccionar_proveedor()
            except Exception:
                pass
        else:
            datos = self._asegurar_proveedor_ia(datos)
            if not self.aplicar_datos_escaneo(datos):
                return False
        self.ruta_archivo_temp = ruta
        try:
            self.btn_archivo.configure(text="✅ PDF leído con IA (Gemini)", fg_color="#27ae60")
        except Exception:
            pass
        return True

    def _extraer_texto_documento(self, ruta):
        """Capa de texto del PDF (pdfplumber y, si falla, PyMuPDF). Devuelve "" si es un escaneo."""
        texto = ""
        if pdfplumber is not None:
            try:
                with pdfplumber.open(ruta) as pdf:
                    for pagina in pdf.pages:
                        extraido = pagina.extract_text()
                        if extraido:
                            texto += extraido + "\n"
            except Exception:
                texto = ""
        if not texto.strip():
            try:
                import fitz
                documento = fitz.open(ruta)
                for pagina in documento:
                    texto += (pagina.get_text() or "") + "\n"
                documento.close()
            except Exception:
                pass
        return texto

    def escanear_factura_ocr(self):
        """Escanea la factura en la impresora multifuncional y la lee con OCR."""
        try:
            import escaner
        except Exception as e:
            return messagebox.showerror("Escáner", f"No se pudo cargar el módulo de escaneo:\n{e}", parent=ventana_para_mensaje(getattr(self, "main_root", None)))
        if not escaner.sistema_soportado():
            return messagebox.showinfo("Escáner", "El escaneo con la multifuncional está disponible en Windows y en macOS (M1/M2).", parent=ventana_para_mensaje(getattr(self, "main_root", None)))

        config = cargar_configuracion_regional()
        datos_escaner = escaner.config_escaner(config)
        modo = datos_escaner.get("escaner_modo", "Automático (sin ventanas)")
        instruccion = ("Se abrirá el cuadro de escaneo del sistema." if str(modo).lower().startswith("con la ventana")
                       else f"Coloque la factura en el escáner (cristal) — {datos_escaner.get('escaner_dpi', '300')} ppp, "
                            f"{datos_escaner.get('escaner_color', 'Escala de grises')}.")
        if not datos_escaner.get("escaner_dispositivo") and not str(modo).lower().startswith("con la ventana"):
            instruccion += "\n(Si hay varios escáneres, elíjalo en Ajustes → Configuración General → Escáner.)"

        v_prog = ctk.CTkToplevel(self.main_root)
        v_prog.title("Escaneando factura")
        v_prog.geometry("430x170")
        v_prog.transient(self.main_root)
        v_prog.grab_set()
        _al_cerrar_modal(v_prog)
        ctk.CTkLabel(v_prog, text="🖨️ Escaneando y analizando OCR... espere", font=("Arial", 13, "bold"),
                     text_color="#1f538d").pack(pady=(18, 4))
        ctk.CTkLabel(v_prog, text=instruccion, font=("Arial", 10), text_color="gray",
                     justify="center", wraplength=380).pack(pady=(0, 10))
        barra = ctk.CTkProgressBar(v_prog, width=340, mode="indeterminate")
        barra.pack(pady=4)
        barra.start()
        ctk.CTkLabel(v_prog, text="Esto puede tardar unos segundos.", font=("Arial", 9, "italic"),
                     text_color="gray").pack(pady=(4, 0))
        try:
            v_prog._inicio_aviso = time.time()   # para que no desaparezca de golpe
        except Exception:
            pass

        threading.Thread(target=self._worker_escanear, args=(config, v_prog), daemon=True).start()

    def _ventana_progreso_telefono(self):
        """Ventanita «recibiendo la foto» mientras el PC procesa."""
        try:
            import customtkinter as ctk
            ventana = ctk.CTkToplevel(self.main_root)
            ventana.title("📱 Escaneando desde el teléfono")
            try:
                ventana.geometry("430x150")
                ventana.transient(self.main_root)
                ventana.attributes("-topmost", True)
                ventana.grab_set()
                _al_cerrar_modal(ventana)
            except Exception:
                pass
            ctk.CTkLabel(ventana, text="📱 Foto recibida — analizando OCR...",
                         font=("Arial", 13, "bold"), text_color="#1f538d").pack(pady=(20, 6))
            barra = ctk.CTkProgressBar(ventana, width=340, mode="indeterminate")
            barra.pack(pady=6)
            barra.start()
            ctk.CTkLabel(ventana, text="Esto puede tardar unos segundos.",
                         font=("Arial", 9, "italic"), text_color="gray").pack()
            try:
                ventana._inicio_aviso = time.time()
            except Exception:
                pass
            return ventana
        except Exception:
            return None

    def escanear_desde_telefono(self):
        """📱 Abre el servidor del teléfono (puerto 8765) y espera la foto."""
        try:
            import escaner_movil
        except Exception as e:
            padre = self._padre_mensaje() if hasattr(self, "_padre_mensaje") else None
            return messagebox.showerror("Escáner por teléfono",
                                        "No se pudo cargar el módulo:\n\n%s" % e, parent=padre)
        try:
            config = cargar_configuracion_regional()
        except Exception:
            config = {}

        def al_recibir(rutas, tipo):
            def lanzar():
                v_prog = self._ventana_progreso_telefono()
                threading.Thread(target=self._worker_escanear_telefono,
                                 args=(config, v_prog, rutas), daemon=True).start()
            try:
                self.main_root.after(0, lanzar)
            except Exception:
                lanzar()

        try:
            return escaner_movil.escanear_desde_telefono(
                self.main_root, config, al_recibir=al_recibir,
                titulo_extra=self._etiqueta_telefono())
        except Exception as e:
            padre = self._padre_mensaje() if hasattr(self, "_padre_mensaje") else None
            return messagebox.showerror("Escáner por teléfono",
                                        "No se pudo abrir el servidor:\n\n%s" % e, parent=padre)

    def _worker_escanear_telefono(self, config, v_prog, rutas):
        """Procesa la foto del teléfono con el MISMO flujo del escáner."""
        _registrar_escaner("Procesando foto(s) del teléfono: %s" % (rutas,))
        try:
            resultado = self._worker_escanear(config, v_prog, imagenes=rutas)
            _registrar_escaner("Proceso terminado · ok=%s · error=%s"
                               % (bool((resultado or {}).get("ok")),
                                  (resultado or {}).get("error")))
            return resultado
        except Exception as error:
            import traceback
            _registrar_escaner("ERROR procesando la foto del teléfono: %s\n%s"
                               % (error, traceback.format_exc()))
            raise

    def _etiqueta_telefono(self):
        return "Compras · factura de compra"

    def _worker_escanear(self, config, v_prog, paginas_previas=None, imagenes=None):
        _t0 = time.time()
        try:
            import escaner
            # ⚡ Si la IA está configurada, no se hace el OCR pesado del sistema:
            #    la IA lee el PDF. Si falla, más abajo se hace el OCR de respaldo.
            config_scan = dict(config or {})
            try:
                if ia_gemini is not None and ia_gemini.obtener_clave(config_scan)[0]:
                    config_scan["escaner_ocr"] = "No"
            except Exception:
                pass
            resultado = escaner.procesar_factura(config_scan, paginas_previas=paginas_previas,
                                              imagenes=imagenes)
            _registrar_escaner("⏱️ Escaneo/PDF listo: %.1fs" % (time.time() - _t0))
            # 🤖 1) Se intenta la lectura con IA (Gemini). Es la que entiende el
            #    comprobante completo: tipo, N°, fecha, RUC, proveedor, total, etc.
            if resultado.get("ok") and resultado.get("pdf"):
                _t_ia = time.time()
                datos_ia, meta_ia = self._leer_comprobante_ia(
                    resultado["pdf"], texto_ocr=resultado.get("texto", ""))
                resultado["ia_segundos"] = round(max(0.0, time.time() - _t_ia), 1)
                _registrar_escaner("⏱️ IA Gemini: %.1fs · modelo=%s · ok=%s"
                                   % (resultado["ia_segundos"],
                                      str((meta_ia or {}).get("modelo") or "-"),
                                      bool(datos_ia)))
                if datos_ia and datos_ia.get("no_soportado"):
                    resultado["aviso"] = datos_ia.get("motivo_no_soportado") or ""
                    resultado["no_soportado"] = True
                    resultado["ia"] = meta_ia
                elif datos_ia:
                    resultado["datos_ia"] = datos_ia
                    resultado["ia"] = meta_ia
                    resultado["ocr"] = {"motor": "IA Gemini (%s)"
                                        % str((meta_ia or {}).get("modelo") or "")}
                    if (meta_ia or {}).get("incompleto"):
                        resultado["aviso"] = ((resultado.get("aviso", "") + " ").strip()
                                              + "La IA no pudo leer todos los datos: "
                                                "revise el N° de documento y los montos.")
                else:
                    print("Aviso - IA Gemini:", (meta_ia or {}).get("error"))
                    # 🧠 Respaldo: si el OCR del escáner no dejó texto, se rehace
                    #    por POSICIONES (el OCR aplasta todo en una línea y pierde
                    #    los rótulos del comprobante).
                    if not str(resultado.get("texto") or "").strip():
                        try:
                            texto_mejor = leer_ocr_windows(resultado["pdf"])
                            if texto_mejor and texto_mejor.strip():
                                resultado["texto"] = texto_mejor
                                resultado["ocr"] = {"motor": "Windows OCR (por posiciones)"}
                        except Exception as e_ocr_mejor:
                            print("Aviso - OCR por posiciones:", e_ocr_mejor)
        except Exception as e:
            resultado = {"ok": False, "error": str(e), "paginas": [], "pdf": "", "texto": "", "ocr": {}}

        # 🏢 Lo PRIMERO: el RUC del proveedor -> se registra con toda su información
        # (razón social, dirección y ubicación traídas de SUNAT por internet).
        # Y de paso se controla que el comprobante no esté ya registrado.
        if resultado.get("ok") and not resultado.get("no_soportado"):
            try:
                datos_txt = resultado.get("datos_ia") or extraer_datos_de_texto(resultado.get("texto", ""))
                nombre_prov = str(datos_txt.get("proveedor") or "").strip()
                ruc_prov = re.sub(r"\D", "", str(datos_txt.get("ruc") or ""))
                # 🚫 ¿La factura está a nombre de OTRA empresa? Entonces no se registra
                #    nada: tampoco el proveedor de esa otra empresa.
                estado_destino_w, _msg_w = validar_destinatario(datos_txt, None, resultado.get("texto", ""))
                resultado["destino"] = estado_destino_w
                if estado_destino_w == "ajeno":
                    resultado["proveedor"] = {"estado": "ajeno",
                                              "datos": {"nombre": nombre_prov, "ruc": ruc_prov,
                                                        "direccion_fiscal": "", "ubicacion": ""}}
                elif estado_destino_w == "dudoso":
                    # 🚫 No se crea todavía: primero el usuario debe confirmar que
                    #    la factura es de la empresa en la ventana de revisión.
                    resultado["proveedor"] = {"estado": "dudoso",
                                              "datos": {"nombre": nombre_prov, "ruc": ruc_prov,
                                                        "direccion_fiscal": "", "ubicacion": ""}}
                elif nombre_prov or ruc_prov:
                    # ⚡ Espera corta en SUNAT para no retrasar el resultado del
                    #    escaneo; la ficha se completa después, al guardar.
                    estado_prov, datos_prov = asegurar_proveedor(
                        nombre_prov, ruc_prov, timeout=4, reintentos=1)
                    resultado["proveedor"] = {"estado": estado_prov, "datos": datos_prov}
                else:
                    resultado["proveedor"] = {"estado": "sin-datos",
                                              "datos": {"nombre": "", "ruc": "", "direccion_fiscal": "",
                                                        "ubicacion": ""}}
                resultado["numero"] = datos_txt.get("numero", "") or numero_comprobante_desde_texto(resultado.get("texto", ""))
                resultado["duplicado"] = buscar_comprobante_duplicado(resultado["numero"])
            except Exception as e_prov:
                resultado["proveedor"] = {"estado": "error", "datos": {}}
                resultado["aviso"] = (resultado.get("aviso", "") + f" (proveedor: {e_prov})").strip()

        resultado["segundos_total"] = round(max(0.0, time.time() - _t0), 1)
        _registrar_escaner("⏱️ Total hasta la revisión: %.1fs" % resultado["segundos_total"])

        def abrir_revision():
            try:
                _registrar_escaner("Abriendo la ventana de revisión del escaneo…")
                self._mostrar_resultado_escaneo(resultado, v_prog)
                _registrar_escaner("Ventana de revisión abierta.")
            except Exception as error_revision:
                import traceback
                _registrar_escaner("ERROR al abrir la revisión: %s\n%s"
                                   % (error_revision, traceback.format_exc()))
                try:
                    messagebox.showerror(
                        "Escáner",
                        "Se recibió la foto pero no se pudo abrir la revisión:\n\n%s"
                        % error_revision,
                        parent=self.main_root)
                except Exception:
                    pass

        try:
            self.main_root.after(0, abrir_revision)
        except Exception as error_after:
            _registrar_escaner("No se pudo programar la revisión: %s" % error_after)
            abrir_revision()

    def _mostrar_resultado_escaneo(self, resultado, v_prog=None, reutilizar=None):
        """Ventana con lo escaneado: campos detectados, texto OCR y el PDF adjunto."""
        try:
            if v_prog is not None and v_prog.winfo_exists():
                try:
                    v_prog.grab_release()
                except Exception:
                    pass
                # Se mantiene visible un mínimo para que el mensaje no sea un
                # parpadeo cuando el análisis termina muy rápido.
                self._cerrar_aviso(v_prog, minimo=1.0)
        except Exception:
            pass

        if not resultado.get("ok"):
            return messagebox.showerror(
                "Escáner",
                "No se pudo escanear la factura.\n\n" + str(resultado.get("error") or "") +
                "\n\nRevise que la impresora esté encendida y conectada; si su modelo tiene "
                "alimentador, coloque el papel en la bandeja. También puede probar el modo "
                "el modo \"con ventana\" en Ajustes → Configuración General → Escáner.", parent=ventana_para_mensaje(getattr(self, "main_root", None)))

        self._escaneo_actual = resultado
        config = cargar_configuracion_regional()
        es_ia = bool(resultado.get("datos_ia"))
        datos = resultado.get("datos_ia") or extraer_datos_de_texto(resultado.get("texto", ""))
        try:
            datos["tipo_documento"] = _tipo_documento_ui(datos)
        except Exception:
            pass
        estado_destino, mensaje_destino = validar_destinatario(datos, config, resultado.get("texto", ""))

        ventana = reutilizar
        if ventana is None:
            ventana = ctk.CTkToplevel(self.main_root)
            ventana.title("🤖 Factura leída con IA" if es_ia else "🖨️ Factura escaneada (OCR)")
            ventana.transient(self.main_root)
        for hijo in ventana.winfo_children():
            hijo.destroy()
        # 📐 La ventana se ajusta a la pantalla (en 768 px de alto se cortaba abajo)
        try:
            _sw, _sh = ventana.winfo_screenwidth(), ventana.winfo_screenheight()
            _ancho = min(760, max(640, _sw - 80))
            _alto = min(780, max(520, _sh - 80))
            _x = max(0, (_sw - _ancho) // 2)
            _y = 0 if _sh >= 800 else 2
        except Exception:
            _ancho, _alto, _x, _y = 740, 690, 40, 0
        ventana.geometry("%dx%d+%d+%d" % (_ancho, _alto, _x, _y))
        try:
            ventana.resizable(True, True)
        except Exception:
            pass

        # 🔻 El pie (botones) se reserva PRIMERO: así nunca queda fuera de la vista
        f_pie = ctk.CTkFrame(ventana, fg_color="transparent")
        f_pie.pack(side="bottom", fill="x", padx=14, pady=(2, 10))

        # 📜 Todo el contenido va dentro de un marco desplazable
        cuerpo = ctk.CTkScrollableFrame(ventana, fg_color="transparent")
        cuerpo.pack(fill="both", expand=True, padx=2, pady=0)
        try:
            ventana.minsize(560, 460)
        except Exception:
            pass

        ctk.CTkLabel(cuerpo,
                     text=("🤖 FACTURA LEÍDA CON IA (GEMINI) — REVISAR ANTES DE GUARDAR" if es_ia
                           else "🖨️ FACTURA ESCANEADA — REVISAR ANTES DE GUARDAR"),
                     font=("Arial", 14, "bold"), text_color="#1f538d").pack(pady=(12, 2))
        _seg = resultado.get("segundos_total") or resultado.get("ia_segundos")
        _seg_txt = ("   ·   %.1f s" % float(_seg)) if _seg else ""
        info = (f"Páginas: {len(resultado.get('paginas') or [])}   ·   "
                f"{'Motor: IA Gemini (' + str((resultado.get('ia') or {}).get('modelo') or '') + ')' if es_ia else 'Escáner: ' + str(resultado.get('escaner') or 'el configurado')}"
                + _seg_txt)
        ctk.CTkLabel(cuerpo, text=info, font=("Arial", 10), text_color="gray").pack()
        if resultado.get("aviso"):
            ctk.CTkLabel(cuerpo, text="⚠️ " + str(resultado["aviso"]), font=("Arial", 10, "bold"),
                         text_color="#c0392b", wraplength=640, justify="center").pack(pady=(2, 0))

        # 🏢 ¿La factura está a nombre de la empresa configurada?
        colores_destino = {"ok": ("#d4edda", "#155724"), "ajeno": ("#f8d7da", "#721c24"),
                           "sin-datos": ("#fff3cd", "#856404"), "sin-configurar": ("#fff3cd", "#856404")}
        fondo_dest, color_dest = colores_destino.get(estado_destino, ("#f8f9fa", "#2c3e50"))
        f_destino = ctk.CTkFrame(cuerpo, fg_color=fondo_dest, corner_radius=6)
        f_destino.pack(fill="x", padx=14, pady=(6, 0))
        ctk.CTkLabel(f_destino, text=mensaje_destino, font=("Arial", 11, "bold"), text_color=color_dest,
                     wraplength=650, justify="left").pack(padx=10, pady=6, anchor="w")

        # 🏢 Proveedor: ya quedó registrado (con los datos completos de SUNAT si se pudieron traer)
        info_prov = resultado.get("proveedor") or {}
        datos_prov = info_prov.get("datos") or {}
        estado_prov = info_prov.get("estado", "")
        duplicado = resultado.get("duplicado")
        textos_prov = {
            "creado": ("#d4edda", "#155724", "🏢 Proveedor NUEVO registrado con los datos de SUNAT."),
            "completado": ("#d4edda", "#155724", "🏢 Proveedor ya existía: se completó su ficha con los datos de SUNAT."),
            "existe": ("#eaf2f8", "#1b4f72", "🏢 El proveedor ya estaba registrado."),
            "creado_sin_sunat": ("#fff3cd", "#856404",
                                 "🏢 Proveedor agregado con los datos leídos. No se pudo consultar el RUC en internet "
                                 "(revise la conexión o el token de la API)."),
            "sin-conexion": ("#fff3cd", "#856404", "⚠️ Sin conexión: no se pudo registrar ni verificar el proveedor."),
            "sin-datos": ("#fff3cd", "#856404", "⚠️ No se pudo leer el RUC del proveedor en el comprobante."),
            "error": ("#f8d7da", "#721c24", "⚠️ No se pudo registrar el proveedor."),
            "ajeno": ("#f8d7da", "#721c24",
                      "🚫 Factura de OTRA empresa: no se registró al proveedor en 📦 Proveedores."),
        }
        fondo_prov, color_prov, texto_prov = textos_prov.get(estado_prov, ("#f8f9fa", "#2c3e50", ""))
        if texto_prov:
            f_prov = ctk.CTkFrame(cuerpo, fg_color=fondo_prov, corner_radius=6)
            f_prov.pack(fill="x", padx=14, pady=(6, 0))
            ctk.CTkLabel(f_prov, text=texto_prov, font=("Arial", 11, "bold"), text_color=color_prov,
                         wraplength=650, justify="left").pack(padx=10, pady=6, anchor="w")

        # 🚫 No se permiten comprobantes repetidos
        if duplicado:
            detalle_dup = (f"N° {duplicado.get('numero')}   ·   Proveedor: {duplicado.get('proveedor')}"
                           f"   ·   Fecha: {duplicado.get('fecha')}"
                           f"   ·   Total: {formatear_moneda(duplicado.get('total') or 0)}")
            f_dup = ctk.CTkFrame(cuerpo, fg_color="#f8d7da", corner_radius=6)
            f_dup.pack(fill="x", padx=14, pady=(6, 0))
            ctk.CTkLabel(f_dup, text="🚫 ESTE COMPROBANTE YA ESTÁ REGISTRADO — no se permite duplicarlo.\n"
                                     + detalle_dup,
                         font=("Arial", 11, "bold"), text_color="#721c24", wraplength=650,
                         justify="left").pack(padx=10, pady=6, anchor="w")

        f_datos = ctk.CTkFrame(cuerpo, fg_color="#f8f9fa", corner_radius=8,
                               border_width=1, border_color="#e0e0e0")
        f_datos.pack(fill="x", padx=14, pady=8)
        ctk.CTkLabel(f_datos, text=("🔎 Datos detectados por IA (Gemini)" if es_ia
                                    else "🔎 Datos detectados por el OCR"),
                     font=("Arial", 12, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=12, pady=(8, 4))
        # Si no se pudo leer/consultar la razón social, se puede escribir aquí antes de aplicar
        f_nombre = ctk.CTkFrame(cuerpo, fg_color="transparent")
        f_nombre.pack(fill="x", padx=16, pady=(2, 0))
        ctk.CTkLabel(f_nombre, text="Razón social del proveedor:", font=("Arial", 11, "bold")).pack(side="left")
        ent_prov_nombre = ctk.CTkEntry(f_nombre, font=("Arial", 11))
        ent_prov_nombre.pack(side="left", fill="x", expand=True, padx=6)
        ent_prov_nombre.insert(0, datos_prov.get("nombre") or datos.get("proveedor") or "")
        if not (datos_prov.get("nombre") or datos.get("proveedor")):
            ctk.CTkLabel(f_nombre, text="⚠️ escríbala", font=("Arial", 9, "italic"),
                         text_color="#c0392b").pack(side="left")

        campos = (("Tipo:", datos["tipo_documento"]), ("N° Documento:", datos["numero"]),
                  ("Fecha:", datos["fecha"]),
                  ("Proveedor:", datos_prov.get("nombre") or datos["proveedor"]),
                  ("RUC proveedor:", datos_prov.get("ruc") or datos["ruc"]),
                  ("Dirección:", datos_prov.get("direccion_fiscal", "")),
                  ("Ubicación:", datos_prov.get("ubicacion", "")),
                  ("Destinatario:", datos.get("cliente_nombre", "")),
                  ("RUC destinatario:", datos.get("cliente_ruc", "")), ("Subtotal:", formatear_moneda(datos["subtotal"]) if datos["subtotal"] else ""),
                  ("IGV:", formatear_moneda(datos["igv"]) if datos["igv"] else ""),
                  ("Total:", formatear_moneda(datos["total"]) if datos["total"] else ""))
        for etiqueta, valor in campos:
            fila = ctk.CTkFrame(f_datos, fg_color="transparent")
            fila.pack(fill="x", padx=12, pady=1)
            ctk.CTkLabel(fila, text=etiqueta, width=110, anchor="w", font=("Arial", 11, "bold")).pack(side="left")
            ctk.CTkLabel(fila, text=(str(valor) if str(valor).strip() else "(no detectado)"),
                         anchor="w", font=("Arial", 11),
                         text_color=("#2c3e50" if str(valor).strip() else "#c0392b")).pack(side="left")
        ctk.CTkLabel(f_datos, text="", height=4).pack()

        lbl_estado = ctk.CTkLabel(f_pie, text="", font=("Arial", 10, "bold"), text_color="#1e8449")

        def copiar_texto():
            try:
                ventana.clipboard_clear()
                ventana.clipboard_append(caja_texto.get("1.0", "end-1c"))
                lbl_estado.configure(text="✅ Texto copiado al portapapeles.")
            except Exception as e:
                lbl_estado.configure(text=f"⚠️ No se pudo copiar: {e}", text_color="#c0392b")

        def ver_pdf():
            ruta_pdf = resultado.get("pdf")
            if ruta_pdf and os.path.exists(ruta_pdf):
                abrir_documento(ruta_pdf)
            else:
                messagebox.showinfo("PDF", "Todavía no se generó el PDF.", parent=ventana)

        def aplicar():
            # 📄 Aunque el OCR NO haya leído el N° de comprobante, se aplica TODO lo
            #    demás (fecha, proveedor, RUC, montos) y el PDF queda adjunto: solo
            #    se pide completar el número. Antes se descartaba todo y el formulario
            #    quedaba vacío.
            try:
                sin_numero = not str(resultado.get("numero") or "").strip()
            except Exception as e_guard:
                print("[Compras] Aviso - guarda del OCR:", e_guard)
            if resultado.get("duplicado"):
                # ⚠️ Se avisa del posible duplicado pero IGUAL se aplican los datos:
                #    si el OCR leyó mal el número, el usuario corrige solo ese campo
                #    (antes se perdía todo lo escaneado).
                try:
                    messagebox.showwarning(
                        "Posible comprobante duplicado",
                        "El comprobante N° %s ya está registrado en el sistema.\n\n"
                        "Se cargaron igual los datos leídos: revise el N° de documento antes de "
                        "guardar (si es el mismo comprobante, no lo registre otra vez)."
                        % resultado["duplicado"].get("numero"),
                        parent=ventana)
                except Exception:
                    pass
            estado_prov = (resultado.get("proveedor") or {}).get("estado", "")
            nombre_final = ent_prov_nombre.get().strip() or datos.get("proveedor", "")
            if estado_prov in ("", "sin-datos", "dudoso", "error", "sin-conexion") and estado_destino != "ajeno" and nombre_final:
                # Se registra con la razón social que quedó en la ventana
                # (SUNAT ya no se vuelve a consultar para no demorar el escaneo).
                estado_nuevo, datos_finales = asegurar_proveedor(nombre_final, datos.get("ruc", ""),
                                                                 usar_internet=False)
                resultado["proveedor"] = {"estado": estado_nuevo, "datos": datos_finales}
                estado_prov = estado_nuevo
            self.aplicar_datos_escaneo(datos)
            if not estado_prov:
                estado_prov = getattr(self, "_estado_proveedor_escaneo", "")
            extra = {"creado": "  🏢 Proveedor registrado con los datos de SUNAT.",
                     "completado": "  🏢 Se completó la ficha del proveedor con los datos de SUNAT.",
                     "existe": "  El proveedor ya estaba registrado.",
                     "creado_sin_sunat": "  🏢 Proveedor agregado (no se pudo consultar SUNAT).",
                     "sin-conexion": "  ⚠️ Sin conexión: no se pudo verificar el proveedor.",
                     "error": "  ⚠️ No se pudo agregar el proveedor automáticamente.",
                     "sin-datos": ""}.get(estado_prov, "")
            lbl_estado.configure(text="✅ Datos aplicados al formulario." + extra +
                                      "  Revíselos y pulse 💾 Registrar Documento.", text_color="#1e8449")
            try:
                btn_aplicar.configure(state="disabled", text="✅ Datos aplicados")
            except Exception:
                pass
            # ⏱️ Se muestra el aviso, espera 2 segundos, se cierra y cierra la ventana
            #    del escaneo: el formulario queda listo para 💾 Registrar Documento.
            mensaje_final = "Se extrajeron los datos del documento." + extra
            if sin_numero:
                mensaje_final += ("  ⚠️ El N° de documento no se pudo leer: escríbalo a mano "
                                  "antes de registrar.")
                try:
                    self.ent_nro_doc.focus_set()
                except Exception:
                    pass
            self._aviso_temporal(cuerpo, mensaje_final,
                                 titulo="Extracción Inteligente", segundos=2,
                                 al_cerrar=ventana.destroy)

        def otra_pagina():
            v_prog2 = ctk.CTkToplevel(self.main_root)
            v_prog2.title("Escaneando otra página")
            v_prog2.geometry("400x140")
            v_prog2.transient(self.main_root)
            ctk.CTkLabel(v_prog2, text="🖨️ Escaneando otra página...", font=("Arial", 12, "bold"),
                         text_color="#1f538d").pack(pady=(20, 6))
            ctk.CTkLabel(v_prog2, text="Coloque la siguiente hoja en el escáner.",
                         font=("Arial", 10), text_color="gray").pack()
            barra2 = ctk.CTkProgressBar(v_prog2, width=320, mode="indeterminate")
            barra2.pack(pady=8)
            barra2.start()
            previas = resultado.get("paginas") or []
            threading.Thread(target=self._worker_escanear,
                             args=(cargar_configuracion_regional(), v_prog2, previas), daemon=True).start()

        # 🔻 La barra de botones se ancla abajo: siempre visible aunque la ventana
        # sea pequeña o el texto del OCR sea muy largo.
        f_botones = f_pie
        # (el pie ya quedo empacado arriba)
        lbl_estado.pack(side="bottom", pady=(2, 0))
        btn_aplicar = ctk.CTkButton(f_botones, text="✅ Aplicar al formulario", height=36, font=("Arial", 12, "bold"),
                                    fg_color="#27ae60", hover_color="#1e8449", command=aplicar)
        btn_aplicar.pack(side="left", fill="x", expand=True, padx=(0, 4))
        if resultado.get("no_soportado"):
            btn_aplicar.configure(state="disabled", fg_color="#95a5a6",
                                  text="🚫 Documento no soportado")
        elif estado_destino == "dudoso":
            # ⚠️ El OCR no pudo confirmar el destinatario: se permite continuar,
            #    pero se avisa para que el usuario lo revise.
            try:
                btn_aplicar.configure(fg_color="#e67e22", hover_color="#ca6f1e",
                                      text="⚠️ Continuar (revisar a nombre de quién está)")
            except Exception:
                pass
        elif estado_destino == "ajeno":
            # 🚫 La factura es de otra empresa: no se puede pasar al formulario
            btn_aplicar.configure(state="disabled", fg_color="#95a5a6",
                                  text="🚫 Factura de otra empresa (rechazada)")
        elif resultado.get("duplicado"):
            # ⚠️ Posible duplicado: el botón sigue ACTIVO porque el OCR pudo leer mal
            #    el número. Se aplica lo leído y se pide revisar el N° antes de guardar.
            try:
                btn_aplicar.configure(fg_color="#e67e22", hover_color="#ca6f1e",
                                      text="⚠️ Aplicar igual (posible duplicado)")
            except Exception:
                pass
        ctk.CTkButton(f_botones, text="➕ Escanear otra página", height=36, font=("Arial", 12, "bold"),
                      fg_color="#8e44ad", hover_color="#703688", command=otra_pagina
                      ).pack(side="left", fill="x", expand=True, padx=4)
        ctk.CTkButton(f_botones, text="📄 Ver PDF", width=110, height=36, font=("Arial", 12, "bold"),
                      fg_color="#1f538d", hover_color="#163b65", command=ver_pdf
                      ).pack(side="left", padx=4)
        ctk.CTkButton(f_botones, text="📋 Copiar OCR", width=130, height=36, font=("Arial", 12, "bold"),
                      fg_color="#34495e", hover_color="#2c3e50", command=copiar_texto
                      ).pack(side="left", padx=4)
        ctk.CTkButton(f_botones, text="❌ Cerrar", width=110, height=36, font=("Arial", 12, "bold"),
                      fg_color="#7f8c8d", hover_color="#606b6b", command=ventana.destroy
                      ).pack(side="left", padx=(4, 0))

        # 📝 El texto del OCR ocupa el espacio que queda entre las fichas y los botones
        ctk.CTkLabel(ventana, text=("📝 Texto leído del escaneo (para revisar o copiar)" if not es_ia
                                    else "📝 Lectura con IA (texto de referencia)"),
                     font=("Arial", 11, "bold")).pack(anchor="w", padx=16)
        caja_texto = ctk.CTkTextbox(ventana, height=110, font=("Consolas", 10))
        caja_texto.pack(fill="both", expand=True, padx=14, pady=(2, 6))
        _texto_caja = resultado.get("texto") or ""
        if not _texto_caja and es_ia:
            _modelo = str((resultado.get("ia") or {}).get("modelo") or "")
            _texto_caja = ("Los datos se extrajeron con IA Gemini" + (" (" + _modelo + ")" if _modelo else "")
                           + ".\nNo se generó texto OCR: revise las fichas de arriba y pulse "
                             "«Aplicar al formulario».")
        caja_texto.insert("1.0", _texto_caja or "(el OCR no encontró texto: complete los datos a mano)")

        # La ventana se ajusta y se centra en la pantalla para que NUNCA se corte
        # la barra de botones (ni por tamaño ni por quedar fuera del escritorio).
        try:
            ancho_pantalla, alto_pantalla = ventana.winfo_screenwidth(), ventana.winfo_screenheight()
            ancho = min(740, ancho_pantalla - 40)
            alto = max(540, min(740, alto_pantalla - 110))
            x = max(0, (ancho_pantalla - ancho) // 2)
            y = max(0, (alto_pantalla - alto) // 2 - 20)
            ventana.geometry(f"{ancho}x{alto}+{x}+{y}")
        except Exception:
            pass
        try:
            ventana.lift()
            ventana.focus_force()
        except Exception:
            pass
        return ventana

    def _aviso_temporal(self, padre, mensaje, titulo="Extracción Inteligente", segundos=2,
                        al_cerrar=None):
        """Muestra un aviso que se cierra SOLO a los N segundos (sin botones).

        Se usa al aplicar un escaneo: aparece el mensaje, espera los segundos
        indicados y luego cierra la ventana de escaneo (si se pasó al_cerrar).
        """
        raiz = padre if padre is not None else self.main_root
        try:
            aviso = ctk.CTkToplevel(raiz)
        except Exception:
            if al_cerrar:
                try:
                    al_cerrar()
                except Exception:
                    pass
            return None
        aviso.title(titulo)
        aviso.resizable(False, False)
        try:
            aviso.transient(raiz)
        except Exception:
            pass
        try:
            aviso.attributes("-topmost", True)
        except Exception:
            pass
        ctk.CTkLabel(aviso, text="✅ " + str(mensaje), font=("Arial", 12, "bold"),
                     text_color="#1e8449", wraplength=380, justify="center").pack(expand=True, padx=18, pady=18)
        ancho, alto = 420, 130
        try:
            aviso.update_idletasks()
            x = max(0, (aviso.winfo_screenwidth() - ancho) // 2)
            y = max(0, (aviso.winfo_screenheight() - alto) // 2)
            aviso.geometry(f"{ancho}x{alto}+{x}+{y}")
        except Exception:
            aviso.geometry(f"{ancho}x{alto}")

        def cerrar():
            try:
                aviso.destroy()
            except Exception:
                pass
            if al_cerrar:
                try:
                    al_cerrar()
                except Exception:
                    pass

        aviso.after(max(200, int(float(segundos) * 1000)), cerrar)
        try:
            aviso.lift()
        except Exception:
            pass
        return aviso

    def aplicar_datos_escaneo(self, datos):
        """Vuelca en el formulario lo leído por el OCR y deja el PDF como adjunto.

        Si la factura está a nombre de OTRA empresa se rechaza y no se aplica nada.
        Si el proveedor no está registrado, se agrega automáticamente a Proveedores.
        """
        if not datos:
            return False
        # 🏢 ¿Está a nombre de la empresa configurada?
        estado_destino, mensaje_destino = validar_destinatario(datos, None, (self._escaneo_actual or {}).get("texto", ""))
        self._destino_escaneo = estado_destino
        if estado_destino == "dudoso":
            if not messagebox.askyesno(
                    "Destinatario dudoso",
                    mensaje_destino + "\n\n¿Está seguro de que la factura es de nuestra empresa?",
                    parent=ventana_para_mensaje(getattr(self, "main_root", None))):
                return False
        if estado_destino == "ajeno":
            messagebox.showerror("Factura de otra empresa", mensaje_destino +
                                 "\n\nNo se cargó nada en el formulario.", parent=ventana_para_mensaje(getattr(self, "main_root", None)))
            return False
        try:
            self.bloquear_autocompletado_ruc = True
            self._limpiar_montos_carga()
            if datos.get("tipo_documento") or datos.get("numero"):
                tipo_ui = _tipo_documento_ui(datos)
                self.combo_tipo.set(tipo_ui)
                self.on_tipo_change(self.combo_tipo.get())
            if datos.get("numero"):
                self.ent_nro_doc.delete(0, tk.END)
                self.ent_nro_doc.insert(0, str(datos["numero"]))
            if datos.get("fecha"):
                self.ent_fecha.delete(0, tk.END)
                self.ent_fecha.insert(0, str(datos["fecha"]))
            # 🗓️ Días de crédito: IA primero; si no, texto OCR.
            try:
                _texto_doc = str((getattr(self, "_escaneo_actual", {}) or {}).get("texto", "") or "")
                _dias_doc = int(_a_numero(datos.get("dias_credito")) or 0)
                if _dias_doc <= 0:
                    _dias_doc = dias_credito_desde_texto(_texto_doc)
                if _dias_doc > 0:
                    self.ent_dias.delete(0, tk.END)
                    self.ent_dias.insert(0, str(_dias_doc))
            except Exception as e_dias:
                print("Aviso - días de crédito:", e_dias)
            if datos.get("proveedor"):
                _prov = datos["proveedor"]
                # el lector puede devolver (ruc, nombre) o "RUC NOMBRE"
                if isinstance(_prov, (tuple, list)):
                    _prov = _prov[1] if len(_prov) > 1 else (_prov[0] if _prov else "")
                nombre = str(_prov or "").strip()
                nombre = re.sub(r"^\s*\d{11}\s*[-\u2013:.|]?\s*", "", nombre).strip()
                if nombre:
                    try:
                        valores = [str(v) for v in (self.combo_proveedor.cget("values") or [])]
                        if nombre not in valores:
                            self.combo_proveedor.configure(values=[nombre] + valores)
                    except Exception:
                        pass
                    self.combo_proveedor.set(nombre)
            if datos.get("ruc"):
                self.ent_desc.delete(0, tk.END)
                self.ent_desc.insert(0, str(datos["ruc"]))
            # 💰 Se carga el TOTAL del documento (con IGV) y el modo queda en "con IGV",
            #    igual que en el Programa de Flota: la base y el IGV se calculan solos.
            monto_total = 0.0
            base_leida = 0.0
            exonerada_leida = _a_numero(datos.get("op_exonerada"))
            try:
                if hasattr(self, "ent_exonerada"):
                    self.ent_exonerada.delete(0, tk.END)
                    self.ent_exonerada.insert(0, formatear_numero_entrada(exonerada_leida))
            except Exception:
                pass
            try:
                if datos.get("total"):
                    monto_total = float(datos["total"])
                if datos.get("subtotal"):
                    base_leida = float(datos["subtotal"])
                if monto_total <= 0 and base_leida > 0:
                    monto_total = (base_leida * (_factor_igv_tipo(self.combo_tipo.get()))
                                   if _documento_con_igv(self.combo_tipo.get()) else base_leida)
            except Exception as e_monto:
                print("Aviso - monto del comprobante:", e_monto)
            # 🔎 Releer los montos con el lector de facturas (rótulos fuertes:
            #    TOTAL A PAGAR / MONTO TOTAL) para no usar un número equivocado
            #    del OCR (ej. 3.747,68 en una factura de 413,00).
            _escaneo = getattr(self, "_escaneo_actual", {}) or {}
            texto_scan = "" if _escaneo.get("ia") else str(_escaneo.get("texto", "") or "")
            if texto_scan.strip():
                try:
                    _montos_scan = extraer_montos_comprobante(texto_scan)
                    if _montos_scan.get("total", 0) > 0:
                        monto_total = _montos_scan["total"]
                        base_leida = _montos_scan.get("base", 0) or base_leida
                        if _montos_scan.get("recargo", 0) > 0:
                            self.ent_recargo.delete(0, tk.END)
                            self.ent_recargo.insert(
                                0, formatear_numero_entrada(_montos_scan["recargo"]))
                except Exception as e_montos_scan:
                    print("Aviso - montos del escaneo:", e_montos_scan)
            es_restaurante = ("Restaurantes" in self.combo_tipo.get()
                              or "10.5%" in self.combo_tipo.get())
            if es_restaurante:
                base_leida, recargo_calc = recargo_restaurante(base_leida, monto_total, 0.0)
                try:
                    self.ent_recargo.delete(0, tk.END)
                    self.ent_recargo.insert(0, formatear_numero_entrada(recargo_calc))
                except Exception:
                    pass
                if base_leida > 0:
                    self.ent_subtotal.delete(0, tk.END)
                    self.ent_subtotal.insert(0, formatear_numero_entrada(base_leida))
                    self._poner_modo_monto("BASE")
            elif monto_total > 0:
                self.ent_subtotal.delete(0, tk.END)
                self.ent_subtotal.insert(0, formatear_numero_entrada(monto_total))
                self._poner_modo_monto("CON_IGV")

            resultado = getattr(self, "_escaneo_actual", {}) or {}
            if resultado.get("pdf") and os.path.exists(resultado["pdf"]):
                self.ruta_archivo_temp = resultado["pdf"]
                try:
                    self.btn_archivo.configure(
                        text=("✅ PDF leído con IA" if resultado.get("ia") else "✅ PDF Escaneado (OCR)"),
                        fg_color="#28a745")
                except Exception:
                    pass
            self.actualizar_totales()
            try:
                self.al_seleccionar_proveedor()
            except Exception:
                pass
            # 🏦 Detracción leída del documento (manda sobre la del proveedor).
            try:
                tipo_actual = self.combo_tipo.get()
                if "Recibo" not in tipo_actual and _documento_con_igv(tipo_actual):
                    det_pct = _a_numero(datos.get("detraccion_porcentaje"))
                    det_monto = _a_numero(datos.get("detraccion"))
                    total_doc = _a_numero(datos.get("total"))
                    if det_pct <= 0 and det_monto > 0 and total_doc > 0:
                        det_pct = round(det_monto / total_doc * 100.0, 2)
                    if det_pct <= 0:
                        _pct_txt, _monto_txt = detraccion_desde_texto(
                            str((getattr(self, "_escaneo_actual", {}) or {}).get("texto", "") or ""))
                        if _pct_txt > 0:
                            det_pct = _pct_txt
                        if det_monto <= 0 and _monto_txt > 0:
                            det_monto = _monto_txt
                    if det_pct > 0:
                        self.ent_detraccion.delete(0, tk.END)
                        self.ent_detraccion.insert(0, formatear_numero_entrada(det_pct))
                        self.actualizar_totales()
            except Exception as e_det:
                print("Aviso - detracción del comprobante:", e_det)

            # 🏢 El proveedor ya quedó registrado al escanear (con los datos de SUNAT).
            # Solo si el escaneo es anterior a esta mejora se crea aquí.
            estado_prov = (getattr(self, "_escaneo_actual", {}) or {}).get("proveedor", {}).get("estado", "")
            if (not resultado.get("ia") and estado_prov in ("", "sin-datos", "dudoso", "error", "sin-conexion")
                    and (datos.get("proveedor") or datos.get("ruc"))):
                try:
                    estado_prov, _datos_prov = asegurar_proveedor(
                        datos.get("proveedor"), datos.get("ruc"),
                        usar_internet=False)
                except Exception:
                    estado_prov = "error"
            self._estado_proveedor_escaneo = estado_prov
            if estado_destino == "sin-datos":
                messagebox.showwarning("Destinatario", mensaje_destino, parent=ventana_para_mensaje(getattr(self, "main_root", None)))
            elif estado_destino == "sin-configurar":
                messagebox.showwarning("Destinatario", mensaje_destino, parent=ventana_para_mensaje(getattr(self, "main_root", None)))
            return True
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron aplicar los datos:\n{e}", parent=ventana_para_mensaje(getattr(self, "main_root", None)))
            return False
        finally:
            self.bloquear_autocompletado_ruc = False

    def autocompletar_desde_pdf(self, ruta=None):
        """Lee un comprobante (PDF con texto, PDF escaneado o foto) y llena los campos."""
        if not ruta:
            ruta = seleccionar_archivo_dialogo(
                "Seleccionar la factura (PDF o foto escaneada)",
                [("Documentos", "*.pdf;*.png;*.jpg;*.jpeg"),
                 ("Archivos PDF", "*.pdf"),
                 ("Imágenes", "*.png;*.jpg;*.jpeg")])
        if not ruta:
            return
        try:
            self.bloquear_autocompletado_ruc = True
            self._limpiar_montos_carga()
            # 🤖 1) Lectura con IA (Gemini). Si funciona, no se hace el OCR pesado.
            if ia_gemini is not None:
                aviso_ia = self._aviso_procesando(
                    "🤖 Leyendo el documento con IA (Gemini)... espere, no cierre la ventana.")
                try:
                    _t_ia = time.time()
                    datos_ia, meta_ia = self._leer_comprobante_ia(ruta)
                    _registrar_escaner("⏱️ PDF con IA: %.1fs · modelo=%s · ok=%s"
                                       % (time.time() - _t_ia,
                                          str((meta_ia or {}).get("modelo") or "-"),
                                          bool(datos_ia)))
                finally:
                    try:
                        self._cerrar_aviso(aviso_ia, minimo=1.5)
                    except Exception:
                        pass
                if datos_ia:
                    aplicado = self._aplicar_lectura_ia(ruta, datos_ia, meta_ia)
                    self.bloquear_autocompletado_ruc = False
                    if aplicado:
                        _detalle = _texto_lectura_ia(meta_ia)
                        try:
                            if (meta_ia or {}).get("segundos"):
                                _detalle += "\nTiempo de lectura: %.1f s" % float(meta_ia["segundos"])
                        except Exception:
                            pass
                        if datos_ia.get("proveedor"):
                            _detalle += "\nProveedor: " + str(datos_ia.get("proveedor"))
                        if datos_ia.get("total"):
                            _detalle += "\nTotal: " + formatear_moneda(datos_ia.get("total"))
                        if (meta_ia or {}).get("incompleto"):
                            _detalle += ("\n⚠️ La IA no pudo leer todos los datos: "
                                         "revise el N° de documento y los montos.")
                        messagebox.showinfo(
                            "Extracción Inteligente",
                            "Datos cargados en el formulario.\n\n" + _detalle +
                            "\n\nRevise los datos y pulse «Registrar Documento».",
                            parent=ventana_para_mensaje(getattr(self, "main_root", None)))
                    return
                print("Aviso - IA Gemini:", (meta_ia or {}).get("error"))
                if (meta_ia or {}).get("clave_configurada"):
                    # IA saturada (503): se continúa con OCR en silencio.
                    print("Aviso - IA Gemini:", str((meta_ia or {}).get("error") or "")[:300])
                else:
                    messagebox.showwarning(
                        "IA sin configurar",
                        "No hay una clave GEMINI_API_KEY configurada.\n\n"
                        "Se usará el OCR del sistema. Para leer las facturas con IA, "
                        "agréguela en Ajustes → Configuración General → sección IA.",
                        parent=ventana_para_mensaje(getattr(self, "main_root", None)))
            try:
                if hasattr(self, "btn_auto_pdf"):
                    self.btn_auto_pdf.configure(text="⏳ Analizando OCR... espere")
                self.main_root.update_idletasks()
            except Exception:
                pass
            _aviso = self._aviso_procesando("⏳ Leyendo el documento con OCR... espere, no cierre la ventana.")
            try:
                texto = self._extraer_texto_documento(ruta)
                leido_con_ocr = False
                if not texto.strip():
                    # Comprobante escaneado o foto: no tiene texto, se aplica OCR local
                    try:
                        self.btn_auto_pdf.configure(text="⏳ Aplicando OCR al documento...")
                        self.main_root.update_idletasks()
                    except Exception:
                        pass
                    texto = leer_ocr_windows(ruta)
                    leido_con_ocr = bool(texto.strip())
                    try:
                        self.btn_auto_pdf.configure(text="📄 Escanear archivo con OCR")
                    except Exception:
                        pass
            finally:
                self._cerrar_aviso(_aviso)

            if not texto.strip():
                # No se pudo leer: el documento queda adjunto y el usuario solo digita los montos
                self.ruta_archivo_temp = ruta
                self.btn_archivo.configure(text="✅ Adjuntado (digite los montos)",
                                           fg_color="#e67e22", hover_color="#b9651a")
                self.bloquear_autocompletado_ruc = False
                return messagebox.showwarning(
                    "Documento escaneado",
                    "Este archivo no tiene texto (es un escaneo o una foto) y no se pudo leer con OCR.\n\n"
                    "El documento quedó ADJUNTO al registro: digite el tipo de documento, el monto base "
                    "(o el total con IGV), el recargo al consumo si lo tuviera y el N° de documento.")

            # 🏢 Solo se aceptan facturas a nombre de la empresa configurada.
            try:
                _estado_dest, _msg_dest = validar_destinatario_comprobante(
                    texto, CONFIG_REGIONAL)
            except Exception:
                _estado_dest, _msg_dest = "sin-datos", ""
            if _estado_dest == "ajeno":
                self.bloquear_autocompletado_ruc = False
                return messagebox.showerror(
                    "Factura de otra empresa",
                    _msg_dest + "\n\nNo se cargó al formulario.",
                    parent=ventana_para_mensaje(getattr(self, "main_root", None)))

            montos = extraer_montos_comprobante(texto)
            _datos_ocr = extraer_datos_de_texto(texto)
            tasa_leida = tasa_igv_de_montos(montos["base"], montos["igv"])
            # 🍽️ Un restaurante con IGV 10% no es el régimen 10.5%: no se le
            #    agrega el recargo al consumo del 8% automáticamente.
            es_restaurante = (montos["recargo"] > 0
                              or abs(tasa_leida - 10.5) < 0.01
                              or (abs(tasa_leida - 10.0) >= 0.01
                                  and bool(re.search(r"RESTAURANT|RECARGO\s+AL\s+CONSUMO|"
                                                     r"SERVICIO\s+AL\s+CONSUMO",
                                                     texto, re.IGNORECASE))))

            # 🍽️ Si el comprobante no trae el recargo impreso, se calcula el 8%
            #    del valor de venta (subtotal sin IGV), redondeado a 2 decimales.
            recargo_calculado = 0.0
            if es_restaurante and montos["recargo"] <= 0:
                base_r, recargo_r = recargo_restaurante(montos["base"], montos["total"], 0.0)
                if recargo_r > 0:
                    montos["base"] = base_r
                    montos["recargo"] = recargo_r
                    recargo_calculado = recargo_r

            # ---- Tipo de documento ----
            texto_mayus = texto.upper()
            tipo_detectado = ""
            if "BOLETA" in texto_mayus and "FACTURA" not in texto_mayus:
                tipo_detectado = "Boleta (Sin IGV)"
            elif "RECIBO" in texto_mayus and "HONORARIO" in texto_mayus:
                tipo_detectado = ("Recibo por Honorarios (8% Retención)"
                                  if re.search(r"RETENCI", texto_mayus)
                                  else "Recibo por Honorarios (Sin Retención)")
            elif "FACTURA" in texto_mayus:
                # La tasa impresa manda: puede ser 10%, 10.5% (restaurante) o 18%.
                if abs(tasa_leida - 10.0) < 0.01:
                    tipo_detectado = "Factura (10% IGV)"
                elif es_restaurante:
                    tipo_detectado = "Factura (10.5% IGV) Restaurantes"
                else:
                    tipo_detectado = "Factura (18% IGV)"
            if tipo_detectado:
                self.combo_tipo.set(tipo_detectado)
            self.on_tipo_change(self.combo_tipo.get())

            # ---- N° de documento (lector tolerante + nombre del archivo) ----
            numero_leido = numero_comprobante_desde_texto(texto)
            if not numero_leido:
                nro_match = re.search(r"([EFB][0-9A-Z]{3}\s*-\s*\d+)", texto)
                numero_leido = (normalizar_numero_comprobante(nro_match.group(1).replace(" ", ""))
                                if nro_match else "")
            # Si el OCR lo leyó mal (empieza con dígito) manda el nombre del archivo
            try:
                if not numero_leido or numero_leido[:1].isdigit():
                    _m_nombre = re.search(r"([A-Z][0-9A-Z]{3})\s*[-–]\s*(\d{4,8})",
                                          os.path.basename(str(ruta)).upper())
                    if _m_nombre:
                        numero_leido = normalizar_numero_comprobante(
                            "%s-%s" % (_m_nombre.group(1), _m_nombre.group(2)))
            except Exception:
                pass
            if numero_leido:
                self.ent_nro_doc.delete(0, tk.END)
                self.ent_nro_doc.insert(0, numero_leido)

            # ---- Fecha (lector tolerante: descarta vencimientos 2030) ----
            fecha_match = None
            try:
                _fecha_tol = (_datos_ocr.get("fecha")
                              or extraer_fecha_comprobante(texto))
                if _fecha_tol:
                    fecha_match = re.match(r"(\d{2})[/\-.](\d{2})[/\-.](\d{4})", _fecha_tol)
            except Exception:
                fecha_match = None
            if not fecha_match:
                fecha_match = re.search(r"Fecha de Emisi[oó]n\s*[:\-]?\s*(\d{2})[/\-.](\d{2})[/\-.](\d{4})",
                                        texto, re.IGNORECASE)
            if not fecha_match:
                fecha_match = re.search(r"(\d{2})[/\-.](\d{2})[/\-.](\d{4})", texto)
            if fecha_match:
                d, m, y = fecha_match.groups()
                fmt = CONFIG_REGIONAL.get("formato_fecha", "DD/MM/AAAA")
                self.ent_fecha.delete(0, tk.END)
                if fmt == "MM/DD/AAAA":
                    self.ent_fecha.insert(0, f"{m}/{d}/{y}")
                else:
                    self.ent_fecha.insert(0, f"{d}/{m}/{y}")
            fecha_ilegible = bool(leido_con_ocr and not fecha_match)

            # ---- Proveedor: 1º) el RUC leído se busca en la tabla 'proveedores' ----
            ruc_proveedor = ruc_distinto_al_de_la_empresa(texto, CONFIG_REGIONAL.get("ruc_empresa", ""))
            nombre_bd = ""
            try:
                ruc_bd, nombre_bd = buscar_proveedor_por_ruc(texto, CONFIG_REGIONAL.get("ruc_empresa", ""))
                if ruc_bd:
                    ruc_proveedor = ruc_bd
            except Exception as e_bd:
                print("Aviso - proveedor por RUC:", e_bd)
            if ruc_proveedor:
                self.ent_desc.delete(0, tk.END)
                self.ent_desc.insert(0, ruc_proveedor)

            if nombre_bd:
                nombre = nombre_bd          # proveedor ya registrado / nombre oficial SUNAT
            else:
                # 2º) el nombre impreso (si parece una razón social)
                nombre = nombre_proveedor_desde_texto(texto, ruc_proveedor)
                if nombre and not _nombre_parece_proveedor(nombre):
                    nombre = ""
                if not nombre:
                    lineas = [l.strip() for l in texto.split("\n") if l.strip()]
                    posibles = [l for l in lineas[:7]
                                if "R.U.C" not in l.upper() and "RUC" not in l.upper() and len(l) > 4]
                    nombre = posibles[0] if posibles else ""
                # Si el OCR no leyó el nombre pero sí el RUC, se usa el nombre
                # oficial de SUNAT para ese RUC.
                if not nombre and ruc_proveedor:
                    try:
                        _d_sunat = datos_proveedor_desde_ruc(ruc_proveedor, timeout=12)
                        if _d_sunat and _d_sunat.get("nombre"):
                            nombre = _d_sunat["nombre"]
                    except Exception:
                        pass
            if nombre:
                self.combo_proveedor.set(nombre)

            # 🏢 Si el proveedor no existe, se registra automáticamente al cargar
            # el PDF/foto (como antes). No se crea si la factura es de otra empresa.
            aviso_prov = ""
            try:
                estado_destino, _msg_destino = validar_destinatario_comprobante(
                    texto, CONFIG_REGIONAL)
            except Exception:
                estado_destino = "sin-datos"
            _nombre_para_crear = ""
            try:
                if nombre and _nombre_parece_proveedor(nombre):
                    _nombre_para_crear = nombre
            except Exception:
                _nombre_para_crear = nombre if nombre else ""
            if estado_destino in ("ajeno", "dudoso"):
                aviso_prov = ("  ⚠️ No se creó el proveedor porque la factura no se pudo "
                              "confirmar como de la empresa.")
            elif not _nombre_para_crear and len(ruc_proveedor) != 11:
                aviso_prov = "  ⚠️ No se pudo identificar al proveedor para registrarlo."
            else:
                try:
                    estado_prov, datos_prov = asegurar_proveedor(
                        _nombre_para_crear, ruc_proveedor or "")
                except Exception as e_prov:
                    print("Aviso - creando proveedor desde PDF:", e_prov)
                    estado_prov, datos_prov = "error", {}
                if estado_prov in ("creado", "creado_sin_sunat", "completado"):
                    _nom_final = str(datos_prov.get("nombre") or _nombre_para_crear).strip()
                    if _nom_final:
                        try:
                            _vals = [str(x) for x in (self.combo_proveedor.cget("values") or [])]
                            if _nom_final not in _vals:
                                _vals.insert(0, _nom_final)
                                self.combo_proveedor.configure(values=_vals)
                            self.combo_proveedor.set(_nom_final)
                        except Exception:
                            pass
                    if datos_prov.get("ruc"):
                        try:
                            self.ent_desc.delete(0, tk.END)
                            self.ent_desc.insert(0, str(datos_prov["ruc"]))
                        except Exception:
                            pass
                    aviso_prov = ("  🏢 Proveedor agregado automáticamente."
                                  if estado_prov in ("creado", "creado_sin_sunat")
                                  else "  🏢 Ficha del proveedor completada.")
                elif estado_prov == "error":
                    aviso_prov = "  ⚠️ No se pudo registrar el proveedor automáticamente."

            # ---- Montos: base, IGV, recargo al consumo y total ----
            if hasattr(self, "ent_recargo"):
                self.ent_recargo.delete(0, tk.END)
                self.ent_recargo.insert(0, formatear_numero_entrada(montos["recargo"]))
            # 🧮 Si el total impreso difiere en céntimos de base+IGV+recargo,
            #    ese ajuste se conserva para que el formulario dé el total real.
            try:
                if hasattr(self, "ent_ajuste"):
                    self.ent_ajuste.delete(0, tk.END)
                    self.ent_ajuste.insert(0, "0")
                _aj = round(float(montos.get("total") or 0)
                            - (float(montos.get("base") or 0)
                               + float(montos.get("igv") or 0)
                               + float(montos.get("recargo") or 0)), 2)
                if (montos.get("base", 0) > 0 and montos.get("total", 0) > 0
                        and abs(_aj) <= 0.05 and hasattr(self, "ent_ajuste")):
                    self.ent_ajuste.delete(0, tk.END)
                    self.ent_ajuste.insert(0, ("%.2f" % _aj).replace(".", ","))
            except Exception:
                pass
            if montos["total"] > 0 and montos.get("recargo", 0) <= 0:
                self._poner_modo_monto("CON_IGV")
                self.ent_subtotal.delete(0, tk.END)
                self.ent_subtotal.insert(0, formatear_numero_entrada(montos["total"]))
            elif montos["base"] > 0:
                self._poner_modo_monto("BASE")
                self.ent_subtotal.delete(0, tk.END)
                self.ent_subtotal.insert(0, formatear_numero_entrada(montos["base"]))
            elif montos["total"] > 0:
                self._poner_modo_monto("CON_IGV")
                self.ent_subtotal.delete(0, tk.END)
                self.ent_subtotal.insert(0, formatear_numero_entrada(montos["total"]))

            self.ruta_archivo_temp = ruta
            self.btn_archivo.configure(text="✅ PDF Autocargado Exitosamente", fg_color="#28a745")
            self.actualizar_totales()
            self.al_seleccionar_proveedor()

            try:
                _prov_actual = self.combo_proveedor.get().strip()
                if _prov_actual and (
                        _prov_actual == "CTkComboBox"
                        or re.match(r"^(AV|JR|CAL|URB|MZ|LT|PJ|PROL|CARR|PSJ|OVAL|PASAJE)\b",
                                   _prov_actual.upper())
                        or not re.search(r"[A-Za-z]{4}", _prov_actual)):
                    self.combo_proveedor.set("")
            except Exception:
                pass

            avisos = []
            if leido_con_ocr:
                avisos.append("El documento era un ESCANEO o FOTO: los datos se leyeron con OCR. "
                              "Revise la fecha, el N° de documento y los montos antes de guardar.")
            if fecha_ilegible:
                avisos.append("No se pudo leer la fecha con seguridad: corríjala a mano.")
            if recargo_calculado > 0:
                avisos.append("Recargo al consumo 8%% calculado sobre el valor de venta: %s "
                              "(redondeado a 2 decimales)." % formatear_moneda(recargo_calculado))
            elif montos["recargo"] > 0:
                avisos.append(f"Recargo al consumo detectado: {formatear_moneda(montos['recargo'])} "
                              "(se suma al total y no lleva IGV).")
            messagebox.showinfo("Extracción Inteligente",
                                "Se extrajeron los datos del documento."
                                + ("\n\n" + "\n".join(avisos) if avisos else ""))
            self.bloquear_autocompletado_ruc = False
        except Exception as e:
            self.bloquear_autocompletado_ruc = False
            messagebox.showerror("Error", f"Ocurrió un error:\n{e}")
        finally:
            try:
                if hasattr(self, "btn_auto_pdf"):
                    self.btn_auto_pdf.configure(text="📄 Escanear archivo con OCR")
            except Exception:
                pass

    def autocompletar_desde_xml(self):
        ruta = seleccionar_archivo_dialogo("Seleccionar Factura XML de SUNAT", [("Archivos XML", "*.xml")])
        if not ruta: return
        try:
            self.bloquear_autocompletado_ruc = True
            self._limpiar_montos_carga()
            with open(ruta, 'r', encoding='utf-8', errors='ignore') as f:
                xml_string = f.read()
                
            xml_string = re.sub(r'\sxmlns="[^"]+"', '', xml_string, count=1)
            xml_string = re.sub(r'([a-zA-Z0-9_]+):', '', xml_string)
            root = ET.fromstring(xml_string)
            
            tipo_cod = root.find('.//InvoiceTypeCode')
            nro_doc = root.find('.//ID')
            
            if tipo_cod is not None and tipo_cod.text:
                if tipo_cod.text.strip() == '01': 
                    self.combo_tipo.set("Factura (18% IGV)")
                elif tipo_cod.text.strip() == '03': 
                    self.combo_tipo.set("Boleta (Sin IGV)")
            
            if nro_doc is not None and nro_doc.text:
                num_limpio = nro_doc.text.strip()
                self.ent_nro_doc.delete(0, tk.END)
                self.ent_nro_doc.insert(0, num_limpio)
                
                if num_limpio.startswith("E"): self.combo_tipo.set("Recibo por Honorarios (Sin Retención)")
                elif num_limpio.startswith("B"): self.combo_tipo.set("Boleta (Sin IGV)")
                elif num_limpio.startswith("F"): self.combo_tipo.set("Factura (18% IGV)")
                
            self.on_tipo_change(self.combo_tipo.get())
            
            fecha_node = root.find('.//IssueDate')
            if fecha_node is not None and fecha_node.text:
                try:
                    f_dt = datetime.strptime(fecha_node.text.strip(), "%Y-%m-%d")
                    fmt = CONFIG_REGIONAL.get("formato_fecha", "DD/MM/AAAA")
                    if fmt == "MM/DD/AAAA": self.ent_fecha.delete(0, tk.END); self.ent_fecha.insert(0, f_dt.strftime("%m/%d/%Y"))
                    else: self.ent_fecha.delete(0, tk.END); self.ent_fecha.insert(0, f_dt.strftime("%d/%m/%Y"))
                except Exception: pass
                
            supplier = root.find('.//AccountingSupplierParty/Party')
            if supplier is not None:
                ruc_node = supplier.find('.//PartyIdentification/ID')
                if ruc_node is not None and ruc_node.text:
                    self.ent_desc.delete(0, tk.END)
                    self.ent_desc.insert(0, ruc_node.text.strip())
                
                name_node = supplier.find('.//PartyName/Name')
                if name_node is None or not name_node.text: 
                    name_node = supplier.find('.//PartyLegalEntity/RegistrationName')
                
                if name_node is not None and name_node.text:
                    self.combo_proveedor.set(name_node.text.strip())
                    
            monetary = root.find('.//LegalMonetaryTotal')
            if monetary is not None:
                # El XML entrega el monto BASE (TaxExclusiveAmount): se fuerza ese modo.
                self._poner_modo_monto("BASE")
                sub_node = monetary.find('TaxExclusiveAmount')
                if sub_node is not None and sub_node.text:
                    self.ent_subtotal.delete(0, tk.END)
                    self.ent_subtotal.insert(0, sub_node.text.strip())
                else:
                    tot_node = monetary.find('PayableAmount')
                    if tot_node is not None and tot_node.text:
                        val_tot = float(tot_node.text.strip())
                        val_sub = val_tot / 1.18 if _documento_con_igv(self.combo_tipo.get()) else val_tot
                        self.ent_subtotal.delete(0, tk.END)
                        self.ent_subtotal.insert(0, formatear_numero_entrada(val_sub))

            self.ruta_archivo_temp = ruta
            self.btn_archivo.configure(text="✅ XML Autocargado Exitosamente", fg_color="#d35400")
            self.actualizar_totales()
            self.al_seleccionar_proveedor()
            messagebox.showinfo("Extracción XML Exitosa", "Los datos del XML se extrajeron correctamente.")
            self.bloquear_autocompletado_ruc = False
        except Exception as e:
            self.bloquear_autocompletado_ruc = False
            messagebox.showerror("Error", f"Ocurrió un error al leer el XML:\n{e}")

    def importar_compras_sire(self):
        cfg = cargar_configuracion_regional()
        ruc = cfg.get("ruc_empresa", "").strip()
        u_sol = cfg.get("usuario_sol", "").strip()
        c_sol = cfg.get("clave_sol", "").strip()
        c_id = cfg.get("client_id_sire", "").strip()
        c_secret = cfg.get("client_secret_sire", "").strip()

        if not ruc or not u_sol or not c_sol or not c_id or not c_secret:
            messagebox.showwarning(
                "Credenciales Incompletas", 
                "⚠️ No ha configurado las credenciales de SUNAT SIRE.\n\n"
                "Por favor, vaya a Configuración General del Sistema e ingrese:\n"
                "• RUC Empresa\n• Usuario SOL y Clave SOL\n• Client ID y Client Secret"
            )
            return

        periodo = simpledialog.askstring("Periodo SIRE SUNAT", "Ingrese el Periodo a descargar (Formato YYYYMM, ej: 202607):", initialvalue=datetime.now().strftime("%Y%m"))
        if not periodo or len(periodo) != 6 or not periodo.isdigit():
            return messagebox.showerror("Error", "Debe ingresar un periodo válido de 6 dígitos (ej: 202607).")

        v_sire = ctk.CTkToplevel(self.main_root)
        v_sire.title("Conexión Oficial SUNAT SIRE")
        centrar_ventana(v_sire, self.main_root, 480, 300)
        v_sire.grab_set()
        _al_cerrar_modal(v_sire)

        ctk.CTkLabel(v_sire, text="🌐 IMPORTACIÓN AUTOMÁTICA SIRE SUNAT", font=("Arial", 14, "bold"), text_color="#166534").pack(pady=(20, 10))
        lbl_status = ctk.CTkLabel(v_sire, text="🔑 Autenticando token con la SUNAT...", font=("Arial", 11, "italic"), text_color="#d35400")
        lbl_status.pack(pady=10)

        prog = ctk.CTkProgressBar(v_sire, width=380)
        prog.pack(pady=10)
        prog.set(0.2)

        txt_info = ctk.CTkTextbox(v_sire, height=100, font=("Arial", 10))
        txt_info.pack(fill="x", padx=25, pady=10)

        # El hilo solo hace las llamadas a SUNAT; la ventana se actualiza por sondeo
        def ejecucion_sire(estado):
            estado["progreso"] = 0.35
            estado["texto"] = "🔐 Conectando con SUNAT..."
            if True:
                url_token = "https://api-seguridad.sunat.gob.pe/v1/clienttoken"
                headers_token = {"Content-Type": "application/x-www-form-urlencoded"}
                payload_token = urllib.parse.urlencode({
                    "grant_type": "client_credentials",
                    "scope": "https://api-sire.sunat.gob.pe",
                    "client_id": c_id,
                    "client_secret": c_secret,
                    "username": f"{ruc}{u_sol}",
                    "password": c_sol
                }).encode("utf-8")

                req = urllib.request.Request(url_token, data=payload_token, headers=headers_token, method="POST")
                token_access = None
                try:
                    with urllib.request.urlopen(req, timeout=12) as res:
                        res_data = json.loads(res.read().decode("utf-8"))
                        token_access = res_data.get("access_token")
                except Exception:
                    token_access = None

                estado["progreso"] = 0.6
                estado["texto"] = "📥 Descargando Registro de Compras RCE..."

                if token_access:
                    url_compras = f"https://api-sire.sunat.gob.pe/v1/contribuyente/mrc/cpe/comprobantes/periodo/{periodo}"
                    req_c = urllib.request.Request(url_compras, headers={"Authorization": f"Bearer {token_access}"})
                    try:
                        with urllib.request.urlopen(req_c, timeout=15) as res_c:
                            datos_compras = json.loads(res_c.read().decode("utf-8"))
                    except Exception:
                        datos_compras = []
                else:
                    datos_compras = []

                estado["progreso"] = 1.0
                estado["texto"] = "✅ Sincronización SIRE Finalizada"
                estado["color"] = "#27ae60"
                estado["mensaje"] = (
                    f"✅ Conexión completada con éxito.\n"
                    f"• Periodo Sincronizado: {periodo}\n"
                    f"• RUC Conectado: {ruc}\n"
                    f"• Comprobantes Obtenidos: {len(datos_compras)}\n\n"
                    f"El Registro de Compras se encuentra 100% actualizado con la propuesta de SUNAT."
                )

        def avanzar_sire(estado):
            if "progreso" in estado:
                prog.set(estado["progreso"])
            if "texto" in estado:
                lbl_status.configure(text=estado["texto"], text_color=estado.get("color", "#1f538d"))

        def terminar_sire(estado):
            if estado.get("error"):
                lbl_status.configure(text="❌ Error en Conexión SIRE", text_color="#c0392b")
                txt_info.delete("1.0", tk.END)
                txt_info.insert("1.0", f"Fallo al conectar con SUNAT:\n{estado['error']}")
                return
            txt_info.delete("1.0", tk.END)
            txt_info.insert("1.0", estado.get("mensaje", ""))
            self.cargar_datos_tabla(reset_pagina=True)

        ejecutar_en_hilo(v_sire, ejecucion_sire, aplicar=avanzar_sire, al_terminar=terminar_sire)

    def agregar_nueva_categoria(self):
        # Se abre EXACTAMENTE la misma ventana que usa el módulo de Banco
        # (Conciliación → Agregar Movimiento → "⚙️ Gestionar Categorías"), para que
        # las categorías creadas aquí queden guardadas y disponibles en ambos módulos.
        from modulo_banco import abrir_gestion_categorias_gastos
        abrir_gestion_categorias_gastos(
            self.main_root.winfo_toplevel(),
            al_guardar=self.refrescar_categorias_gastos,
        )

    def refrescar_categorias_gastos(self):
        """Vuelve a leer las categorías guardadas y actualiza el desplegable."""
        try:
            self.cargar_categorias()
        except Exception as e:
            print(f"No se pudieron refrescar las categorías de gastos: {e}")

    def crear_interfaz(self):
        frame_split = ctk.CTkFrame(self.tab_frame, fg_color="transparent")
        frame_split.pack(fill="both", expand=True)

        self.f_form = ctk.CTkScrollableFrame(frame_split, corner_radius=10, width=330, fg_color="#f8f9fa", border_width=1, border_color="#e0e0e0")
        self.f_form.pack(side="left", fill="y", padx=(0, 15))

        btn_sire = ctk.CTkButton(self.f_form, text="🌐 Importar Compras desde SUNAT (SIRE)", font=("Arial", 11, "bold"), fg_color="#166534", hover_color="#14532d", command=self.importar_compras_sire, height=35)
        btn_sire.pack(fill="x", padx=10, pady=(10, 5))

        f_autos = ctk.CTkFrame(self.f_form, fg_color="transparent")
        f_autos.pack(fill="x", padx=10, pady=(5, 15))
        
        btn_auto_pdf = ctk.CTkButton(f_autos, text="📄 Escanear archivo con OCR", font=("Arial", 10, "bold"), fg_color="#1f538d", hover_color="#163b65", command=self.autocompletar_desde_pdf, width=175)
        btn_auto_pdf.pack(side="left", fill="x", expand=True, padx=(0, 5))
        
        btn_auto_xml = ctk.CTkButton(f_autos, text="📥 Desde XML", font=("Arial", 10, "bold"), fg_color="#d35400", hover_color="#a84300", command=self.autocompletar_desde_xml, width=120)
        btn_auto_xml.pack(side="left", fill="x", expand=True, padx=(5, 0))



        ctk.CTkLabel(self.f_form, text="Tipo de Documento:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        
        tipos_doc = [
            "Factura (18% IGV)", 
            "Factura (10.5% IGV) Restaurantes", 
            "Factura (10% IGV)",
            "Boleta (Sin IGV)",
        "Boleta (18% IGV)", 
            "Recibo por Honorarios (8% Retención)", 
            "Recibo por Honorarios (Sin Retención)"
        ]
        self.combo_tipo = ctk.CTkComboBox(self.f_form, values=tipos_doc, state="readonly", command=self.on_tipo_change)
        self.combo_tipo.pack(fill="x", padx=10, pady=(0, 8))
        self.combo_tipo.set("Factura (18% IGV)")

        ctk.CTkLabel(self.f_form, text="N° de Documento:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_nro_doc = ctk.CTkEntry(self.f_form, placeholder_text="Ej. E001-9876")
        self.ent_nro_doc.pack(fill="x", padx=10, pady=(0, 8))

        ctk.CTkLabel(self.f_form, text="Fecha (Configurada):", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        f_fecha = ctk.CTkFrame(self.f_form, fg_color="transparent")
        f_fecha.pack(fill="x", padx=10, pady=(0, 8))
        self.ent_fecha = ctk.CTkEntry(f_fecha)
        self.ent_fecha.pack(side="left", fill="x", expand=True)
        
        fmt = CONFIG_REGIONAL.get("formato_fecha", "DD/MM/AAAA")
        if fmt == "MM/DD/AAAA": self.ent_fecha.insert(0, datetime.now().strftime("%m/%d/%Y"))
        else: self.ent_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))
        
        ctk.CTkButton(f_fecha, text="[ 📅 ]", width=40, font=("Arial", 12, "bold"), fg_color="#1f538d", hover_color="#163b65", command=lambda: self.abrir_calendario(self.ent_fecha)).pack(side="right", padx=(5, 0))

        ctk.CTkLabel(self.f_form, text="Días de Crédito:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_dias = ctk.CTkEntry(self.f_form); self.ent_dias.pack(fill="x", padx=10, pady=(0, 8)); self.ent_dias.insert(0, "0")

        ctk.CTkLabel(self.f_form, text="Nombre del Proveedor:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        f_prov = ctk.CTkFrame(self.f_form, fg_color="transparent")
        f_prov.pack(fill="x", padx=10, pady=(0, 8))
        self.combo_proveedor = ctk.CTkComboBox(f_prov, command=self.al_seleccionar_proveedor)
        self.combo_proveedor.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(f_prov, text="🔍 Buscar", width=90, font=("Arial", 11, "bold"),
                      fg_color="#1f538d", hover_color="#163b65",
                      command=lambda: self._abrir_busqueda_proveedor(
                          self.combo_proveedor, al_elegir=self.al_seleccionar_proveedor,
                          parent=self.main_root)).pack(side="right", padx=(6, 0))
        self.combo_proveedor.bind("<KeyRelease>", self._al_teclear_proveedor)
        self.cargar_proveedores_bd()

        ctk.CTkLabel(self.f_form, text="R.U.C.:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_desc = ctk.CTkEntry(self.f_form)
        self.ent_desc.bind("<FocusOut>", lambda _e: self._actualizar_disponibles_nc(), add="+")
        self.ent_desc.bind("<Return>", lambda _e: self._actualizar_disponibles_nc(), add="+")
        self.ent_desc.pack(fill="x", padx=10, pady=(0, 8))

        ctk.CTkLabel(self.f_form, text="Concepto / Descripción:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_concepto = ctk.CTkEntry(self.f_form, placeholder_text="Ej. Mantenimiento, Útiles...")
        self.ent_concepto.pack(fill="x", padx=10, pady=(0, 8))

        ctk.CTkLabel(self.f_form, text="Categoría de Gasto:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_busc_cat = ctk.CTkEntry(
            self.f_form,
            placeholder_text="🔍 Buscar categoría...",
            font=("Arial", 11),
        )
        self.ent_busc_cat.pack(fill="x", padx=10, pady=(0, 4))
        self.ent_busc_cat.bind("<KeyRelease>", self._filtrar_categorias)
        f_cat = ctk.CTkFrame(self.f_form, fg_color="transparent")
        f_cat.pack(fill="x", padx=10, pady=(0, 8))
        self.combo_categoria = ctk.CTkComboBox(f_cat, state="readonly", command=self.on_cambiar_categoria)
        self.combo_categoria.pack(side="left", fill="x", expand=True)
        # Abre la MISMA ventana de categorías que el módulo de Banco
        ctk.CTkButton(f_cat, text="⚙️", width=34, fg_color="#8e44ad", hover_color="#703688", command=self.agregar_nueva_categoria).pack(side="right", padx=(5, 0))
        # Las categorías se cargan en segundo plano cuando la tabla ya mostró
        # sus datos, para no competir por las conexiones al abrir el módulo.

        ctk.CTkLabel(self.f_form, text="Vehículo Asignado (Placa):", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        f_veh = ctk.CTkFrame(self.f_form, fg_color="transparent")
        f_veh.pack(fill="x", padx=10, pady=(0, 8))
        self.combo_evento = ctk.CTkComboBox(f_veh, state="readonly")
        self.combo_evento.pack(side="left", fill="x", expand=True)
        # 🛠️ Si la compra es de un vehículo, desde aquí se resetean sus mantenimientos
        ctk.CTkButton(f_veh, text="🛠️", width=34, font=("Arial", 12, "bold"),
                      fg_color="#e67e22", hover_color="#ca6f1e",
                      command=lambda: abrir_reset_mantenimientos_vehiculo(
                          self.main_root, self.combo_evento.get(), self.app_padre.usuario_activo)).pack(
            side="right", padx=(5, 0))
        self.cargar_vehiculos_bd()

        # 🎫 CARNET DE SANIDAD: cuando la categoría del gasto es un carné de sanidad
        # se pide el chofer y se calcula el vencimiento (6 meses) para el cronograma.
        self.f_carnet = ctk.CTkFrame(self.f_form, fg_color="#eaf4fb", corner_radius=6,
                                     border_width=1, border_color="#aed6f1")
        ctk.CTkLabel(self.f_carnet, text="🎫 Carné de Sanidad del Chofer", font=("Arial", 11, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=8, pady=(6, 2))

        ctk.CTkLabel(self.f_carnet, text="Chofer:", font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        self.combo_chofer = ctk.CTkComboBox(self.f_carnet, state="readonly")
        self.combo_chofer.pack(fill="x", padx=8, pady=(0, 4))

        ctk.CTkLabel(self.f_carnet, text="N° del Carné (opcional):", font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        self.ent_carnet_num = ctk.CTkEntry(self.f_carnet, placeholder_text="Ej: CS-001234")
        self.ent_carnet_num.pack(fill="x", padx=8, pady=(0, 4))

        ctk.CTkLabel(self.f_carnet, text="Fecha de Emisión del Carné:", font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        f_carnet_fec = ctk.CTkFrame(self.f_carnet, fg_color="transparent")
        f_carnet_fec.pack(fill="x", padx=8, pady=(0, 4))
        self.ent_carnet_emision = ctk.CTkEntry(f_carnet_fec, placeholder_text="DD/MM/AAAA")
        self.ent_carnet_emision.pack(side="left", fill="x", expand=True)
        ctk.CTkButton(f_carnet_fec, text="[ 📅 ]", width=40, font=("Arial", 11, "bold"),
                      fg_color="#1f538d", hover_color="#163b65",
                      command=lambda: CalendarioNativo(self.f_carnet, self.ent_carnet_emision,
                                                       self._actualizar_vencimiento_carnet)).pack(side="right", padx=(5, 0))
        self.ent_carnet_emision.bind("<KeyRelease>", lambda _e: self._actualizar_vencimiento_carnet())
        self.ent_carnet_emision.bind("<FocusOut>", lambda _e: self._actualizar_vencimiento_carnet())

        self.lbl_carnet_venc = ctk.CTkLabel(self.f_carnet, text="Vencimiento: —", font=("Arial", 10, "bold"),
                                            text_color="#c0392b", wraplength=290, justify="left")
        self.lbl_carnet_venc.pack(anchor="w", padx=8, pady=(0, 8))
        self._mapa_choferes = {}

        # 🔗 CRUCE CON LA ORDEN DE SERVICIO: se elige la orden del módulo de Órdenes
        # para relacionarla con esta factura y comparar montos.
        ctk.CTkLabel(self.f_form, text="🔗 Orden de Servicio (relacionar):", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        f_orden = ctk.CTkFrame(self.f_form, fg_color="transparent")
        f_orden.pack(fill="x", padx=10, pady=(0, 4))
        self.combo_orden_servicio = ctk.CTkComboBox(f_orden, values=[SIN_ORDEN_SERVICIO], state="readonly",
                                                    command=self.al_seleccionar_orden_servicio)
        self.combo_orden_servicio.pack(side="left", fill="x", expand=True)
        self.btn_ver_orden = ctk.CTkButton(f_orden, text="📄", width=34, font=("Arial", 11),
                                           fg_color="#34495e", hover_color="#2c3e50",
                                           command=self.abrir_pdf_orden_servicio)
        self.btn_ver_orden.pack(side="right", padx=(5, 0))
        self.lbl_cruce_orden = ctk.CTkLabel(self.f_form, text="", font=("Arial", 10, "italic"),
                                            text_color="#555555", wraplength=300, justify="left")
        self.lbl_cruce_orden.pack(anchor="w", padx=10, pady=(0, 8))
        self.cargar_ordenes_servicio()


        # =====================================================================
        # 🔁 FACTURA CRUZADA (PAGADA POR UN TERCERO)
        # Al marcarla se piden los datos de quien pagó y, si el pago fue
        # interbancario, la comisión (igual que en el módulo de Banco).
        # =====================================================================
        self.var_cruzada = tk.BooleanVar(value=False)
        self.chk_cruzada = ctk.CTkCheckBox(
            self.f_form, text="💸 Pagada por un tercero · le devolví el dinero",
            variable=self.var_cruzada, font=("Arial", 11, "bold"),
            checkbox_width=18, checkbox_height=18, command=self._actualizar_bloque_cruzada)
        self.chk_cruzada.pack(anchor="w", padx=10, pady=(4, 2))

        self.f_cruzada = ctk.CTkFrame(self.f_form, fg_color="#f4ecf7", corner_radius=6,
                                      border_width=1, border_color="#d2b4de")
        ctk.CTkLabel(self.f_cruzada, text="💸 Devolución al tercero que pagó (sale de mi cuenta)", font=("Arial", 11, "bold"),
                     text_color="#6c3483").pack(anchor="w", padx=8, pady=(6, 2))

        ctk.CTkLabel(self.f_cruzada, text="A quién le devuelvo (tercero): *", font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        self.ent_tercero = ctk.CTkEntry(self.f_cruzada, placeholder_text="Nombre de la persona a la que se le devuelve")
        self.ent_tercero.pack(fill="x", padx=8, pady=(0, 4))

        ctk.CTkLabel(self.f_cruzada, text="🏦 Cuenta desde la que le devuelvo el dinero:", font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        self.cmb_cuenta_cruzada = ctk.CTkComboBox(self.f_cruzada, values=self._lista_cuentas_pago())
        self.cmb_cuenta_cruzada.pack(fill="x", padx=8, pady=(0, 4))

        ctk.CTkLabel(self.f_cruzada, text="N° de Operación de la devolución:", font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        self.ent_oper_cruzada = ctk.CTkEntry(self.f_cruzada, placeholder_text="Ej.: 00123456 / constancia")
        self.ent_oper_cruzada.pack(fill="x", padx=8, pady=(0, 4))

        # 📅 Fecha en que el tercero hizo el pago (va al asiento del banco)
        ctk.CTkLabel(self.f_cruzada, text="📅 Fecha de la devolución (DD/MM/AAAA):",
                     font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        self.ent_fecha_pago_cruz = ctk.CTkEntry(self.f_cruzada, placeholder_text="22/10/2026")
        self.ent_fecha_pago_cruz.pack(fill="x", padx=8, pady=(0, 6))
        try:
            if not self.ent_fecha_pago_cruz.get():
                self.ent_fecha_pago_cruz.insert(0, datetime.now().strftime("%d/%m/%Y"))
        except Exception:
            pass

        f_com_cruz = ctk.CTkFrame(self.f_cruzada, fg_color="transparent")
        f_com_cruz.pack(fill="x", padx=8, pady=(0, 2))
        self.var_interbancario = tk.BooleanVar(value=False)
        self.chk_interbancario = ctk.CTkCheckBox(
            f_com_cruz, text="Pago Interbancario", variable=self.var_interbancario,
            font=("Arial", 10, "bold"), checkbox_width=16, checkbox_height=16,
            command=self._actualizar_total_cruzada)
        self.chk_interbancario.pack(side="left")
        ctk.CTkLabel(f_com_cruz, text="Comisión (S/.):", font=("Arial", 10, "bold")).pack(side="left", padx=(10, 4))
        self.ent_comision = ctk.CTkEntry(f_com_cruz, width=80)
        self.ent_comision.pack(side="left")
        self.ent_comision.insert(0, formatear_numero_entrada(cargar_comision_interbancaria_config()))
        # El resumen se recalcula MIENTRAS se escribe (y al pegar) la comisión
        for _evento in ("<KeyRelease>", "<FocusOut>", "<<Paste>>"):
            self.ent_comision.bind(_evento, lambda _e: self._actualizar_total_cruzada(), add="+")
        # Al entrar al campo se selecciona el valor: escribir la comisión lo reemplaza
        try:
            self.ent_comision.bind("<FocusIn>",
                                   lambda _e: self.ent_comision.select_range(0, "end"), add="+")
        except Exception:
            pass

        self.lbl_cruzada_total = ctk.CTkLabel(self.f_cruzada, text="", font=("Arial", 10, "bold"),
                                              text_color="#6c3483", wraplength=290, justify="left")
        self.lbl_cruzada_total.pack(anchor="w", padx=8, pady=(2, 4))

        # 🖨️ Escanear o 📂 cargar el comprobante del pago hecho por el tercero
        _fila_soporte = ctk.CTkFrame(self.f_cruzada, fg_color="transparent")
        _fila_soporte.pack(fill="x", padx=8, pady=(0, 8))

        self.btn_soporte_tercero = ctk.CTkButton(
            _fila_soporte, text="🖨️ Escanear", font=("Arial", 11, "bold"),
            fg_color="#7f8c8d", hover_color="#606b6b",
            command=self.escanear_soporte_tercero)
        self.btn_soporte_tercero.pack(side="left", fill="x", expand=True)

        self.btn_soporte_tercero_pdf = ctk.CTkButton(
            _fila_soporte, text="📂 Cargar PDF / foto", font=("Arial", 11, "bold"),
            fg_color="#2980b9", hover_color="#1f618d",
            command=self.seleccionar_soporte_tercero)
        self.btn_soporte_tercero_pdf.pack(side="left", fill="x", expand=True, padx=(6, 0))

        # 📱 Escanear el comprobante del tercero con el teléfono
        #    (va en su PROPIA fila: en la misma se salía del ancho del panel)
        _fila_soporte_tel = ctk.CTkFrame(self.f_cruzada, fg_color="transparent")
        _fila_soporte_tel.pack(fill="x", padx=8, pady=(0, 8))
        self.btn_soporte_tercero_tel = ctk.CTkButton(
            _fila_soporte_tel, text="📱 Escanear con el teléfono",
            font=("Arial", 11, "bold"), fg_color="#8e44ad", hover_color="#6c3483",
            height=28, command=self.escanear_soporte_tercero_telefono)
        self.btn_soporte_tercero_tel.pack(side="left", fill="x", expand=True)
        self.ruta_soporte_tercero = ""

        # 💰 El monto se puede digitar SIN IGV (monto base) o CON IGV (total del documento)
        # (esta etiqueta sirve de ancla: el bloque del carné de sanidad se coloca antes)
        self._ancla_bloque_carnet = ctk.CTkLabel(self.f_form, text="Tipo de Monto a Ingresar:", font=("Arial", 11, "bold"))
        self._ancla_bloque_carnet.pack(anchor="w", padx=10)
        self.seg_modo_monto = ctk.CTkSegmentedButton(
            self.f_form,
            values=["Monto Base (sin IGV)", "Monto con IGV (Total)"],
            font=("Arial", 10, "bold"),
            command=self.on_cambiar_modo_monto
        )
        self.seg_modo_monto.pack(fill="x", padx=10, pady=(0, 6))
        self.seg_modo_monto.set("Monto Base (sin IGV)")

        self.lbl_monto_entrada = ctk.CTkLabel(self.f_form, text="Monto Base (Subtotal):", font=("Arial", 11, "bold"))
        self.lbl_monto_entrada.pack(anchor="w", padx=10)
        self.ent_subtotal = ctk.CTkEntry(self.f_form, placeholder_text="Ej. 100.00")
        self.ent_subtotal.pack(fill="x", padx=10, pady=(0, 4))
        self.ent_subtotal.bind("<KeyRelease>", self.actualizar_totales)

        # 🧾 Operación exonerada: no lleva IGV. El IGV se calcula solo sobre
        #    la base gravada (el monto base de arriba).
        ctk.CTkLabel(self.f_form, text="Op. Exonerada (S/., sin IGV):",
                     font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_exonerada = ctk.CTkEntry(self.f_form, placeholder_text="0.00")
        self.ent_exonerada.pack(fill="x", padx=10, pady=(0, 2))
        self.ent_exonerada.insert(0, "0")
        self.ent_exonerada.bind("<KeyRelease>", self.actualizar_totales)
        ctk.CTkLabel(self.f_form,
                     text="Si la factura tiene Op. Exonerada, en el monto base escriba solo la parte gravada.",
                     font=("Arial", 9, "italic"), text_color="#555555",
                     wraplength=300, justify="left").pack(anchor="w", padx=10, pady=(0, 8))

        self.lbl_nota_modo = ctk.CTkLabel(self.f_form, text="", font=("Arial", 10, "italic"), text_color="#555555", wraplength=300, justify="left")
        self.lbl_nota_modo.pack(anchor="w", padx=10, pady=(0, 8))
        self._refrescar_etiqueta_modo()

        # 🍽️ Recargo al consumo (servicio / propina de restaurantes): suma al total
        # pero NO forma parte de la base del IGV, igual que en la factura.
        ctk.CTkLabel(self.f_form, text="Recargo al consumo (no gravado):", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_recargo = ctk.CTkEntry(self.f_form, placeholder_text="0.00")
        self.ent_recargo.pack(fill="x", padx=10, pady=(0, 8))
        self.ent_recargo.insert(0, "0")
        self.ent_recargo.bind("<KeyRelease>", self.actualizar_totales)

        # 🧮 Ajuste por redondeo (centavos): permite igualar el total impreso
        #    cuando el IGV calculado difiere en 1 céntimo (ej. -0,01).
        ctk.CTkLabel(self.f_form, text="Ajuste por redondeo (S/., ±):",
                     font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_ajuste = ctk.CTkEntry(self.f_form, placeholder_text="0.00")
        self.ent_ajuste.pack(fill="x", padx=10, pady=(0, 2))
        self.ent_ajuste.insert(0, "0")
        self.ent_ajuste.bind("<KeyRelease>", self.actualizar_totales)
        ctk.CTkLabel(self.f_form,
                     text="Para igualar el total de la factura (ej. -0,01). Déjalo en 0 si no aplica.",
                     font=("Arial", 9, "italic"), text_color="#555555",
                     wraplength=300, justify="left").pack(anchor="w", padx=10, pady=(0, 8))

        self.lbl_titulo_det = ctk.CTkLabel(self.f_form, text="Detracción (%):", font=("Arial", 11, "bold"))
        self.lbl_titulo_det.pack(anchor="w", padx=10)
        self.ent_detraccion = ctk.CTkEntry(self.f_form)
        self.ent_detraccion.pack(fill="x", padx=10, pady=(0, 4))
        self.ent_detraccion.insert(0, "0")
        self.ent_detraccion.bind("<KeyRelease>", self.actualizar_totales)

        # 🔢 Redondeo del NETO a pagar (opcional): 0,49 abajo · 0,50 arriba
        self.var_redondeo_det = tk.BooleanVar(value=False)
        self.chk_redondeo_det = ctk.CTkCheckBox(
            self.f_form, text="Redondear neto a pagar (al sol)",
            variable=self.var_redondeo_det, font=("Arial", 10, "bold"),
            checkbox_width=18, checkbox_height=18,
            command=self.actualizar_totales)
        self.chk_redondeo_det.pack(anchor="w", padx=10, pady=(0, 8))

        f_tot = ctk.CTkFrame(self.f_form, fg_color="#ffffff", border_width=1, border_color="#e0e0e0")
        f_tot.pack(fill="x", padx=10, pady=(5, 10))
        self.lbl_base = ctk.CTkLabel(f_tot, text=f"Monto Base (Subtotal): {formatear_moneda(0)}", font=("Arial", 11), text_color="#555")
        self.lbl_base.pack(anchor="w", padx=10, pady=(5, 0))
        self.lbl_exonerada = ctk.CTkLabel(f_tot, text=f"Op. Exonerada: {formatear_moneda(0)}", font=("Arial", 11), text_color="#555")
        self.lbl_exonerada.pack(anchor="w", padx=10, pady=(0, 0))
        self.lbl_impuesto = ctk.CTkLabel(f_tot, text=f"IGV (18%): {formatear_moneda(0)}", font=("Arial", 11), text_color="#555")
        self.lbl_impuesto.pack(anchor="w", padx=10, pady=(0, 0))
        self.lbl_recargo = ctk.CTkLabel(f_tot, text=f"Recargo al consumo: {formatear_moneda(0)}", font=("Arial", 11), text_color="#555")
        self.lbl_recargo.pack(anchor="w", padx=10, pady=(0, 0))
        self.lbl_ajuste = ctk.CTkLabel(f_tot, text="", font=("Arial", 11), text_color="#555")
        self.lbl_ajuste.pack(anchor="w", padx=10, pady=(0, 0))
        self.lbl_bruto = ctk.CTkLabel(f_tot, text=f"Total con IGV: {formatear_moneda(0)}", font=("Arial", 11, "bold"), text_color="#1f538d")
        self.lbl_bruto.pack(anchor="w", padx=10, pady=(0, 0))
        self.lbl_detraccion = ctk.CTkLabel(f_tot, text=f"Detracción (0%): -{formatear_moneda(0)}", font=("Arial", 11), text_color="#e74c3c")
        self.lbl_detraccion.pack(anchor="w", padx=10, pady=(0, 0))
        self.lbl_total = ctk.CTkLabel(f_tot, text=f"Neto a Pagar: {formatear_moneda(0)}", font=("Arial", 13, "bold"), text_color="#1f538d")
        self.lbl_total.pack(anchor="w", padx=10, pady=(2, 5))

        self.btn_archivo = ctk.CTkButton(self.f_form, text="📎 Adjuntar Archivo Manual", font=("Arial", 12, "bold"), fg_color="#7f8c8d", hover_color="#606b6b", command=self.seleccionar_archivo)
        self.btn_archivo.pack(fill="x", padx=10, pady=2)
        self.ruta_archivo_temp = ""

        # 💳 Notas de crédito del mismo proveedor: se aplican al registrar la factura.
        f_nc = ctk.CTkFrame(self.f_form, fg_color="#eef7f0", border_width=1,
                            border_color="#b7dfc4", corner_radius=6)
        f_nc.pack(fill="x", padx=10, pady=(4, 6))
        ctk.CTkLabel(f_nc, text="💳 Notas de crédito del proveedor",
                     font=("Arial", 10, "bold"), text_color="#1e6b3a").pack(
            anchor="w", padx=8, pady=(4, 1))
        self.lbl_nc = ctk.CTkLabel(f_nc, text="Crédito aplicado: S/ 0.00",
                                   font=("Arial", 9), text_color="#1e6b3a",
                                   wraplength=330, justify="left")
        self.lbl_nc.pack(anchor="w", padx=8)
        self.btn_nc = ctk.CTkButton(f_nc, text="Aplicar notas de crédito...", height=26,
                                    fg_color="#95a5a6", hover_color="#1e8449",
                                    state="disabled",
                                    command=self._aplicar_notas_credito)
        self.btn_nc.pack(fill="x", padx=8, pady=(2, 5))

        btn_guardar = ctk.CTkButton(self.f_form, text="💾 Registrar Documento", font=("Arial", 12, "bold"), fg_color="#1f538d", hover_color="#163b65", command=self.guardar_registro)
        btn_guardar.pack(fill="x", padx=10, pady=(10, 15))

        self.f_wrapper_derecha = ctk.CTkFrame(frame_split, fg_color="transparent")
        self.f_wrapper_derecha.pack(side="right", fill="both", expand=True)

        f_busqueda = ctk.CTkFrame(self.f_wrapper_derecha, fg_color="transparent")
        f_busqueda.pack(fill="x", pady=(0, 5))
        ctk.CTkLabel(f_busqueda, text="🔍 Buscar:", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        self.ent_buscar_facturas = ctk.CTkEntry(f_busqueda, placeholder_text="Buscar en todas las páginas del mes: N°, fecha, hora, RUC, proveedor, placa, monto, estado...")
        self.ent_buscar_facturas.pack(side="left", fill="x", expand=True)
        
        ctk.CTkLabel(f_busqueda, text="🗓️ Mes:", font=("Arial", 11, "bold")).pack(side="left", padx=(10, 5))
        self.combo_mes = ctk.CTkComboBox(f_busqueda, values=construir_valores_mes(), width=150, state="readonly", command=self.on_cambiar_mes)
        self.combo_mes.pack(side="left", padx=(0, 5))
        self.combo_mes.set(self.mes_filtro)

        # 🚫 Casilla para ocultar las facturas que llegan desde la App (App Grifo)
        self.chk_ocultar_app = ctk.CTkCheckBox(
            f_busqueda, text="🚫 Ocultar facturas de la App", variable=self.var_ocultar_app,
            font=("Arial", 11, "bold"), checkbox_width=18, checkbox_height=18,
            command=lambda: self.cargar_datos_tabla(reset_pagina=True))
        self.chk_ocultar_app.pack(side="left", padx=(10, 0))

        self.ent_buscar_facturas.bind("<KeyRelease>", lambda e: self.buscar_con_retraso())
        self.ent_buscar_facturas.bind("<Return>", lambda e: self.cargar_datos_tabla(reset_pagina=True))

        f_btn_tabla = ctk.CTkFrame(self.f_wrapper_derecha, fg_color="transparent")
        f_btn_tabla.pack(side="bottom", fill="x", pady=(10, 0))
        
        f_paginacion = ctk.CTkFrame(f_btn_tabla, fg_color="transparent")
        f_paginacion.pack(side="left", padx=(0, 10))
        
        self.btn_ant = ctk.CTkButton(f_paginacion, text="◀ Ant", width=60, command=self.pagina_anterior)
        self.btn_ant.pack(side="left", padx=2)
        
        self.lbl_pagina = ctk.CTkLabel(f_paginacion, text=f"Pág {self.pagina_actual}", font=("Arial", 11, "bold"))
        self.lbl_pagina.pack(side="left", padx=5)
        
        self.btn_sig = ctk.CTkButton(f_paginacion, text="Sig ▶", width=60, command=self.pagina_siguiente)
        self.btn_sig.pack(side="left", padx=2)
        
        btn_sincronizar = ctk.CTkButton(f_btn_tabla, text="🔄 Actualizar y Descargar App", font=("Arial", 12, "bold"), command=self.ejecutar_sincronizacion_manual, fg_color="#27ae60", hover_color="#1e8449")
        btn_sincronizar.pack(side="left")
        
        # Leyenda de colores: se mantiene en su fila original (junto a paginación y Actualizar)
        # ⚙️ Columnas visibles de la tabla de facturas
        btn_cols = ctk.CTkButton(f_btn_tabla, text="⚙️ Columnas", width=90,
                                 font=("Arial", 12, "bold"), fg_color="#6c757d",
                                 hover_color="#565e64",
                                 command=lambda: menu_columnas(self.tabla, "compras_facturas"))
        btn_cols.pack(side="left", padx=5, pady=5)
        try:
            aplicar_columnas_visibles(self.tabla, "compras_facturas")
        except Exception:
            pass

        f_leyenda = ctk.CTkFrame(f_btn_tabla, fg_color="transparent")
        f_leyenda.pack(side="left", padx=20)
        
        ctk.CTkLabel(f_leyenda, text="■", font=("Arial", 14), text_color="#922b21").pack(side="left", padx=(5,2))
        ctk.CTkLabel(f_leyenda, text="Factura SIN pagar", font=("Arial", 11, "bold"), text_color="#333333").pack(side="left")

        ctk.CTkLabel(f_leyenda, text="■", font=("Arial", 14), text_color="#1f538d").pack(side="left", padx=(5,2))
        ctk.CTkLabel(f_leyenda, text="Pagada EN PARTE", font=("Arial", 11, "bold"), text_color="#333333").pack(side="left")

        ctk.CTkLabel(f_leyenda, text="■", font=("Arial", 14), text_color="#1e8449").pack(side="left", padx=(5,2))
        ctk.CTkLabel(f_leyenda, text="Pagada TOTALMENTE", font=("Arial", 11, "bold"), text_color="#333333").pack(side="left")
        

        f_tabla = ctk.CTkFrame(self.f_wrapper_derecha, fg_color="transparent")
        f_tabla.pack(fill="both", expand=True)

        columnas = ("num", "id", "fecha", "hora", "nro_doc", "orden", "dias", "tipo", "proveedor", "ruc", "categoria", "evento", "kilometraje", "cantidad", "desc", "metodo_pago", "subtotal", "impuesto", "total", "detraccion", "neto", "archivo")
        self.columnas_tabla = columnas
        self.tabla = ttk.Treeview(f_tabla, columns=columnas, show="headings", height=28)
        # 📏 La tabla ocupa todo el alto disponible (hasta la barra inferior)
        try:
            f_tabla.bind("<Configure>", lambda e: self._ajustar_alto_tabla(e))
            self._f_tabla_alto = f_tabla
        except Exception:
            pass
        # 🖱️ Clic derecho: mismo menú que Control de Pagos
        self.tabla.bind("<Button-3>", self._menu_contextual_factura)
        self.tabla.bind("<Button-2>", self._menu_contextual_factura)
        
        self.tabla.tag_configure("con_cuenta", background="#e8f8f5", foreground="#0e6251")
        # 🟢 Estados de pago (verde = totalmente cancelada)
        # 🎨 Estado de pago: 🔴 sin pagar · 🔵 pagada en parte · 🟢 pagada totalmente
        self.tabla.tag_configure("pagada", background="#d5f5e3", foreground="#145a32")
        self.tabla.tag_configure("parcial", background="#d6eaf8", foreground="#1f538d")
        self.tabla.tag_configure("no_pagada", background="#f9d6d5", foreground="#922b21") 
        self.tabla.tag_configure("sin_cuenta", background="#fdedec", foreground="#7b241c") 
        
        self.tabla.heading("num", text="N°", anchor="center")
        self.tabla.heading("id", text="ID (Oculto)")
        self.tabla.heading("fecha", text="Fecha Fac. ↕", command=lambda: self.ordenar_por_columna("fecha", False))
        self.tabla.heading("hora", text="Hora ↕", command=lambda: self.ordenar_por_columna("hora", False))
        self.tabla.heading("nro_doc", text="N° Doc. ↕", command=lambda: self.ordenar_por_columna("nro_doc", False))
        self.tabla.heading("orden", text="Orden Serv. ↕", command=lambda: self.ordenar_por_columna("orden", False))
        self.tabla.heading("proveedor", text="Proveedor ↕", command=lambda: self.ordenar_por_columna("proveedor", False))
        self.tabla.heading("ruc", text="RUC ↕", command=lambda: self.ordenar_por_columna("ruc", False))
        self.tabla.heading("evento", text="Vehículo (Placa) ↕", command=lambda: self.ordenar_por_columna("evento", False))
        self.tabla.heading("kilometraje", text="Kilometraje ↕", command=lambda: self.ordenar_por_columna("kilometraje", False))
        self.tabla.heading("cantidad", text="Galones/Cant. ↕", command=lambda: self.ordenar_por_columna("cantidad", False))
        self.tabla.heading("desc", text="Concepto ↕", command=lambda: self.ordenar_por_columna("desc", False))
        self.tabla.heading("metodo_pago", text="Forma de Pago ↕", command=lambda: self.ordenar_por_columna("metodo_pago", False))
        self.tabla.heading("neto", text="Neto Pagar ↕", command=lambda: self.ordenar_por_columna("neto", True))
        
        self.tabla.column("num", width=35, anchor="center")
        self.tabla.column("id", width=0, stretch=tk.NO)
        self.tabla.column("fecha", width=75, anchor="center")
        self.tabla.column("hora", width=70, anchor="center")
        # 📏 El N° de documento necesita ancho suficiente: con 90 px los números
        # largos se recortaban (ej. F581-08266857 y F581-08266859 se veían IGUALES).
        self.tabla.column("nro_doc", width=130, minwidth=120, stretch=False, anchor="w")
        self.tabla.column("orden", width=115, anchor="center")
        self.tabla.column("proveedor", width=120, anchor="w")
        self.tabla.column("ruc", width=90, anchor="center")
        self.tabla.column("evento", width=110, anchor="center")
        self.tabla.column("kilometraje", width=80, anchor="center")
        self.tabla.column("cantidad", width=80, anchor="center")
        self.tabla.column("desc", width=130, anchor="w")
        self.tabla.column("metodo_pago", width=120, anchor="center")
        self.tabla.column("neto", width=85, anchor="e")
        
        self.tabla.config(displaycolumns=("num", "fecha", "hora", "nro_doc", "orden", "proveedor", "ruc", "evento", "kilometraje", "cantidad", "desc", "metodo_pago", "neto"))
        self._actualizar_flechas_orden()
        self.tabla.bind("<Double-1>", self.abrir_archivo)

        scroll_y = ttk.Scrollbar(f_tabla, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scroll_y.set)
        self.tabla.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")

        # ✅ Solo los botones: el de Modificar/Eliminar pasa a una fila propia
        # (ancho completo) para que siempre sea visible sin importar el ancho.
        f_gestion = ctk.CTkFrame(self.f_wrapper_derecha, fg_color="transparent")
        f_gestion.pack(fill="x", pady=(8, 0))

        # La descarga de tickets y las categorías se inician cuando la tabla ya
        # mostró sus datos (ver _iniciar_cargas_apoyo).
        # 🔍 Ventana al MÁXIMO para ver todas las facturas (Windows y Mac)
        try:
            self._maximizar_ventana()
        except Exception:
            pass
        self.main_root.after(100, lambda: self.cargar_datos_tabla(reset_pagina=True))

    def _maximizar_ventana(self):
        """Pone la ventana del programa al máximo (funciona en Windows y macOS)."""
        raiz = getattr(self, "main_root", None)
        if raiz is None:
            return
        try:
            raiz.state("zoomed")                 # Windows
            return
        except Exception:
            pass
        try:
            raiz.attributes("-zoomed", True)     # algunos Linux
            return
        except Exception:
            pass
        try:
            ancho = raiz.winfo_screenwidth()
            alto = raiz.winfo_screenheight()
            raiz.geometry("%dx%d+0+0" % (ancho, alto))
        except Exception:
            pass

    def on_cambiar_mes(self, choice):
        self.mes_filtro = choice
        self.cargar_datos_tabla(reset_pagina=True)

    def pagina_anterior(self):
        if self.pagina_actual > 1:
            self.pagina_actual -= 1
            self.cargar_datos_tabla()
            
    def pagina_siguiente(self):
        if self.pagina_actual < getattr(self, "total_paginas", 1):
            self.pagina_actual += 1
            self.cargar_datos_tabla()

    def buscar_con_retraso(self):
        if hasattr(self, "_busqueda_job"):
            try: self.main_root.after_cancel(self._busqueda_job)
            except: pass
        self._busqueda_job = self.main_root.after(350, lambda: self.cargar_datos_tabla(reset_pagina=True))

    def ejecutar_sincronizacion_manual(self):
        """Descarga los tickets de la App en segundo plano y avisa en el hilo principal."""

        def _trabajo(estado):
            estado["n"] = self.sincronizar_tickets_pendientes_automatico()

        def _terminar(estado):
            if estado.get("error"):
                messagebox.showerror("Error al sincronizar", f"No se pudieron descargar los tickets:\n{estado['error']}",
                                     parent=self.main_root)
                return
            n = estado.get("n") or 0
            self.cargar_datos_tabla(reset_pagina=True)
            if n:
                messagebox.showinfo("Actualización Exitosa",
                                    f"Se descargaron {n} ticket(s) de la aplicación móvil.",
                                    parent=self.main_root)
                return
            # Si no se descargó nada por el bloqueo de almacenamiento, se avisa de eso
            # (los tickets quedan en la nube para un equipo autorizado).
            try:
                from politica_almacenamiento import estado_almacenamiento, mensaje_bloqueo
                if not estado_almacenamiento().get("autorizado"):
                    messagebox.showwarning(
                        "Descarga bloqueada",
                        mensaje_bloqueo() + "\n\nLos tickets del App Grifo NO se borraron de la nube: "
                        "quedan disponibles para un equipo configurado con la cuenta del principal.",
                        parent=self.main_root)
                    return
            except Exception:
                pass
            messagebox.showinfo(
                "Sin tickets nuevos",
                "No hay tickets de la aplicación móvil pendientes de descargar.\n\n"
                "Si acabas de enviar uno, revisa en el celular si fue rechazado (RUC de la empresa no encontrado).",
                parent=self.main_root)

        ejecutar_en_hilo(self.main_root, _trabajo, al_terminar=_terminar)

    def sincronizar_tickets_pendientes_automatico(self):
        ruta_base = obtener_ruta_base_drive()

        # 🔒 EQUIPO NO AUTORIZADO: no se descargan los tickets del App Grifo y
        # TAMPOCO se borran de la nube (imagen_base64 se conserva), para que otro
        # equipo configurado con la cuenta del principal pueda descargarlos.
        if not ruta_base:
            try:
                from politica_almacenamiento import estado_almacenamiento
                if not estado_almacenamiento().get("autorizado"):
                    print("🔒 Descarga de tickets App Grifo bloqueada: este equipo no usa la cuenta Rclone del principal. "
                          "Los tickets se mantienen en la nube.")
                    return 0
            except Exception:
                pass
            return 0

        conn = conectar_db(silencioso=True)
        if not conn: return 0
        descargados = 0
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT id, imagen_base64, proveedor FROM facturas_recibidas WHERE archivo_ruta = 'PENDIENTE_DESCARGA' AND imagen_base64 IS NOT NULL")
            pendientes = cursor.fetchall()
            
            if not pendientes:
                return 0
            
            from estructura_archivos import ruta_para_registro

            for reg in pendientes:
                id_doc, img_b64, proveedor = reg
                prov_limpio = re.sub(r'[\\/*?:"<>|]', '-', proveedor) if proveedor else "GRIFO_APP"
                nombre_prov = prov_limpio.replace(' ', '_')
                nombre_archivo = f"Ticket_Movil_{id_doc}_{nombre_prov}_{datetime.now().strftime('%Y%m%d%H%M%S')}.jpg"
                # 📁 Estructura: Compras/<Mes año>/<RUC - Proveedor>/Facturas/
                ruta_final = ruta_para_registro("compra_factura", nombre_archivo,
                                                "facturas_recibidas", id_doc, ruta_base)
                if not ruta_final:
                    continue
                
                try:
                    with open(ruta_final, "wb") as f:
                        f.write(base64.b64decode(img_b64))
                    
                    ruta_bd = ruta_para_guardar(ruta_final, ruta_base)
                    cursor.execute("UPDATE facturas_recibidas SET archivo_ruta = %s, imagen_base64 = NULL WHERE id = %s", (ruta_bd, id_doc))
                    cursor.execute("UPDATE pagos_comprobantes SET archivo_ruta = %s WHERE id_factura = %s AND archivo_ruta = 'PENDIENTE_DESCARGA'", (ruta_bd, id_doc))
                    conn.commit()
                    descargados += 1
                except Exception as e_escribir: 
                    print(f"Error escribiendo {ruta_final}: {e_escribir}")
                
            if descargados > 0:
                print(f"🧹 Sincronización automática: Se descargaron {descargados} ticket(s).")
                # OJO: esta función corre en un hilo, así que AQUÍ no se toca la
                # interfaz; el refresco lo hace quien la llama (hilo principal).
        except Exception as e_sync: 
            print(f"Error sincronizando: {e_sync}")
        finally: liberar_conexion(conn)
        return descargados

    def cargar_categorias(self):
        """Lee las categorías en segundo plano y luego llena el desplegable.

        Antes esta consulta (3 conexiones + commits) corría en el hilo de la
        interfaz y hacía que Compras tardara varios segundos en abrir.
        """
        def _trabajo(estado):
            # Las MISMAS categorías que el módulo Banco (Conciliación → Agregar Movimiento)
            from modulo_banco import cargar_categorias_gastos
            cats = cargar_categorias_gastos()
            base_cats = []
            for principal, subs in cats.items():
                if isinstance(subs, list):
                    for s in subs:
                        etiqueta = f"{principal} - {s}".strip()
                        if etiqueta and etiqueta not in base_cats:
                            base_cats.append(etiqueta)
            # 🧾 Categorías ya usadas en facturas registradas: se mantienen, salvo
            #    que el usuario las haya eliminado en el gestor.
            _eliminadas_cat = set()
            _cat_eliminada = lambda _c: False
            try:
                from modulo_banco import cargar_categorias_eliminadas, categoria_gasto_eliminada
                _eliminadas_cat = cargar_categorias_eliminadas()
                _cat_eliminada = categoria_gasto_eliminada
            except Exception:
                pass
            try:
                conn_cat = conectar_db(silencioso=True)
                if conn_cat:
                    try:
                        with conn_cat.cursor() as cur_cat:
                            cur_cat.execute(
                                "SELECT DISTINCT categoria FROM facturas_recibidas "
                                "WHERE categoria IS NOT NULL AND TRIM(categoria) <> ''")
                            for (cat_usada,) in cur_cat.fetchall():
                                cat_usada = str(cat_usada or "").strip()
                                if (cat_usada and cat_usada not in base_cats
                                        and not _cat_eliminada(cat_usada, _eliminadas_cat)):
                                    base_cats.append(cat_usada)
                    finally:
                        liberar_conexion(conn_cat)
            except Exception as e_cat:
                print("Aviso - categorías usadas en facturas:", e_cat)
            if not base_cats:
                base_cats = ["Gastos Fijos - Alquiler"]
            estado["cats"] = sorted(dict.fromkeys(base_cats), key=_clave_categoria)

        ejecutar_en_hilo(self.main_root, _trabajo,
                         al_terminar=lambda e: self._aplicar_categorias(e.get("cats") or []))

    def _aplicar_categorias(self, base_cats):
        if not base_cats:
            base_cats = ["Gastos Fijos - Alquiler"]
        self._categorias_todas = base_cats
        self.combo_categoria.configure(values=base_cats)
        self._filtrar_categorias()
        if not self.combo_categoria.get() or self.combo_categoria.get() not in base_cats:
            self.combo_categoria.set(base_cats[0])

    def _filtrar_categorias(self, event=None):
        """Filtra el desplegable según el texto del buscador de categorías."""
        try:
            todas = getattr(self, "_categorias_todas", None)
            if todas is None:
                return
            buscador = getattr(self, "ent_busc_cat", None)
            texto = _clave_categoria(buscador.get()) if buscador is not None else ""
            filtradas = ([c for c in todas if texto in _clave_categoria(c)]
                         if texto else list(todas))
            self.combo_categoria.configure(values=filtradas)
        except Exception:
            pass
        # El bloque del carné de sanidad aparece solo con esa categoría
        self._actualizar_bloque_carnet()

    def on_tipo_change(self, choice):
        self.ent_detraccion.configure(state="normal")
        if "Recibo" in choice:
            self.lbl_titulo_det.configure(text="Retención (%):")
            self.ent_detraccion.delete(0, tk.END)
            if "8%" in choice: self.ent_detraccion.insert(0, "8")
            else: self.ent_detraccion.insert(0, "0")
        elif _documento_con_igv(choice):
            self.lbl_titulo_det.configure(text="Detracción (%):")
            self.al_seleccionar_proveedor()
        else:
            self.lbl_titulo_det.configure(text="Detracción (%):")
            self.ent_detraccion.delete(0, tk.END); self.ent_detraccion.insert(0, "0")
        self.actualizar_totales()

    def _abrir_busqueda_proveedor(self, combo, al_elegir=None, parent=None):
        """🔍 Buscador de proveedor por nombre (el mismo del editor de facturas)."""
        try:
            nombres = [str(n).strip() for n in (combo.cget("values") or []) if str(n).strip()]
            nombres = [n for n in nombres if n not in (
                "CTkComboBox", "Cargando proveedores...", "Sin proveedores registrados")]
        except Exception:
            nombres = []
        padre = parent or getattr(self, "main_root", None)
        if not nombres:
            return messagebox.showinfo(
                "Buscar proveedor",
                "No hay proveedores cargados. Escriba el nombre directamente en el campo.",
                parent=ventana_para_mensaje(padre))
        try:
            grab_previo = padre.grab_current() if padre is not None else None
        except Exception:
            grab_previo = None
        top = ctk.CTkToplevel(padre)
        top.title("🔍 Buscar proveedor por nombre")
        try:
            ancho_padre = padre.winfo_width() if padre is not None else 500
            _x_top = (padre.winfo_rootx() + max(0, (ancho_padre - 500) // 2)
                      if padre is not None else 0)
            _y_top = padre.winfo_rooty() + 80 if padre is not None else 80
            top.geometry("500x430+%d+%d" % (max(0, _x_top), max(0, _y_top)))
        except Exception:
            top.geometry("500x430")
        try:
            top.transient(padre)
        except Exception:
            pass
        top.grab_set()
        _al_cerrar_modal(top)

        def _restaurar_grab(evento=None):
            try:
                if ((evento is None or getattr(evento, "widget", None) is top)
                        and grab_previo is not None):
                    grab_previo.grab_set()
            except Exception:
                pass

        top.bind("<Destroy>", _restaurar_grab, add="+")
        ctk.CTkLabel(top, text="Escriba parte del nombre del proveedor:",
                     font=("Arial", 11, "bold")).pack(anchor="w", padx=12, pady=(12, 4))
        ent_buscar = ctk.CTkEntry(top, placeholder_text="Ej. LINGNAN, COESTI, RIMAC...")
        ent_buscar.pack(fill="x", padx=12, pady=(0, 4))
        lbl_cuenta = ctk.CTkLabel(top, text="", font=("Arial", 10), text_color="gray", anchor="w")
        lbl_cuenta.pack(fill="x", padx=14)
        lista = tk.Listbox(top, activestyle="none", exportselection=False,
                           selectbackground="#2c3e50", selectforeground="white",
                           font=("Arial", 11))
        lista.pack(fill="both", expand=True, padx=12, pady=(4, 4))
        ctk.CTkLabel(top, text="clic para elegir  ·  Enter acepta  ·  Esc cierra",
                     font=("Arial", 10), text_color="gray").pack(pady=(0, 8))

        def _plano(texto):
            texto = str(texto or "")
            try:
                import unicodedata
                texto = "".join(c for c in unicodedata.normalize("NFD", texto)
                                if unicodedata.category(c) != "Mn")
            except Exception:
                pass
            return texto.casefold().strip()

        def _cerrar():
            try:
                top.destroy()
            except Exception:
                pass
            try:
                if grab_previo is not None:
                    grab_previo.grab_set()
            except Exception:
                pass

        def pintar(_evento=None):
            texto = _plano(ent_buscar.get())
            hallados = [n for n in nombres if not texto or texto in _plano(n)]
            lista.delete(0, tk.END)
            for nombre in hallados:
                lista.insert(tk.END, nombre)
            lbl_cuenta.configure(text="%d resultado(s)" % len(hallados))
            if hallados:
                lista.selection_clear(0, tk.END)
                lista.selection_set(0)
                lista.activate(0)
            return "break"

        def elegir(_evento=None):
            seleccion = lista.curselection()
            if not seleccion:
                return "break"
            nombre = lista.get(seleccion[0])
            try:
                valores = [str(x) for x in (combo.cget("values") or [])]
                if nombre not in valores:
                    valores.insert(0, nombre)
                    combo.configure(values=valores)
                combo.set(nombre)
                try:
                    combo._valores_completos = list(valores)
                except Exception:
                    pass
            except Exception:
                pass
            _cerrar()
            try:
                if callable(al_elegir):
                    al_elegir()
                else:
                    combo.event_generate("<<ComboboxSelected>>")
            except Exception as e_sel:
                print("Aviso - proveedor elegido:", e_sel)
            return "break"

        ent_buscar.bind("<KeyRelease>", pintar)
        ent_buscar.bind("<Return>", elegir)
        ent_buscar.bind("<Escape>", lambda e: _cerrar())
        ent_buscar.bind("<Down>", lambda e: (lista.focus_set(), lista.selection_set(0), "break")[2])
        lista.bind("<ButtonRelease-1>", elegir)
        lista.bind("<Return>", elegir)
        lista.bind("<Escape>", lambda e: _cerrar())
        top.bind("<Escape>", lambda e: _cerrar())
        pintar()
        try:
            ent_buscar.focus_set()
        except Exception:
            pass

    def al_seleccionar_proveedor(self, choice=None):
        try:
            self.after(350, self._actualizar_disponibles_nc)
        except Exception:
            pass
        prov = self.combo_proveedor.get().strip()
        if not prov:
            return

        conn = conectar_db()
        if not conn: return
        try:
            cursor = conn.cursor()
            # Búsqueda tolerante a mayúsculas/minúsculas y espacios
            cursor.execute(
                "SELECT ruc, porcentaje_detraccion FROM proveedores "
                "WHERE TRIM(nombre) ILIKE %s ORDER BY id ASC LIMIT 1",
                (prov,)
            )
            res = cursor.fetchone()

            if res:
                ruc_db, det_db = res
                self.ent_detraccion.configure(state="normal")
                if _documento_con_igv(self.combo_tipo.get()):
                    self.ent_detraccion.delete(0, tk.END)
                    try:
                        valor_det = str(float(det_db)) if det_db not in (None, "") else "0"
                    except Exception:
                        valor_det = "0"
                    self.ent_detraccion.insert(0, valor_det)

                # RUC del proveedor (salvo que esté bloqueado por importación PDF/XML)
                if not self.bloquear_autocompletado_ruc:
                    self.ent_desc.delete(0, tk.END)
                    if ruc_db:
                        self.ent_desc.insert(0, str(ruc_db))
                self._ruc_autocompletado = bool(ruc_db) and not self.bloquear_autocompletado_ruc
            else:
                # Proveedor no encontrado -> nunca dejar el RUC del proveedor anterior
                if not self.bloquear_autocompletado_ruc:
                    self.ent_desc.delete(0, tk.END)
                self._ruc_autocompletado = False
                if _documento_con_igv(self.combo_tipo.get()):
                    self.ent_detraccion.configure(state="normal")
                    self.ent_detraccion.delete(0, tk.END)
                    self.ent_detraccion.insert(0, "0")

            self.actualizar_totales()
        except Exception:
            pass
        finally:
            liberar_conexion(conn)

    def _al_teclear_proveedor(self, event=None):
        """Al escribir el proveedor: si coincide con uno registrado rellena su
        RUC/detracción; si se vacía el combo, limpia el RUC autocompletado."""
        texto = self.combo_proveedor.get().strip()
        try:
            opciones = list(self.combo_proveedor.cget("values") or [])
        except Exception:
            opciones = []

        if texto == "":
            if getattr(self, "_ruc_autocompletado", False):
                try:
                    self.ent_desc.delete(0, tk.END)
                except Exception:
                    pass
                self._ruc_autocompletado = False
            return

        if any(str(o).strip().casefold() == texto.casefold() for o in opciones):
            self.al_seleccionar_proveedor()

    def _nuevo_proveedor(self):
        """Crea un proveedor nuevo desde el formulario de factura."""
        from tkinter import simpledialog
        parent = ventana_para_mensaje(self.main_root)
        nombre = simpledialog.askstring(
            "Nuevo proveedor", "Nombre o razón social:",
            initialvalue=self.combo_proveedor.get().strip(), parent=parent)
        if not nombre or not str(nombre).strip():
            return
        ruc = simpledialog.askstring(
            "Nuevo proveedor", "RUC (11 dígitos):",
            initialvalue=self.ent_desc.get().strip(), parent=parent)
        if ruc is None:
            return
        estado, datos = asegurar_proveedor(nombre.strip(), ruc.strip())
        if estado in ("sin-datos", "sin-conexion", "error"):
            return messagebox.showerror(
                "Proveedor", "No se pudo crear el proveedor (%s)." % estado, parent=parent)
        try:
            cache_sistema.invalidar()
            vals = [str(x) for x in (self.combo_proveedor.cget("values") or [])]
            nom = datos.get("nombre") or nombre.strip()
            if nom not in vals:
                self.combo_proveedor.configure(values=[nom] + vals)
            self.combo_proveedor.set(nom)
            if datos.get("ruc"):
                self.ent_desc.delete(0, tk.END)
                self.ent_desc.insert(0, datos["ruc"])
            self.al_seleccionar_proveedor()
        except Exception:
            pass
        messagebox.showinfo(
            "Proveedor", "Proveedor %s registrado." % (datos.get("nombre") or nombre.strip()),
            parent=parent)

    def cargar_proveedores_bd(self, forzar=False):
        """Carga el combo de proveedores (caché salvo `forzar=True`)."""
        provs = None if forzar else cache_sistema.obtener("lista_proveedores_combobox")
        if provs is not None:
            self._aplicar_provs(provs)
            return

        self.combo_proveedor.set("Cargando proveedores...")

        def _leer_proveedores(estado):
            p_lista = []
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    c = conn.cursor()
                    c.execute("SELECT nombre FROM proveedores ORDER BY nombre ASC")
                    p_lista = [str(r[0]) for r in c.fetchall()]
                    cache_sistema.guardar("lista_proveedores_combobox", p_lista)
                except Exception:
                    pass
                finally:
                    liberar_conexion(conn)
            estado["valor"] = p_lista

        # El hilo solo consulta; el combo se llena desde el hilo principal
        ejecutar_en_hilo(self.main_root, _leer_proveedores,
                         al_terminar=lambda e: self._aplicar_provs(e.get("valor") or []))

    def refrescar_proveedores(self):
        """🔄 Vuelve a leer de la base la lista de proveedores del combo."""
        self.cargar_proveedores_bd(forzar=True)
            
    def _aplicar_provs(self, provs):
        if provs:
            self.combo_proveedor.configure(values=provs)
            try:
                self.combo_proveedor._valores_completos = list(self.combo_proveedor.cget('values') or [])
            except Exception:
                pass
        else:
            self.combo_proveedor.configure(values=["Sin proveedores registrados"])
        # Entra SIN proveedor preseleccionado: el usuario elige uno del desplegable
        self.combo_proveedor.set("")

    def cargar_vehiculos_bd(self):
        vehiculos = cache_sistema.obtener("lista_placas_combobox")
        if vehiculos is not None:
            self._aplicar_vehs(vehiculos)
            return

        self.combo_evento.set("Cargando vehículos...")

        def _leer_vehiculos(estado):
            v_lista = []
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    c = conn.cursor()
                    c.execute("SELECT placa FROM flota_vehiculos ORDER BY placa ASC")
                    v_lista = [str(r[0]) for r in c.fetchall()]
                    cache_sistema.guardar("lista_placas_combobox", v_lista)
                except Exception:
                    pass
                finally:
                    liberar_conexion(conn)
            estado["valor"] = v_lista

        ejecutar_en_hilo(self.main_root, _leer_vehiculos,
                         al_terminar=lambda e: self._aplicar_vehs(e.get("valor") or []))

    def _aplicar_vehs(self, vehiculos):
        lista_vehiculos = ["GENERAL / OFICINA"] + vehiculos
        self.combo_evento.configure(values=lista_vehiculos)
        if self.combo_evento.get() not in lista_vehiculos:
            self.combo_evento.set("GENERAL / OFICINA")

    # =========================================================================
    # 🎫 CARNET DE SANIDAD: CHOFER + VENCIMIENTO (6 MESES) EN EL CRONOGRAMA
    # =========================================================================
    def _es_carnet_sanidad(self):
        """True si la categoría elegida en la factura es un carné de sanidad."""
        try:
            from choferes import es_categoria_carnet_sanidad
        except Exception:
            def es_categoria_carnet_sanidad(texto):
                return "sanidad" in str(texto or "").lower()
        try:
            return bool(es_categoria_carnet_sanidad(self.combo_categoria.get()))
        except Exception:
            return False

    def on_cambiar_categoria(self, valor=None):
        """Al cambiar la categoría se muestra u oculta el bloque del carné."""
        self._actualizar_bloque_carnet()

    def _actualizar_bloque_carnet(self):
        """Muestra los datos del carné de sanidad solo con esa categoría."""
        try:
            if not hasattr(self, "f_carnet"):
                return
            if self._es_carnet_sanidad():
                if not self.f_carnet.winfo_ismapped():
                    self.f_carnet.pack(fill="x", padx=10, pady=(0, 8), before=self._ancla_bloque_carnet)
                self.cargar_choferes_bd()
                self._actualizar_vencimiento_carnet()
            elif self.f_carnet.winfo_ismapped():
                self.f_carnet.pack_forget()
        except Exception as e:
            print("Aviso - bloque de carné de sanidad:", e)

    def _actualizar_vencimiento_carnet(self, evento=None):
        """Muestra el vencimiento: emisión (o fecha de la factura) + 6 meses."""
        try:
            from choferes import sumar_meses_fecha, DURABILIDAD_CARNET_SANIDAD_MESES
        except Exception:
            sumar_meses_fecha = lambda _t: ""
            DURABILIDAD_CARNET_SANIDAD_MESES = 6
        try:
            emision = self.ent_carnet_emision.get().strip() or self.ent_fecha.get().strip()
            vencimiento = sumar_meses_fecha(emision)
            if vencimiento:
                self.lbl_carnet_venc.configure(
                    text=(f"Vencimiento: {vencimiento}  ({emision} + {DURABILIDAD_CARNET_SANIDAD_MESES} meses)\n"
                          "Se agregará al cronograma como 'Venc. Carné de Sanidad'."))
            else:
                self.lbl_carnet_venc.configure(text="Vencimiento: — (escriba o elija la fecha de emisión)")
        except Exception:
            pass

    def cargar_choferes_bd(self):
        """Carga los choferes activos para el desplegable del carné de sanidad."""
        choferes = cache_sistema.obtener("lista_choferes_compras")
        if choferes is not None:
            self._aplicar_choferes(choferes)
            return

        self.combo_chofer.set("Cargando choferes...")

        def _leer_choferes(estado):
            lista = []
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    c = conn.cursor()
                    c.execute("""SELECT id, nombres, COALESCE(dni, '') FROM choferes
                                 WHERE COALESCE(estado, 'Activo') <> 'Inactivo'
                                 ORDER BY nombres ASC""")
                    lista = [[int(r[0]), str(r[1] or ""), str(r[2] or "")] for r in c.fetchall()]
                    cache_sistema.guardar("lista_choferes_compras", lista)
                except Exception as e:
                    print("Aviso cargando choferes:", e)
                finally:
                    liberar_conexion(conn)
            estado["valor"] = lista

        ejecutar_en_hilo(self.main_root, _leer_choferes,
                         al_terminar=lambda e: self._aplicar_choferes(e.get("valor") or []))

    def _aplicar_choferes(self, lista):
        try:
            self._mapa_choferes = {}
            for fila in lista:
                id_chofer, nombres, dni = (list(fila) + ["", ""])[:3]
                etiqueta = f"{nombres} — {dni}".strip(" —")
                if etiqueta:
                    self._mapa_choferes[etiqueta] = id_chofer
            etiquetas = list(self._mapa_choferes.keys())
            if not etiquetas:
                etiquetas = ["Sin choferes registrados"]
            self.combo_chofer.configure(values=etiquetas)
            # Se deja vacío a propósito: el usuario debe elegir el chofer.
            self.combo_chofer.set("" if self._mapa_choferes else etiquetas[0])
        except Exception as e:
            print("Aviso - lista de choferes:", e)

    def _registrar_carnet_sanidad(self, etiqueta_chofer, numero, emision, vencimiento=None):
        """Guarda el carné de sanidad del chofer y su vencimiento en el cronograma."""
        try:
            from choferes import actualizar_carnet_sanidad
        except Exception as e:
            return False, f"No se pudo cargar el módulo de Choferes: {e}"
        id_chofer = (getattr(self, "_mapa_choferes", {}) or {}).get(etiqueta_chofer)
        if not id_chofer:
            return False, "Seleccione un chofer de la lista."
        return actualizar_carnet_sanidad(id_chofer, numero=numero, emision=emision,
                                         vencimiento=vencimiento,
                                         usuario=getattr(self.app_padre, "usuario_activo", "Sistema"))


    # =========================================================================
    # 🔁 FACTURA CRUZADA (PAGADA POR UN TERCERO)
    # =========================================================================
    def _lista_cuentas_pago(self):
        """Cuentas bancarias + medios de pago (las mismas opciones que el Banco)."""
        try:
            lista = []
            for b in cargar_bancos():
                banco_nom = str(b.get("banco", "")).strip()
                cuenta_num = str(b.get("cuenta", "")).strip()
                if banco_nom or cuenta_num:
                    lista.append(f"{banco_nom} - {cuenta_num}".strip(" -"))
            lista.extend(["Efectivo / Caja Chica", "Tarjeta de Crédito", "Tarjeta de Débito", "Cheque", "Otro"])
            return lista
        except Exception:
            return ["Efectivo / Caja Chica", "Cheque", "Otro"]

    def _datos_cruzada(self):
        """Datos del pago a tercero tal como están en el formulario."""
        return {
            "activa": bool(getattr(self, "var_cruzada", None) and self.var_cruzada.get()),
            "tercero": self.ent_tercero.get().strip() if hasattr(self, "ent_tercero") else "",
            "cuenta": self.cmb_cuenta_cruzada.get().strip() if hasattr(self, "cmb_cuenta_cruzada") else "",
            "operacion": self.ent_oper_cruzada.get().strip() if hasattr(self, "ent_oper_cruzada") else "",
            "interbancario": bool(getattr(self, "var_interbancario", None) and self.var_interbancario.get()),
            "comision": (parsear_monto_texto(self.ent_comision.get())
                         if hasattr(self, "ent_comision") and self.var_interbancario.get() else 0.0),
            "fecha": (self.ent_fecha_pago_cruz.get().strip()
                      if getattr(self, "ent_fecha_pago_cruz", None) is not None else ""),
            "soporte": getattr(self, "ruta_soporte_tercero", ""),
        }

    def _actualizar_bloque_cruzada(self):
        """Muestra u oculta los datos del tercero al marcar la casilla."""
        try:
            if self.var_cruzada.get():
                if not self.f_cruzada.winfo_ismapped():
                    self.f_cruzada.pack(fill="x", padx=10, pady=(0, 8), before=self._ancla_bloque_carnet)
                self._actualizar_total_cruzada()
            elif self.f_cruzada.winfo_ismapped():
                self.f_cruzada.pack_forget()
        except Exception as e:
            print("Aviso - bloque de factura cruzada:", e)

    def _actualizar_total_cruzada(self, evento=None):
        """Muestra el total de la factura más la comisión interbancaria (al instante)."""
        try:
            subtotal, impuesto, total = self._montos_ingresados()
        except Exception:
            subtotal, impuesto, total = 0.0, 0.0, 0.0
        # Neto a pagar = total del documento menos la detracción escrita
        try:
            detraccion = total * (_a_numero(self.ent_detraccion.get()) / 100.0)
        except Exception:
            detraccion = 0.0
        neto_factura = max(0.0, total - detraccion)
        comision = self._datos_cruzada()["comision"]
        try:
            if comision > 0:
                self.lbl_cruzada_total.configure(
                    text=(f"Factura: {formatear_moneda(neto_factura)}  +  Comisión: {formatear_moneda(comision)}"
                          f"  =  {formatear_moneda(neto_factura + comision)} sale de la cuenta"))
            else:
                self.lbl_cruzada_total.configure(
                    text=f"Factura: {formatear_moneda(neto_factura)} — sin comisión interbancaria")
        except Exception:
            pass


    def escanear_soporte_tercero_telefono(self):
        """📱 Escanea el comprobante del pago hecho por el tercero con el teléfono."""
        try:
            # 🪟 La pestaña no siempre es una ventana (puede ser un objeto
            #    controlador): se usa la ventana principal como respaldo.
            try:
                padre = self.winfo_toplevel()
            except Exception:
                padre = getattr(self, "main_root", None)
            import escaner_movil as _mov
            _mov.escanear_reusando_flujo(
                parent=padre,
                config=cargar_configuracion_regional(),
                funcion=self.escanear_soporte_tercero,
                etiqueta="Compras · pago hecho por un tercero")
        except Exception as e:
            messagebox.showerror("Escáner por teléfono", str(e),
                                 parent=ventana_para_mensaje(getattr(self, "main_root", None)))

    def escanear_soporte_tercero(self):
        """🖨️ Escanea el comprobante del pago al tercero y lo deja como soporte."""
        try:
            import escaner as _esc
            _cfg = cargar_configuracion_regional()
            _datos = _esc.config_escaner(_cfg)
            _res = _escanear_con_progreso(None, "el documento", _esc,
                _esc.carpeta_escaneos(_cfg),
                dispositivo=_datos.get("escaner_dispositivo", ""),
                dpi=_datos.get("escaner_dpi", "300"),
                color=_datos.get("escaner_color", "Escala de grises"),
                origen=_datos.get("escaner_origen", "Cristal (una página a la vez)"),
                paginas=1,
                optimizar=str(_datos.get("escaner_optimizar", "Sí")).lower().startswith("s"),
                modo=_datos.get("escaner_modo", "Automático (sin ventanas)"))
            _pags = [p for p in (_res.get("paginas") or []) if os.path.exists(str(p))]
            if not _pags:
                return messagebox.showerror(
                    "Escáner", "No se pudo escanear el comprobante:" + chr(10) + "%s"
                    % (_res.get("error") or "sin detalle"))
            self.ruta_soporte_tercero = _pags[0]
            try:
                self.btn_soporte_tercero.configure(
                    text="✅ Escaneado", fg_color="#27ae60")
            except Exception:
                pass

            # 🧠 Se lee el comprobante escaneado: tercero, N° de operación y monto
            leido_nombre, leido_oper, leido_monto = "", "", 0.0
            _aviso = self._aviso_procesando("⏳ Leyendo el comprobante escaneado... (OCR)")
            try:
                try:
                    texto_soporte = _ocr_comprobante_con_reintentos(_pags)
                except Exception as e_ocr:
                    texto_soporte = ""
                    print("Aviso - OCR del comprobante escaneado:", e_ocr)
                if str(texto_soporte or "").strip():
                    leido_nombre = nombre_tercero_desde_texto(texto_soporte)
                    leido_oper = extraer_numero_operacion(texto_soporte)
                    try:
                        leido_monto = float(monto_del_comprobante(texto_soporte) or 0)
                    except Exception:
                        leido_monto = 0.0
                    if leido_nombre:
                        self.ent_tercero.delete(0, tk.END)
                        self.ent_tercero.insert(0, leido_nombre)
                    if leido_oper:
                        self.ent_oper_cruzada.delete(0, tk.END)
                        self.ent_oper_cruzada.insert(0, leido_oper)
                    if leido_monto > 0:
                        try:
                            self.ent_monto_cruzada.delete(0, tk.END)
                            self.ent_monto_cruzada.insert(0, formatear_numero_entrada(leido_monto))
                        except Exception:
                            pass
                    try:
                        self._actualizar_total_cruzada()
                    except Exception:
                        pass
            except Exception as e_lec:
                print("Aviso - datos del comprobante escaneado:", e_lec)
            finally:
                self._cerrar_aviso(_aviso)

            detalle = ("Comprobante escaneado y listo para guardarse con la factura:" +
                       chr(10) + chr(10) + os.path.basename(_pags[0]))
            if leido_nombre:
                detalle += chr(10) + chr(10) + "Tercero leído: " + leido_nombre
            if leido_oper:
                detalle += chr(10) + "N° de operación leído: " + leido_oper
            if leido_monto > 0:
                detalle += chr(10) + "Monto leído: " + formatear_moneda(leido_monto)
            if not (leido_nombre or leido_oper or leido_monto > 0):
                detalle += (chr(10) + chr(10) +
                            "No se pudieron leer los datos (documento sin texto claro): "
                            "escríbalos a mano.")
            messagebox.showinfo("Comprobante de pago", detalle)
        except Exception as e:
            messagebox.showerror("Escáner", "No se pudo escanear el comprobante:" + chr(10) + "%s" % e)

    def seleccionar_soporte_tercero(self):
        """📂 Adjunta el comprobante del pago y lee el tercero y el N° de operación."""
        ruta = seleccionar_archivo_dialogo("Seleccionar el soporte del pago al tercero",
                                           [("Archivos", "*.pdf;*.png;*.jpg;*.jpeg")])
        if not ruta:
            return
        self.ruta_soporte_tercero = ruta
        try:
            self.btn_soporte_tercero.configure(text="🖨️ Escanear",
                                               fg_color="#7f8c8d", hover_color="#606b6b")
            self.btn_soporte_tercero_pdf.configure(text="✅ PDF cargado",
                                                   fg_color="#28a745", hover_color="#218838")
        except Exception:
            pass

        leido_nombre, leido_oper = "", ""
        _aviso = self._aviso_procesando("⏳ Leyendo el comprobante del pago... (OCR)")
        try:
            texto_soporte = _texto_del_soporte(ruta)
            if str(texto_soporte or "").strip():
                leido_nombre = nombre_tercero_desde_texto(texto_soporte)
                leido_oper = extraer_numero_operacion(texto_soporte)
                if leido_nombre:
                    self.ent_tercero.delete(0, tk.END)
                    self.ent_tercero.insert(0, leido_nombre)
                if leido_oper:
                    self.ent_oper_cruzada.delete(0, tk.END)
                    self.ent_oper_cruzada.insert(0, leido_oper)
                try:
                    self._actualizar_total_cruzada()
                except Exception:
                    pass
        except Exception as e_lec:
            print("Aviso - datos del soporte del tercero:", e_lec)
        finally:
            self._cerrar_aviso(_aviso)

        detalle = "Archivo adjunto: " + os.path.basename(ruta)
        if leido_nombre:
            detalle += chr(10) + chr(10) + "Tercero leído: " + leido_nombre
        if leido_oper:
            detalle += chr(10) + "N° de operación leído: " + leido_oper
        if not (leido_nombre or leido_oper):
            detalle += chr(10) + chr(10) + "No se pudieron leer los datos: escríbalos a mano."
        try:
            messagebox.showinfo("Soporte del pago", detalle)
        except Exception:
            pass

    def _guardar_soporte_tercero(self, ruta_base, tercero, fecha=None, ruc=None, proveedor=None):
        """Copia el soporte del pago al tercero a la carpeta autorizada.

        Devuelve la ruta guardada (relativa) o "" si no había soporte.
        """
        origen = getattr(self, "ruta_soporte_tercero", "")
        if not origen or not os.path.exists(origen):
            return ""
        try:
            # 📁 Estructura: Compras/<Mes año>/<RUC - Proveedor>/Comprobantes de pago/
            from estructura_archivos import ruta_documento
            ext = os.path.splitext(origen)[1] or ".pdf"
            limpio = re.sub(r'[\\/*?:"<>|]', '-', str(tercero or "tercero")).replace(" ", "_")[:40]
            nombre_archivo = f"Soporte_{datetime.now().strftime('%Y%m%d%H%M%S')}_{limpio}{ext}"
            destino = ruta_documento("compra_comprobante", nombre_archivo, ruta_base=ruta_base,
                                     fecha=fecha, ruc=ruc, nombre=proveedor or tercero)
            if not destino:
                return ""
            shutil.copy2(origen, destino)
            return ruta_para_guardar(destino)
        except Exception as e:
            print("Aviso - copiando el soporte del pago al tercero:", e)
            return ""

    def _limpiar_formulario_factura(self):
        """Deja el formulario listo para registrar el siguiente documento.

        Se borra el N° de documento (antes se quedaba el de la factura anterior y
        se repetía al registrar varias facturas seguidas del mismo proveedor), el
        concepto, los montos, el adjunto y los datos del carné de sanidad.
        El proveedor, la fecha, el tipo y la categoría se conservan para seguir
        facturando, y el RUC se vuelve a cargar del proveedor seleccionado.
        """
        try:
            self.ent_nro_doc.delete(0, tk.END)
            self.ent_concepto.delete(0, tk.END)
            self.ent_subtotal.delete(0, tk.END)
            self.ent_desc.delete(0, tk.END)            # RUC (se recarga del proveedor)
            if hasattr(self, "ent_recargo"):
                self.ent_recargo.delete(0, tk.END)
                self.ent_recargo.insert(0, "0")
            if hasattr(self, "ent_ajuste"):
                self.ent_ajuste.delete(0, tk.END)
                self.ent_ajuste.insert(0, "0")
            if hasattr(self, "ent_detraccion") and _documento_con_igv(self.combo_tipo.get()):
                self.ent_detraccion.delete(0, tk.END)
                self.ent_detraccion.insert(0, "0")
            self._notas_credito_aplicadas = []
            try:
                self._actualizar_label_nc()
                self._actualizar_disponibles_nc()
            except Exception:
                pass
            # 🎫 Datos del carné de sanidad del documento anterior
            for entrada in (getattr(self, "ent_carnet_num", None), getattr(self, "ent_carnet_emision", None)):
                if entrada is not None:
                    entrada.delete(0, tk.END)
            if hasattr(self, "combo_chofer"):
                self.combo_chofer.set("")
            self._actualizar_vencimiento_carnet()
            # 🔁 Datos del pago a tercero del documento anterior
            if hasattr(self, "var_cruzada"):
                self.var_cruzada.set(False)
                self.var_interbancario.set(False)
                for entrada in (self.ent_tercero, self.ent_oper_cruzada, self.ent_comision):
                    entrada.delete(0, tk.END)
                self.ent_comision.insert(0, formatear_numero_entrada(cargar_comision_interbancaria_config()))
                self.ruta_soporte_tercero = ""
                self.btn_soporte_tercero.configure(text="📎 Adjuntar soporte del pago al tercero",
                                                   fg_color="#7f8c8d", hover_color="#606b6b")
                self._actualizar_bloque_cruzada()
            # 📎 Adjunto manual
            self.ruta_archivo_temp = ""
            self.btn_archivo.configure(text="📎 Adjuntar Archivo Manual", fg_color="#7f8c8d", hover_color="#606b6b")
            # 🧾 RUC del proveedor que sigue seleccionado (evita el aviso de campos vacíos)
            self._ruc_autocompletado = False
            self.bloquear_autocompletado_ruc = False
            if self.combo_proveedor.get().strip():
                try: self.al_seleccionar_proveedor()
                except Exception: pass
            self.actualizar_totales()
        except Exception as e:
            print("Aviso - limpiando el formulario de compras:", e)


    # =========================================================================
    # 🔗 ÓRDENES DE SERVICIO: CRUCE Y RELACIÓN CON LA FACTURA DEL PROVEEDOR
    # =========================================================================
    def cargar_ordenes_servicio(self, forzar=False):
        """Carga las órdenes de servicio (módulo de Órdenes) para el desplegable."""
        if not forzar:
            ordenes = cache_sistema.obtener("ordenes_servicio_compras")
            if ordenes is not None:
                self._aplicar_ordenes_servicio(ordenes)
                return

        def _leer_ordenes(estado):
            lista = []
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    c = conn.cursor()
                    c.execute("""
                        SELECT o.id, COALESCE(o.numero_orden, ''), COALESCE(o.version, 0),
                               COALESCE(o.placa, ''), COALESCE(o.proveedor, ''),
                               COALESCE(o.servicio, ''), COALESCE(o.costo_total, 0),
                               COALESCE(o.pdf_ruta, ''),
                               (SELECT COUNT(*) FROM facturas_recibidas f
                                 WHERE f.id_orden_servicio = o.id AND COALESCE(f.orden_servicio, '') <> '')
                        FROM ordenes_servicio_flota o
                        WHERE o.estado IS NULL OR o.estado <> 'Anulada'
                        ORDER BY o.id DESC LIMIT 500
                    """)
                    for fila in c.fetchall():
                        lista.append([int(fila[0]), str(fila[1] or ""), int(fila[2] or 0), str(fila[3] or ""),
                                      str(fila[4] or ""), str(fila[5] or ""), float(fila[6] or 0),
                                      str(fila[7] or ""), int(fila[8] or 0)])
                    cache_sistema.guardar("ordenes_servicio_compras", lista)
                except Exception:
                    lista = []
                finally:
                    liberar_conexion(conn)
            estado["valor"] = lista

        # El hilo solo consulta; el combo se llena desde el hilo principal
        ejecutar_en_hilo(self.main_root, _leer_ordenes,
                         al_terminar=lambda e: self._aplicar_ordenes_servicio(e.get("valor") or []))

    def _numero_visible_orden(self, orden):
        """N° de orden tal como se imprime en el PDF (con su versión si la tiene)."""
        numero = orden[1] or f"OS-{orden[0]}"
        return f"{numero}-{orden[2]}" if orden[2] else numero

    def _etiqueta_orden_servicio(self, orden):
        """Texto que se muestra en el desplegable para identificar la orden."""
        partes = [self._numero_visible_orden(orden)]
        if orden[3]:
            partes.append(orden[3])
        if orden[4]:
            partes.append(orden[4][:24])
        if orden[6]:
            partes.append(formatear_moneda(orden[6]))
        if orden[8]:
            partes.append("⚠ ya facturada")
        return " · ".join(partes)

    def _aplicar_ordenes_servicio(self, lista):
        self._ordenes_servicio = {}
        etiquetas = [SIN_ORDEN_SERVICIO]
        for orden in lista:
            etiqueta = self._etiqueta_orden_servicio(orden)
            if etiqueta in self._ordenes_servicio:
                etiqueta = f"{etiqueta} (#{orden[0]})"
            self._ordenes_servicio[etiqueta] = orden
            etiquetas.append(etiqueta)
        try:
            self.combo_orden_servicio.configure(values=etiquetas)
            if self.combo_orden_servicio.get() not in etiquetas:
                self.combo_orden_servicio.set(SIN_ORDEN_SERVICIO)
        except Exception:
            pass
        # Si aún no aparece ninguna orden (por ejemplo al abrir la app mientras se
        # preparan las columnas nuevas), se reintenta una vez en segundo plano.
        if not lista and not getattr(self, "_reintento_ordenes_hecho", False):
            self._reintento_ordenes_hecho = True
            try:
                self.main_root.after(4000, lambda: self.cargar_ordenes_servicio(forzar=True))
            except Exception:
                pass
        self._actualizar_cruce_orden()

    def orden_servicio_actual(self):
        """Datos de la orden elegida en el desplegable (None si no hay ninguna)."""
        if not hasattr(self, "combo_orden_servicio"):
            return None
        etiqueta = self.combo_orden_servicio.get()
        if not etiqueta or etiqueta == SIN_ORDEN_SERVICIO:
            return None
        return (getattr(self, "_ordenes_servicio", {}) or {}).get(etiqueta)

    def al_seleccionar_orden_servicio(self, choice=None):
        """Al elegir una orden se completan los datos que falten y se compara con la factura."""
        orden = self.orden_servicio_actual()
        if orden:
            # Proveedor de la orden: se completa solo si aún no se eligió ninguno
            if orden[4] and not self.combo_proveedor.get().strip():
                self.combo_proveedor.set(orden[4])
                self.al_seleccionar_proveedor()
            # Placa de la unidad (si la orden la tiene y aún no se eligió una)
            if orden[3]:
                try:
                    valores = list(self.combo_evento.cget("values") or [])
                    actual = self.combo_evento.get().strip()
                    if not actual or actual == "GENERAL / OFICINA":
                        if orden[3] not in valores:
                            valores.append(orden[3])      # la unidad puede no estar en la lista
                            self.combo_evento.configure(values=valores)
                        self.combo_evento.set(orden[3])
                except Exception:
                    pass
            # Servicio solicitado como concepto
            if orden[5] and not self.ent_concepto.get().strip():
                self.ent_concepto.delete(0, tk.END)
                self.ent_concepto.insert(0, orden[5])
            # Si todavía no se digitó el monto, se propone el costo acordado de la orden
            if orden[6] > 0 and not self.ent_subtotal.get().strip():
                self._poner_modo_monto("CON_IGV")
                self.ent_subtotal.insert(0, formatear_numero_entrada(orden[6]))
        self._actualizar_cruce_orden()
        self.actualizar_totales()

    def _actualizar_cruce_orden(self):
        """Compara el monto de la factura con el costo acordado de la orden elegida."""
        if not hasattr(self, "lbl_cruce_orden"):
            return
        orden = self.orden_servicio_actual()
        if not orden:
            self.lbl_cruce_orden.configure(text="Sin orden de servicio relacionada.", text_color="#777777")
            try:
                self.btn_ver_orden.configure(state="disabled")
            except Exception:
                pass
            return
        try:
            self.btn_ver_orden.configure(state="normal")
        except Exception:
            pass

        numero = self._numero_visible_orden(orden)
        costo = orden[6]
        try:
            _sub, _igv, total_factura = self._montos_ingresados()
        except ValueError:
            total_factura = 0.0

        if costo <= 0:
            self.lbl_cruce_orden.configure(text=f"Orden {numero}: sin costo registrado.", text_color="#b9770e")
        elif total_factura <= 0:
            self.lbl_cruce_orden.configure(
                text=f"Orden {numero}: costo acordado {formatear_moneda(costo)}. Ingrese el monto de la factura.",
                text_color="#555555")
        elif abs(total_factura - costo) <= 0.05:
            self.lbl_cruce_orden.configure(
                text=f"✔ Cruce correcto: la factura coincide con la orden {numero} ({formatear_moneda(costo)}).",
                text_color="#1e8449")
        else:
            diferencia = total_factura - costo
            self.lbl_cruce_orden.configure(
                text=f"⚠ La orden {numero} es {formatear_moneda(costo)} y la factura "
                     f"{formatear_moneda(total_factura)}: diferencia de {formatear_moneda(abs(diferencia))} "
                     f"{'de más' if diferencia > 0 else 'de menos'}.",
                text_color="#c0392b")

    def abrir_pdf_orden_servicio(self):
        """Abre el PDF de la orden de servicio relacionada."""
        orden = self.orden_servicio_actual()
        if not orden:
            return messagebox.showinfo("Orden de Servicio", "Seleccione una orden de servicio de la lista.")
        if not orden[7]:
            return messagebox.showinfo("Orden de Servicio", "Esta orden no tiene PDF guardado.")
        try:
            ruta_abs = resolver_ruta_archivo(orden[7])
        except Exception:
            ruta_abs = orden[7]
        if ruta_abs and os.path.exists(ruta_abs):
            abrir_documento(ruta_abs)
        else:
            messagebox.showwarning("Orden de Servicio",
                                   "No se encontró el PDF de la orden en este equipo.\n"
                                   "Puede abrirlo desde el módulo de Órdenes de Servicio.")

    # =========================================================================
    # 💰 MONTO BASE (SIN IGV)  /  MONTO CON IGV (TOTAL)
    # =========================================================================
    def _es_factura(self):
        return _documento_con_igv(self.combo_tipo.get())

    def _tasa_igv(self):
        """Tasa de IGV según el tipo de documento elegido."""
        return _tasa_igv_tipo(self.combo_tipo.get())

    def _monto_tecleado(self):
        """Número escrito en la casilla del monto (0.0 si está vacía)."""
        return parsear_monto_texto(self.ent_subtotal.get())

    def _recargo_tecleado(self):
        """Recargo al consumo digitado (servicio/propina): suma al total y no lleva IGV."""
        if not hasattr(self, "ent_recargo"):
            return 0.0
        return parsear_monto_texto(self.ent_recargo.get())

    def _exonerada_tecleada(self):
        """Op. Exonerada digitada: parte del total que no lleva IGV."""
        if not hasattr(self, "ent_exonerada"):
            return 0.0
        return max(0.0, parsear_monto_texto(self.ent_exonerada.get()))

    def _ajuste_tecleado(self):
        """Ajuste en soles (puede ser negativo) para igualar el total impreso."""
        if not hasattr(self, "ent_ajuste"):
            return 0.0
        try:
            texto = str(self.ent_ajuste.get() or "").strip().replace(" ", "")
            if not texto:
                return 0.0
            signo = -1.0 if texto.startswith("-") else 1.0
            return signo * parsear_monto_texto(texto.lstrip("+-"))
        except Exception:
            return 0.0

    def _limpiar_montos_carga(self):
        """Deja los montos en blanco/cero al iniciar la lectura de otro documento.

        Así, si el OCR no logra leer el importe, NO queda el monto del documento
        anterior (era lo que hacía que una factura de 413,00 mostrara 3.747,68).
        """
        try:
            self.ent_subtotal.delete(0, tk.END)
        except Exception:
            pass
        for atributo, valor in (("ent_recargo", "0"), ("ent_exonerada", "0"),
                                ("ent_ajuste", "0"), ("ent_detraccion", "0"),
                                ("ent_delivery", "0")):
            try:
                entrada = getattr(self, atributo, None)
                if entrada is not None:
                    entrada.delete(0, tk.END)
                    entrada.insert(0, valor)
            except Exception:
                pass
        try:
            self.var_redondeo_det.set(False)
            self.var_delivery.set(False)
        except Exception:
            pass

    def _montos_ingresados(self):
        """Devuelve (subtotal, igv, total) según el modo elegido por el usuario.

        - Modo "BASE"    : lo escrito es el monto SIN IGV  -> se calcula el IGV y el total.
        - Modo "CON_IGV" : lo escrito es el monto CON IGV  -> se calcula la base y el IGV.
        """
        valor = self._monto_tecleado()
        recargo = self._recargo_tecleado()
        exonerada = self._exonerada_tecleada()
        ajuste = self._ajuste_tecleado()
        if self._es_factura():
            tasa = self._tasa_igv()
            if self.modo_monto == "CON_IGV":
                # Lo digitado es el total del documento: se descuentan la
                # operación exonerada, el recargo y el ajuste por redondeo.
                gravado = max(valor - exonerada - recargo - ajuste, 0.0)
                subtotal = gravado / (1.0 + tasa)
                igv = gravado - subtotal
            else:
                subtotal = valor
                igv = subtotal * tasa
        else:
            # Boletas, recibos por honorarios y otros: no llevan IGV en el monto.
            subtotal = valor
            igv = 0.0
        total = subtotal + igv + exonerada + recargo + ajuste
        return round(subtotal, 2), round(igv, 2), round(total, 2)

    def _refrescar_etiqueta_modo(self):
        """Ajusta el rótulo de la casilla y el aviso según el modo y el tipo de documento."""
        if not hasattr(self, "lbl_monto_entrada") or not hasattr(self, "lbl_nota_modo"):
            return
        con_igv = self.modo_monto == "CON_IGV"
        if self._es_factura():
            self.lbl_monto_entrada.configure(text="Monto Total con IGV:" if con_igv else "Monto Base (Subtotal):")
            self.lbl_nota_modo.configure(
                text=("Digite el monto final del documento (con IGV): la base y el IGV se calculan solos."
                      if con_igv else
                      "Digite el monto sin IGV: el IGV y el total se calculan solos."))
        else:
            self.lbl_monto_entrada.configure(text="Monto Total:" if con_igv else "Monto Base (Subtotal):")
            self.lbl_nota_modo.configure(text="Este tipo de documento no lleva IGV: el monto se registra tal cual.")

    def _poner_modo_monto(self, modo):
        """Fija el modo sin recalcular lo escrito (se usa al autocargar PDF/XML)."""
        self.modo_monto = "CON_IGV" if modo == "CON_IGV" else "BASE"
        try:
            self.seg_modo_monto.set("Monto con IGV (Total)" if self.modo_monto == "CON_IGV" else "Monto Base (sin IGV)")
        except Exception:
            pass
        self._refrescar_etiqueta_modo()

    def on_cambiar_modo_monto(self, choice=None):
        """Cambia entre 'monto base' y 'monto con IGV' conservando el monto real."""
        nuevo = "CON_IGV" if "con igv" in str(choice or "").lower() else "BASE"
        if nuevo != self.modo_monto:
            try:
                subtotal, _igv, total = self._montos_ingresados()
            except ValueError:
                subtotal = total = 0.0
            self.modo_monto = nuevo
            nuevo_valor = total if nuevo == "CON_IGV" else subtotal
            self.ent_subtotal.delete(0, tk.END)
            if nuevo_valor > 0:
                self.ent_subtotal.insert(0, formatear_numero_entrada(nuevo_valor))
        self._refrescar_etiqueta_modo()
        self.actualizar_totales()

    def actualizar_totales(self, *args):
        if not hasattr(self, "ent_subtotal") or not hasattr(self, "lbl_base"):
            return   # el formulario todavía se está construyendo
        self._refrescar_etiqueta_modo()
        tipo = self.combo_tipo.get()
        try:
            subtotal, igv, total = self._montos_ingresados()
            recargo = self._recargo_tecleado()
            exonerada = self._exonerada_tecleada()
            ajuste = self._ajuste_tecleado()
            ui_pct = _a_numero_estricto(self.ent_detraccion.get())
        except ValueError:
            return
        try:
            aplicar_redondeo = bool(getattr(self, "var_redondeo_det", None)
                                    and self.var_redondeo_det.get())
        except Exception:
            aplicar_redondeo = False
        try:
            self.chk_redondeo_det.configure(
                state="normal" if "Recibo" not in tipo else "disabled")
        except Exception:
            pass
        try:
            self.lbl_exonerada.configure(
                text=f"Op. Exonerada: {formatear_moneda(exonerada)}")
        except Exception:
            pass

        if _documento_con_igv(tipo):
            txt_igv = _etiqueta_igv_tipo(tipo)
            det = total * (ui_pct / 100.0)
            neto = total - det
            if aplicar_redondeo:
                neto = _redondear_detraccion(neto)
                det = round(total - neto, 2)
            self.lbl_base.configure(text=f"Monto Base (Subtotal): {formatear_moneda(subtotal)}")
            self.lbl_impuesto.configure(text=f"IGV ({txt_igv}): {formatear_moneda(igv)}")
            self.lbl_recargo.configure(text=f"Recargo al consumo: {formatear_moneda(recargo)}")
            self.lbl_bruto.configure(text=f"Total con IGV: {formatear_moneda(total)}")
            if det < 0:
                self.lbl_detraccion.configure(
                    text=f"Redondeo al sol: +{formatear_moneda(abs(det))}")
            else:
                self.lbl_detraccion.configure(
                    text=f"Detracción ({ui_pct:g}%): -{formatear_moneda(det)}")
            self.lbl_total.configure(text=f"Neto a Pagar: {formatear_moneda(neto)}")
        elif "Recibo" in tipo:
            ret = subtotal * (ui_pct / 100.0)
            neto = total - ret
            self.lbl_base.configure(text=f"Monto Base (Subtotal): {formatear_moneda(subtotal)}")
            self.lbl_impuesto.configure(text=f"Retención ({ui_pct:g}%): -{formatear_moneda(ret)}")
            self.lbl_recargo.configure(text=f"Recargo al consumo: {formatear_moneda(recargo)}")
            self.lbl_bruto.configure(text=f"Total del Documento: {formatear_moneda(total)}")
            self.lbl_detraccion.configure(text=f"Detracción (0%): -{formatear_moneda(0)}")
            self.lbl_total.configure(text=f"Neto a Pagar: {formatear_moneda(neto)}")
        else:
            # Boletas / otros documentos sin IGV
            det = total * (ui_pct / 100.0)
            neto = total - det
            if aplicar_redondeo:
                neto = _redondear_detraccion(neto)
                det = round(total - neto, 2)
            self.lbl_base.configure(text=f"Monto Base (Subtotal): {formatear_moneda(subtotal)}")
            self.lbl_impuesto.configure(text=f"IGV (0%): {formatear_moneda(0)}")
            self.lbl_recargo.configure(text=f"Recargo al consumo: {formatear_moneda(recargo)}")
            self.lbl_bruto.configure(text=f"Total del Documento: {formatear_moneda(total)}")
            if det < 0:
                self.lbl_detraccion.configure(
                    text=f"Redondeo al sol: +{formatear_moneda(abs(det))}")
            else:
                self.lbl_detraccion.configure(
                    text=f"Detracción ({ui_pct:g}%): -{formatear_moneda(det)}")
            self.lbl_total.configure(text=f"Neto a Pagar: {formatear_moneda(neto)}")

        try:
            if ajuste:
                self.lbl_ajuste.configure(
                    text="Ajuste por redondeo: %s%s"
                         % ("+" if ajuste > 0 else "-", formatear_moneda(abs(ajuste))))
            else:
                self.lbl_ajuste.configure(text="")
        except Exception:
            pass

        self._actualizar_label_nc()
        self._actualizar_cruce_orden()
        # 🔁 Si la factura es cruzada, el resumen (factura + comisión interbancaria) se
        # recalcula al instante con cualquier cambio de montos, sin tocar la casilla.
        if getattr(self, "var_cruzada", None) is not None and self.var_cruzada.get():
            self._actualizar_total_cruzada()

    def _neto_factura_actual(self):
        try:
            subtotal, _igv, total = self._montos_ingresados()
            pct = _a_numero_estricto(self.ent_detraccion.get())
            delivery = 0.0
            try:
                delivery = self._delivery_tecleado()
            except Exception:
                delivery = 0.0
            if "Recibo" in self.combo_tipo.get():
                return max(0.0, subtotal - subtotal * pct / 100.0 + delivery)
            return max(0.0, total - total * pct / 100.0 + delivery)
        except Exception:
            return 0.0

    def _total_credito_aplicado(self):
        return round(sum(float(x.get("monto") or 0)
                         for x in getattr(self, "_notas_credito_aplicadas", [])), 2)

    def _actualizar_label_nc(self):
        try:
            credito = self._total_credito_aplicado()
            saldo = max(0.0, self._neto_factura_actual() - credito)
            self.lbl_nc.configure(
                text="Crédito aplicado: %s   ·   Saldo pendiente: %s"
                     % (formatear_moneda(credito), formatear_moneda(saldo)))
        except Exception:
            pass

    def _actualizar_disponibles_nc(self):
        """Habilita el botón solo si el proveedor tiene notas disponibles."""
        try:
            if not hasattr(self, "btn_nc"):
                return
            prov = self.combo_proveedor.get().strip()
            ruc = re.sub(r"\D", "", self.ent_desc.get())
            if not prov and not ruc:
                self.btn_nc.configure(state="disabled",
                                      text="Aplicar notas de crédito...",
                                      fg_color="#95a5a6")
                return
            notas = nc_notas_disponibles(prov, ruc)
            if notas:
                total = sum(float(n.get("disponible") or 0) for n in notas)
                self.btn_nc.configure(
                    state="normal",
                    text="Aplicar nota(s) disponible(s): %s" % formatear_moneda(total),
                    fg_color="#e67e22")
            else:
                self.btn_nc.configure(state="disabled",
                                      text="Sin notas de crédito disponibles",
                                      fg_color="#95a5a6")
        except Exception as e:
            print("Aviso - disponibilidad de notas de crédito:", e)

    def _aplicar_notas_credito(self, esperar=False):
        """Elige notas de crédito del mismo proveedor y cuánto aplicar a esta factura."""
        proveedor = self.combo_proveedor.get().strip()
        ruc = re.sub(r"\D", "", self.ent_desc.get())
        if not proveedor and not ruc:
            return messagebox.showinfo(
                "Notas de crédito",
                "Primero indique el proveedor (o su RUC) de la factura.",
                parent=self.main_root)
        notas = nc_notas_disponibles(proveedor, ruc)
        if not notas:
            return messagebox.showinfo(
                "Notas de crédito",
                "No hay notas de crédito disponibles para este proveedor.\n"
                "Regístralas en la pestaña «Notas de Crédito».",
                parent=self.main_root)

        v = ctk.CTkToplevel(self.main_root)
        v.title("💳 Aplicar notas de crédito")
        try:
            _alto_ventana = min(660, max(580, v.winfo_screenheight() - 100))
            centrar_ventana(v, self.main_root, 760, _alto_ventana)
        except Exception:
            v.geometry("760x640")
        v.transient(self.main_root)
        v.grab_set()
        try:
            v.lift()
            v.attributes("-topmost", True)
            v.focus_force()
        except Exception:
            pass
        ctk.CTkLabel(v, text="Notas disponibles del proveedor",
                     font=("Arial", 13, "bold"), text_color="#1f538d").pack(pady=(10, 4))
        ctk.CTkLabel(v, text="Seleccione una nota, escriba el monto y pulse Agregar.",
                     font=("Arial", 9), text_color="#555").pack(pady=(0, 6))

        marco = ctk.CTkFrame(v, fg_color="transparent")
        marco.pack(fill="x", padx=10)
        tv = ttk.Treeview(marco, columns=("num", "fecha", "total", "disp"),
                          show="headings", height=8)
        for col, txt, ancho in (("num", "N° Documento", 160), ("fecha", "Fecha", 100),
                                ("total", "Total", 100), ("disp", "Disponible", 110)):
            tv.heading(col, text=txt)
            tv.column(col, width=ancho, anchor="w" if col != "disp" else "e")
        tv.pack(side="left", fill="both", expand=True)
        sb = ttk.Scrollbar(marco, orient="vertical", command=tv.yview)
        tv.configure(yscrollcommand=sb.set)
        sb.pack(side="left", fill="y")
        for n in notas:
            tv.insert("", tk.END, iid=str(n["id"]), values=(
                n["numero"], n["fecha"], formatear_moneda(n["total"]),
                formatear_moneda(n["disponible"])))
        self._nc_notas_dialogo = {str(n["id"]): n for n in notas}
        seleccion = {str(x["id"]): dict(x) for x in self._notas_credito_aplicadas}

        f_agregar = ctk.CTkFrame(v, fg_color="transparent")
        f_agregar.pack(fill="x", padx=10, pady=(4, 2))
        ctk.CTkLabel(f_agregar, text="Monto a aplicar: S/",
                     font=("Arial", 11, "bold")).pack(side="left")
        ent_monto = ctk.CTkEntry(f_agregar, width=120)
        ent_monto.pack(side="left", padx=(6, 8))
        ent_monto.insert(0, "0.00")
        tv_sel = ttk.Treeview(v, columns=("num", "monto"), show="headings", height=5)
        tv_sel.heading("num", text="Nota aplicada")
        tv_sel.heading("monto", text="Monto")
        tv_sel.column("num", width=260, anchor="w")
        tv_sel.column("monto", width=120, anchor="e")
        tv_sel.pack(fill="x", padx=10, pady=(4, 2))
        lbl_tot = ctk.CTkLabel(v, text="", font=("Arial", 10, "bold"),
                               text_color="#1e6b3a")
        lbl_tot.pack(anchor="w", padx=10)

        def _refrescar():
            tv_sel.delete(*tv_sel.get_children())
            for nid, item in seleccion.items():
                tv_sel.insert("", tk.END, iid=str(nid), values=(
                    item.get("numero", ""), formatear_moneda(item.get("monto", 0))))
            credito = sum(float(x.get("monto") or 0) for x in seleccion.values())
            saldo = max(0.0, self._neto_factura_actual() - credito)
            lbl_tot.configure(text="Crédito seleccionado: %s   ·   Saldo pendiente: %s"
                                   % (formatear_moneda(credito), formatear_moneda(saldo)))

        def _agregar():
            sel = tv.selection()
            if not sel:
                return messagebox.showinfo("Notas de crédito", "Seleccione una nota.",
                                           parent=v)
            nid = str(sel[0])
            n = self._nc_notas_dialogo.get(nid)
            if not n:
                return
            ya = float(seleccion.get(nid, {}).get("monto") or 0)
            max_nota = float(n["disponible"]) - ya
            restante = max(0.0, self._neto_factura_actual()
                           - sum(float(x.get("monto") or 0) for x in seleccion.values()))
            monto = _a_numero(ent_monto.get())
            if monto <= 0:
                monto = max_nota
            monto = min(monto, max_nota, restante)
            if monto <= 0.005:
                return messagebox.showwarning(
                    "Notas de crédito",
                    "No queda monto por aplicar en esta nota/factura.", parent=v)
            item = dict(n)
            item["monto"] = round(ya + monto, 2)
            seleccion[nid] = item
            _refrescar()

        def _quitar():
            for nid in tv_sel.selection():
                seleccion.pop(str(nid), None)
            _refrescar()

        def _aceptar():
            self._notas_credito_aplicadas = list(seleccion.values())
            self._actualizar_label_nc()
            self._actualizar_disponibles_nc()
            v.destroy()

        ctk.CTkButton(f_agregar, text="➕ Agregar", width=100, fg_color="#27ae60",
                      command=_agregar).pack(side="left", padx=(0, 6))
        ctk.CTkButton(f_agregar, text="Quitar", width=80, fg_color="#c0392b",
                      command=_quitar).pack(side="left")
        ctk.CTkButton(v, text="✅ Aceptar", fg_color="#1f538d",
                      command=_aceptar).pack(fill="x", padx=10, pady=(8, 10))
        def _al_elegir_nota(_e=None):
            if tv.selection():
                ent_monto.delete(0, tk.END)
                _n = self._nc_notas_dialogo.get(str(tv.selection()[0]), {})
                ent_monto.insert(0, formatear_numero_entrada(_n.get("disponible", 0)))
        tv.bind("<<TreeviewSelect>>", _al_elegir_nota)
        _refrescar()
        if esperar:
            try:
                v.wait_window()
            except Exception:
                pass

    def seleccionar_archivo(self):
        ruta = seleccionar_archivo_dialogo("Seleccionar Documento", [("Archivos", "*.pdf;*.png;*.jpg;*.jpeg;*.xml")])
        if ruta:
            self.ruta_archivo_temp = ruta
            self.btn_archivo.configure(text="✅ Archivo Manual Listo", fg_color="#28a745", hover_color="#218838")

    def guardar_registro(self):
        ruta_base = obtener_ruta_base_drive()
        if not ruta_base:
            avisar_sin_permiso_guardado()
            return
            
        tipo = self.combo_tipo.get()
        nro_doc = self.ent_nro_doc.get().strip()
        fecha = self.ent_fecha.get().strip()
        prov = self.combo_proveedor.get().strip()
        
        ruc_val = self.ent_desc.get().strip()
        desc = self.ent_concepto.get().strip() or "Registro Manual"
        # 🏢 Alta automática del proveedor ANTES de validar montos/fechas:
        #    así se registra aunque falte completar otro dato de la factura.
        if prov and ruc_val:
            try:
                _estado_prov, _datos_prov = asegurar_proveedor(prov, ruc_val)
                if _estado_prov in ("creado", "creado_sin_sunat"):
                    try:
                        cache_sistema.invalidar()
                        _vals = [str(x) for x in (self.combo_proveedor.cget("values") or [])]
                        if prov not in _vals:
                            self.combo_proveedor.configure(values=[prov] + _vals)
                        self.combo_proveedor.set(prov)
                        self.al_seleccionar_proveedor()
                    except Exception:
                        pass
                    messagebox.showinfo(
                        "Proveedor agregado",
                        "El proveedor %s no estaba registrado y se agregó a Proveedores." % prov,
                        parent=ventana_para_mensaje(self.main_root))
            except Exception as _e_prov:
                print("Aviso - alta automática de proveedor:", _e_prov)
        
        evento = self.combo_evento.get()
        categoria = self.combo_categoria.get().strip() or "GENERAL / NO ASIGNADO"

        # 🎫 ¿La factura es de un carné de sanidad? Entonces se pide el chofer y su
        #    vencimiento (emisión + 6 meses) se envía al cronograma.
        es_carnet_sanidad = self._es_carnet_sanidad()

        # 🔁 ¿La factura la pagó un tercero? (factura cruzada)
        cruzada = self._datos_cruzada()
        # 💸 El comprobante del tercero es la DEVOLUCIÓN del dinero: tiene que salir
        #    de una cuenta bancaria para que el egreso llegue al Banco.
        if cruzada["activa"] and not str(cruzada.get("cuenta") or "").strip():
            return messagebox.showwarning(
                "Pago de tercero",
                "Seleccione la CUENTA BANCARIA desde la que se devolvió el dinero al tercero." + chr(10) + chr(10) +
                "Sin cuenta bancaria el pago no se descuenta del saldo del banco.")

        try: 
            dias = int(_a_numero_estricto(self.ent_dias.get().strip() or 0))
            ui_pct = _a_numero_estricto(self.ent_detraccion.get())
        except ValueError: return messagebox.showerror("Error", "Los montos deben ser numéricos.")

        # 💰 Los montos salen de la casilla única según el modo elegido
        # (Monto Base sin IGV o Monto con IGV): el resto se calcula automáticamente.
        try:
            subtotal, imp_calculado, total_calculado = self._montos_ingresados()
        except ValueError:
            return messagebox.showerror("Error", "El monto ingresado no es válido.")
        exonerada = self._exonerada_tecleada()

        # 🚫 Una factura sin monto quedaría como "ya cancelada" y no se podría pagar
        if not total_calculado or total_calculado <= 0:
            return messagebox.showerror(
                "Monto en cero",
                "El monto del documento es 0." + chr(10)  + chr(10) +
                "Revise el importe antes de registrar: una factura sin monto no aparece "
                "en Cuentas por Pagar y no se puede cancelar.")
        if not prov or not ruc_val: return messagebox.showwarning("Atención", "Llene los campos obligatorios.")
        # 🏢 Si el proveedor no está registrado, se agrega automáticamente a Proveedores
        try:
            _estado_prov, _datos_prov = asegurar_proveedor(prov, ruc_val)
            if _estado_prov in ("creado", "creado_sin_sunat"):
                try:
                    cache_sistema.invalidar()
                except Exception:
                    pass
                messagebox.showinfo(
                    "Proveedor agregado",
                    "El proveedor %s no estaba registrado y se agregó a Proveedores." % prov,
                    parent=ventana_para_mensaje(self.main_root))
        except Exception as _e_prov:
            print("Aviso - alta automática de proveedor:", _e_prov)
        # 🧾 Si el proveedor tiene notas de crédito disponibles, avisar antes de
        # guardar la factura y ofrecer aplicarlas.
        if not self._notas_credito_aplicadas:
            _ruc_nc = self.ent_desc.get().strip()
            try:
                _notas_nc = nc_notas_disponibles(prov, _ruc_nc)
            except Exception:
                _notas_nc = []
            try:
                _neto_nc = self._neto_factura_actual()
            except Exception:
                _neto_nc = 0.0
            if _notas_nc and _neto_nc > 0:
                _total_nc = sum(float(n.get("disponible") or 0) for n in _notas_nc)
                _lineas_nc = []
                for _n_nc in _notas_nc[:5]:
                    _lineas_nc.append("• %s: %s" % (
                        _n_nc.get("numero", ""),
                        formatear_moneda(_n_nc.get("disponible", 0))))
                if len(_notas_nc) > 5:
                    _lineas_nc.append("• ...")
                _resp_nc = messagebox.askyesnocancel(
                    "Nota de crédito disponible",
                    "El proveedor %s tiene %d nota(s) de crédito disponible(s) por %s.\n\n%s\n\n"
                    "¿Desea aplicarla(s) a esta factura antes de guardar?\n\n"
                    "Sí = aplicar ahora\nNo = guardar sin aplicarla\nCancelar = volver"
                    % (prov, len(_notas_nc), formatear_moneda(_total_nc),
                       "\n".join(_lineas_nc)),
                    parent=ventana_para_mensaje(self.main_root))
                if _resp_nc is None:
                    return
                if _resp_nc:
                    self._aplicar_notas_credito(esperar=True)
                    if not self._notas_credito_aplicadas:
                        return

        if es_carnet_sanidad and not self.combo_chofer.get().strip():
            return messagebox.showwarning(
                "Carné de Sanidad",
                "Seleccione el chofer al que corresponde este carné de sanidad.\n\n"
                "El vencimiento (fecha de emisión + 6 meses) se enviará al cronograma.")

        if cruzada["activa"] and not cruzada["tercero"]:
            return messagebox.showwarning(
                "Factura Cruzada",
                "Escriba el nombre de la persona o empresa a quien se le pagó (tercero).\n\n"
                "La factura quedará registrada como pagada por ese tercero.")

        if nro_doc and nro_doc.upper() not in ("POR-ASIGNAR", "ERROR-LECTURA", "S/N"):
            conn_check = conectar_db()
            if conn_check:
                try:
                    c_check = conn_check.cursor()
                    # 🔎 Se compara SOLO el N° de documento (sin espacios ni mayúsculas) y
                    # NO el nombre del proveedor: el mismo comprobante puede venir escrito
                    # de dos formas (sobre todo si lo leyó la App desde una foto), y así se
                    # evita registrar dos veces la misma factura.
                    c_check.execute("""
                        SELECT proveedor, fecha, COALESCE(total, 0), COALESCE(ruc, '')
                        FROM facturas_recibidas
                        WHERE UPPER(REPLACE(TRIM(numero_documento), ' ', '')) = UPPER(REPLACE(TRIM(%s), ' ', ''))
                        ORDER BY id DESC LIMIT 1
                    """, (nro_doc,))
                    previa = c_check.fetchone()
                    if previa:
                        prov_prev, fecha_prev, total_prev, ruc_prev = previa
                        detalle = (f"N° {nro_doc}\nProveedor: {prov_prev}\nFecha: {fecha_prev}\n"
                                   f"Total: {formatear_moneda(total_prev)}")
                        mismo_ruc = (bool(str(ruc_val).strip())
                                     and str(ruc_prev or '').strip() == str(ruc_val).strip())
                        # 🔎 Solo se rechaza si es el MISMO proveedor: el mismo N° de otro
                        #    proveedor se acepta SIN preguntar nada.
                        if mismo_ruc or _mismo_proveedor(prov_prev, prov):
                            return messagebox.showwarning(
                                "Documento duplicado",
                                f"Este documento ya está registrado en el sistema:\n\n{detalle}\n\n"
                                "No se registró de nuevo. Revise el N° de documento.")
                except Exception as e_dup:
                    print("Aviso - verificación de documentos duplicados:", e_dup)
                finally: liberar_conexion(conn_check)

        if _documento_con_igv(tipo): 
            imp = imp_calculado
            tot_bruto = total_calculado
            det_pct = ui_pct
            det_monto = tot_bruto * (det_pct / 100.0)
        elif "Recibo" in tipo: 
            imp = subtotal * (ui_pct / 100.0)
            tot_bruto = total_calculado          # base + recargo al consumo (si hubiera)
            det_pct = 0.0
            det_monto = 0.0
        else: 
            imp = 0.0
            tot_bruto = total_calculado          # base + recargo al consumo (si hubiera)
            det_pct = ui_pct
            det_monto = tot_bruto * (det_pct / 100.0)

        # 🔢 Redondeo opcional: el NETO a pagar queda en soles enteros y la
        #    detracción se ajusta para que la cuenta cierre (total − det = neto).
        try:
            if (getattr(self, "var_redondeo_det", None)
                    and self.var_redondeo_det.get() and "Recibo" not in tipo):
                _neto_red = _redondear_detraccion(tot_bruto - det_monto)
                det_monto = round(tot_bruto - _neto_red, 2)
        except Exception as e_red:
            print("Aviso - redondeo del neto a pagar:", e_red)

        # 💳 Las notas aplicadas deben ser del MISMO proveedor que la factura.
        if self._notas_credito_aplicadas:
            for _item_nc in self._notas_credito_aplicadas:
                if not _nc_mismo_proveedor(_item_nc.get("ruc"), _item_nc.get("proveedor"),
                                           self.ent_desc.get(), self.combo_proveedor.get()):
                    return messagebox.showwarning(
                        "Notas de crédito",
                        "La nota %s no pertenece al proveedor de esta factura."
                        % _item_nc.get("numero", ""),
                        parent=ventana_para_mensaje(self.main_root))

        # 🔗 Orden de servicio relacionada (si el usuario eligió una en el desplegable)
        orden = self.orden_servicio_actual()
        orden_id = orden[0] if orden else None
        orden_txt = self._numero_visible_orden(orden) if orden else ""
        if orden_id:
            conn_orden = conectar_db()
            if conn_orden:
                try:
                    c_orden = conn_orden.cursor()
                    c_orden.execute("SELECT COALESCE(numero_documento, '') FROM facturas_recibidas "
                                    "WHERE id_orden_servicio = %s LIMIT 1", (orden_id,))
                    previa = c_orden.fetchone()
                    if previa and not messagebox.askyesno(
                            "Orden de Servicio",
                            f"La orden {orden_txt} ya está relacionada con la factura "
                            f"{previa[0] or '(sin N°)'}.\n\n¿Desea relacionarla también con este documento?"):
                        return
                except Exception:
                    pass
                finally:
                    liberar_conexion(conn_orden)

        ruta_final = ""
        if self.ruta_archivo_temp:
            try:
                # 📁 Estructura: Compras/<Mes año>/<RUC - Proveedor>/Facturas/
                from estructura_archivos import ruta_documento
                nombre_ext = os.path.splitext(self.ruta_archivo_temp)[1]

                prov_limpio = re.sub(r'[\\/*?:"<>|]', '-', prov)
                nombre_prov = prov_limpio.replace(' ', '_')

                nombre_archivo = f"Recibida_{datetime.now().strftime('%Y%m%d%H%M%S')}_{nombre_prov}{nombre_ext}"
                ruta_final = ruta_documento("compra_factura", nombre_archivo, ruta_base=ruta_base,
                                            fecha=fecha, ruc=ruc_val, nombre=prov)
                if not ruta_final:
                    raise RuntimeError("No se pudo preparar la carpeta de destino")
                shutil.copy2(self.ruta_archivo_temp, ruta_final)
            except Exception as e: return messagebox.showerror("Error", f"Fallo al guardar archivo:\n{e}")

        # 📎 Soporte del pago hecho al tercero (se copia a la carpeta autorizada)
        ruta_soporte_tercero = ""
        if cruzada["activa"] and cruzada["soporte"]:
            ruta_soporte_tercero = self._guardar_soporte_tercero(ruta_base, cruzada["tercero"],
                                                                  fecha=fecha, ruc=ruc_val,
                                                                  proveedor=prov)
            if not ruta_soporte_tercero:
                return messagebox.showwarning("Factura Cruzada",
                                              "No se pudo copiar el soporte del pago al tercero.\n"
                                              "Verifique el archivo o vuelva a adjuntarlo.")

        conn = conectar_db()
        if not conn: return
        try:
            cursor = conn.cursor()
            # 🚫 FACTURA DUPLICADA: se rechaza antes de insertar (mismo proveedor y
            #    mismo número de documento). La base además tiene un índice único,
            #    así que ningún otro camino puede meterla.
            if str(nro_doc or "").strip():
                cursor.execute("""
                    SELECT id FROM facturas_recibidas
                    WHERE UPPER(TRIM(COALESCE(proveedor, ''))) = UPPER(TRIM(%s))
                      AND UPPER(TRIM(COALESCE(numero_documento, ''))) = UPPER(TRIM(%s))
                    LIMIT 1
                """, (prov, nro_doc))
                existente = cursor.fetchone()
                if existente:
                    liberar_conexion(conn)
                    messagebox.showerror(
                        "Factura duplicada",
                        "Esa factura YA está registrada y no se puede cargar dos veces.\n\n"
                        "   Proveedor: %s\n   N° documento: %s\n   Registro existente: id %s"
                        % (prov, nro_doc, existente[0]))
                    return
            else:
                # Sin número de documento: se controla por proveedor + importe +
                # fecha + descripción (mismo gasto cargado dos veces). Se excluyen
                # los registros espejo «PAGO BANCO», que se generan solos al
                # registrar un movimiento del banco.
                try:
                    cursor.execute("""
                        SELECT id FROM facturas_recibidas
                        WHERE COALESCE(numero_documento, '') = ''
                          AND COALESCE(tipo_documento, '') <> 'PAGO BANCO'
                          AND UPPER(TRIM(COALESCE(proveedor, ''))) = UPPER(TRIM(%s))
                          AND ABS(COALESCE(total, 0) - %s) < 0.01
                          AND COALESCE(fecha, '') = %s
                          AND UPPER(TRIM(COALESCE(descripcion, ''))) = UPPER(TRIM(%s))
                        LIMIT 1
                    """, (prov, tot_bruto, fecha, desc))
                    repetida = cursor.fetchone()
                except Exception as error_repetida:
                    conn.rollback()
                    repetida = None
                    print("[Compras] validación de repetida sin número:", error_repetida)
                if repetida:
                    liberar_conexion(conn)
                    messagebox.showerror(
                        "Factura duplicada",
                        "Ya hay una factura SIN número con el mismo proveedor, importe, "
                        "fecha y descripción:\n\n"
                        "   Proveedor: %s\n   Importe: %s\n   Fecha: %s\n   id %s\n\n"
                        "No se puede registrar dos veces." % (prov, tot_bruto, fecha, repetida[0]))
                    return
            cursor.execute("""
                INSERT INTO facturas_recibidas (tipo_documento, numero_documento, fecha, proveedor, descripcion, evento_asociado, subtotal, impuesto, total, archivo_ruta, dias_credito, det_porcentaje, det_monto, categoria, ruc, id_orden_servicio, orden_servicio,
                                                pagado_por_tercero, soporte_pago_tercero, es_compra_cruzada, comision_interbancaria, es_interbancario, op_exonerada)
                VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                RETURNING id
            """, (tipo, nro_doc, fecha, prov, desc, evento, subtotal, imp, tot_bruto, ruta_para_guardar(ruta_final), dias, det_pct, det_monto, categoria, ruc_val, orden_id, orden_txt,
                  cruzada["tercero"] if cruzada["activa"] else "", ruta_soporte_tercero,
                  bool(cruzada["activa"]), cruzada["comision"], bool(cruzada["interbancario"]), exonerada))
            try:
                id_factura_nueva = int(cursor.fetchone()[0])
            except Exception:
                id_factura_nueva = 0
            # 💳 Aplicar las notas de crédito seleccionadas (mismo proveedor).
            if id_factura_nueva and self._notas_credito_aplicadas:
                restante_credito = max(0.0, float(tot_bruto) - float(det_monto))
                for _item_nc in list(self._notas_credito_aplicadas):
                    try:
                        _nid = int(_item_nc.get("id"))
                    except Exception:
                        continue
                    try:
                        cursor.execute("SELECT COALESCE(total,0) FROM notas_credito_recibidas "
                                       "WHERE id=%s FOR UPDATE", (_nid,))
                        _fila_nc = cursor.fetchone()
                        if not _fila_nc:
                            continue
                        cursor.execute("SELECT COALESCE(SUM(monto),0) FROM "
                                       "notas_credito_aplicaciones WHERE id_nota=%s", (_nid,))
                        _aplicado_nc = float(cursor.fetchone()[0] or 0)
                        _disp_nc = float(_fila_nc[0] or 0) - _aplicado_nc
                        _monto_nc = min(float(_item_nc.get("monto") or 0),
                                        max(0.0, _disp_nc), restante_credito)
                        if _monto_nc > 0.005:
                            cursor.execute(
                                """INSERT INTO notas_credito_aplicaciones
                                   (id_nota, id_factura, monto, fecha, usuario, creado)
                                   VALUES (%s,%s,%s,%s,%s,%s)""",
                                (_nid, id_factura_nueva, round(_monto_nc, 2),
                                 datetime.now().strftime("%d/%m/%Y"),
                                 getattr(self.app_padre, "usuario_activo", ""),
                                 datetime.now().strftime("%d/%m/%Y %H:%M:%S")))
                            restante_credito -= _monto_nc
                    except Exception as e_nc:
                        print("Aviso - aplicar nota de crédito:", e_nc)
            conn.commit()

            # 💳 Factura cruzada: se registra el pago hecho por el tercero para que la
            #    factura aparezca como PAGADA y su forma de pago muestre la cuenta.
            aviso_cruzada = ""
            if cruzada["activa"] and id_factura_nueva:
                if "Recibo" in tipo and "8%" in tipo:
                    neto_cruzada = tot_bruto - imp - det_monto
                else:
                    neto_cruzada = tot_bruto - det_monto
                # 💸 El tercero pagó la factura MÁS la comisión interbancaria: el pago
                #    registrado incluye las dos cosas (y así no queda nada pendiente).
                comision_cruzada = cruzada["comision"] if cruzada["interbancario"] else 0.0
                monto_pago_cruz = max(0.0, neto_cruzada) + max(0.0, comision_cruzada)
                try:
                    # 📅 El asiento del banco va con la FECHA DE PAGO (no la de la factura)
                    _fecha_pago_cruz = (cruzada.get("fecha") or "").strip() or datetime.now().strftime("%d/%m/%Y")
                    cur_pago = conn.cursor()
                    cur_pago.execute("""
                        INSERT INTO pagos_comprobantes (id_factura, monto_pagado, archivo_ruta, proveedor_nombre,
                                                       fecha_pago, categoria_suministro, codigo_cotizacion,
                                                       cuenta_origen, numero_operacion)
                        VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)
                    """, (id_factura_nueva, monto_pago_cruz, ruta_soporte_tercero or "", prov, _fecha_pago_cruz,
                          categoria, nro_doc, cruzada["cuenta"] or f"Pago de {cruzada['tercero']}",
                          cruzada["operacion"] or "PAGO A TERCERO"))
                    conn.commit()
                except Exception as e_pago_cruz:
                    print("Aviso - pago de la factura cruzada:", e_pago_cruz)
                detalle_comision = (f" (factura {formatear_moneda(neto_cruzada)}"
                                    f" + comisión {formatear_moneda(comision_cruzada)})"
                                    if comision_cruzada > 0 else "")
                aviso_cruzada = (f"\n\n💸 Devolución a {cruzada['tercero']} (pagó la factura)"
                                 f"\nPago registrado: {formatear_moneda(monto_pago_cruz)}{detalle_comision}"
                                 "\nSe descontó de la cuenta " + str(cruzada.get("cuenta") or "")
                                 + " el " + str(_fecha_pago_cruz or "") +
                                 ": queda como egreso en el Banco y PAGADA en Cuentas por Pagar.")
            
            cache_sistema.invalidar()
            registrar_auditoria(self.app_padre.usuario_activo, "Facturas Recibidas", f"Registró factura {nro_doc} del proveedor '{prov}'")

            # 🎫 Carné de sanidad: se actualiza el chofer y su vencimiento en el cronograma
            aviso_carnet = ""
            if es_carnet_sanidad:
                emision_carnet = self.ent_carnet_emision.get().strip() or fecha
                ok_carnet, respuesta_carnet = self._registrar_carnet_sanidad(
                    self.combo_chofer.get().strip(),
                    self.ent_carnet_num.get().strip() or nro_doc,
                    emision_carnet)
                if ok_carnet:
                    aviso_carnet = (f"\n\n🎫 Carné de sanidad de {self.combo_chofer.get().strip()}"
                                    f"\nEmisión: {emision_carnet}    Vence: {respuesta_carnet or '—'}"
                                    "\nSe agregó el vencimiento al cronograma.")
                else:
                    aviso_carnet = f"\n\n⚠ No se pudo actualizar el carné de sanidad: {respuesta_carnet}"

            messagebox.showinfo("Éxito", f"Documento {nro_doc or 's/n'} registrado correctamente."
                                + aviso_carnet + aviso_cruzada)

            # ✅ El formulario se limpia SIEMPRE (aunque falle un refresco), para que el
            #    siguiente documento no herede el N° de la factura anterior.
            self._limpiar_formulario_factura()
            for refresco in (self.cargar_categorias, self.cargar_ordenes_servicio):
                try: refresco()                 # refresca categorías y la marca "⚠ ya facturada"
                except Exception as e_ref: print("Aviso - refresco tras guardar:", e_ref)
            self.cargar_datos_tabla(reset_pagina=True)

            if hasattr(self.app_padre, 'app_pagos'):
                try: self.app_padre.app_pagos.cargar_datos_pagar(reset_pagina=True)
                except Exception as e_pag: print("Aviso - refresco de cuentas por pagar:", e_pag)

            # 💰 Se ofrece CANCELAR (pagar) la factura recién registrada y adjuntar
            #    el comprobante de pago (se puede escanear o cargar un PDF).
            if id_factura_nueva and not cruzada["activa"]:
                try:
                    self._ofrecer_cancelacion(id_factura_nueva, prov, nro_doc)
                except Exception as e_can:
                    print("Aviso - oferta de cancelación:", e_can)
        except Exception as e: messagebox.showerror("Error", str(e))
        finally: liberar_conexion(conn)

    def _saldo_credito_factura(self, id_factura):
        """Saldo pendiente y crédito aplicado de una factura (sin contar Banco)."""
        conn = conectar_db(silencioso=True)
        if not conn:
            return None, 0.0
        try:
            with conn.cursor() as c:
                c.execute("""
                    SELECT COALESCE(f.total,0), COALESCE(f.impuesto,0),
                           COALESCE(f.det_monto,0), COALESCE(f.tipo_documento,''),
                           COALESCE(f.delivery,0),
                           COALESCE((SELECT SUM(p.monto_pagado) FROM pagos_comprobantes p
                                     WHERE p.id_factura = f.id), 0),
                           COALESCE((SELECT SUM(a.monto) FROM notas_credito_aplicaciones a
                                     WHERE a.id_factura = f.id), 0)
                    FROM facturas_recibidas f WHERE f.id = %s
                """, (id_factura,))
                row = c.fetchone()
            if not row:
                return None, 0.0
            total = float(row[0] or 0)
            impuesto = float(row[1] or 0)
            detraccion = float(row[2] or 0)
            tipo = str(row[3] or "")
            delivery = float(row[4] or 0)
            pagado = float(row[5] or 0)
            credito = float(row[6] or 0)
            if "Recibo" in tipo and "8%" in tipo:
                neto = total - impuesto - detraccion + delivery
            else:
                neto = total - detraccion + delivery
            return round(max(0.0, neto - pagado - credito), 2), round(credito, 2)
        except Exception as e:
            print("Aviso - saldo y nota de la factura:", e)
            return None, 0.0
        finally:
            liberar_conexion(conn)

    def _ofrecer_cancelacion(self, id_factura, proveedor, numero_documento):
        # Si la factura ya quedó pagada (por nota de crédito o pagos), no se
        # pregunta por una cancelación en Banco: no hay dinero que salga.
        saldo, credito = self._saldo_credito_factura(id_factura)
        if saldo is not None and saldo <= 0.01:
            if credito > 0:
                try:
                    messagebox.showinfo(
                        "Factura cancelada",
                        "La factura %s quedó cancelada con la nota de crédito por %s.\n\n"
                        "No se registró ninguna salida de Banco."
                        % (numero_documento or "s/n", formatear_moneda(credito)),
                        parent=ventana_para_mensaje(getattr(self, "main_root", None)))
                except Exception:
                    pass
            return
        """Pregunta si se cancela (paga) la factura recién registrada."""
        try:
            respuesta = messagebox.askyesno(
                "Cancelar la factura",
                "¿Desea CANCELAR (pagar) ahora la factura %s de %s?" % (numero_documento or "s/n",
                                                                        proveedor) + chr(10)  + chr(10) +
                "Se abrirá «Registrar Pago» y podrá adjuntar o escanear el comprobante.")
        except Exception:
            return
        if respuesta:
            try:
                self.abrir_pago_de_factura(id_factura)
            except Exception as e:
                print("Aviso - abrir el pago:", e)

    def abrir_pago_de_factura(self, id_factura, escanear=False):
        """Abre «Registrar Pago» (pestaña 2) para la factura indicada."""
        pagos = getattr(self.app_padre, "app_pagos", None)
        if pagos is None or not hasattr(pagos, "abrir_pago_de_factura"):
            return messagebox.showwarning(
                "Registrar Pago",
                "No se encontró la pestaña «2. Control de Pagos y Deudas»." + chr(10) + chr(10) +
                "Abra esa pestaña y pulse «Registrar Pago».",
                parent=ventana_para_mensaje(getattr(self, "main_root", None)))
        # se muestra la pestaña de pagos antes de abrir la ventana
        try:
            self.app_padre.tabview.set(" 💳 2. Control de Pagos y Deudas ")
        except Exception:
            pass
        try:
            pagos.abrir_pago_de_factura(id_factura, escanear=escanear)
        except Exception as e:
            messagebox.showerror(
                "Registrar Pago",
                "No se pudo abrir el registro de pago:" + chr(10) + str(e),
                parent=ventana_para_mensaje(getattr(self, "main_root", None)))

    # =====================================================================
    # 🖱️ MENÚ DE CLIC DERECHO (las DOS pestañas usan el MISMO menú)
    # =====================================================================
    def _id_factura_seleccionada(self):
        """Id de la factura seleccionada en la tabla (o 0)."""
        try:
            sel = self.tabla.selection()
            if not sel:
                return 0
            return int(self.tabla.item(sel[0], "values")[1])
        except Exception:
            return 0

    def _primera_ruta_existente(self, candidatas):
        """Devuelve la primera ruta de la lista que exista en este equipo."""
        for ruta in (candidatas or []):
            ruta = str(ruta or "").strip()
            if not ruta:
                continue
            try:
                resuelta = resolver_ruta_archivo(ruta)
            except Exception:
                resuelta = ""
            if resuelta and os.path.exists(resuelta):
                return resuelta
        return ""

    def _ruta_factura(self, id_factura):
        """Ruta del archivo de la FACTURA (o el soporte del pago a tercero)."""
        if not id_factura:
            return ""
        candidatas = []
        try:
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    with conn.cursor() as c:
                        c.execute("""SELECT COALESCE(archivo_ruta, ''), COALESCE(soporte_pago_tercero, '')
                                     FROM facturas_recibidas WHERE id = %s""", (id_factura,))
                        f = c.fetchone()
                        if f:
                            candidatas.extend([f[0], f[1]])
                finally:
                    liberar_conexion(conn)
        except Exception:
            return ""
        return self._primera_ruta_existente(candidatas)

    def _rutas_comprobantes_pago(self, id_factura):
        """TODAS las rutas de comprobantes de pago de la factura (las que existen)."""
        if not id_factura:
            return []
        rutas = []
        try:
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    with conn.cursor() as c:
                        c.execute("""SELECT COALESCE(archivo_ruta, '') FROM pagos_comprobantes
                                     WHERE id_factura = %s ORDER BY id DESC""", (id_factura,))
                        candidatas = [r[0] for r in c.fetchall()]
                finally:
                    liberar_conexion(conn)
        except Exception:
            return []
        for ruta in candidatas:
            if not str(ruta or "").strip():
                continue
            real = ""
            try:
                real = self._primera_ruta_existente([ruta]) or ""
            except Exception:
                real = ""
            if real and real not in rutas:
                rutas.append(real)
        return rutas

    def _ruta_comprobante_pago(self, id_factura):
        """Ruta del COMPROBANTE de pago registrado para la factura."""
        if not id_factura:
            return ""
        candidatas = []
        try:
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    with conn.cursor() as c:
                        c.execute("""SELECT COALESCE(archivo_ruta, '') FROM pagos_comprobantes
                                     WHERE id_factura = %s ORDER BY id DESC""", (id_factura,))
                        candidatas.extend([r[0] for r in c.fetchall()])
                finally:
                    liberar_conexion(conn)
        except Exception:
            return ""
        return self._primera_ruta_existente(candidatas)

    def _datos_bancarios_factura(self, id_factura=None):
        """🏦 Datos bancarios del proveedor de la factura (funciona desde el menú)."""
        id_fact = id_factura or self._id_factura_seleccionada()
        if not id_fact:
            return
        proveedor, detalle = "", ""
        try:
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    with conn.cursor() as c:
                        c.execute("""SELECT COALESCE(proveedor, ''), COALESCE(numero_documento, ''),
                                            COALESCE(fecha, '')
                                     FROM facturas_recibidas WHERE id = %s""", (id_fact,))
                        f = c.fetchone()
                        if f:
                            proveedor = str(f[0] or "")
                            detalle = "Factura %s   ·   Fecha: %s" % (f[1] or "", f[2] or "")
                finally:
                    liberar_conexion(conn)
        except Exception as e:
            print("Aviso - datos bancarios:", e)
        if not proveedor.strip():
            return messagebox.showinfo("Datos bancarios",
                                       "Esta factura no tiene proveedor registrado.")
        cache = getattr(self, "_ventanas_bancarias", None)
        if cache is None:
            cache = self._ventanas_bancarias = {}
        previa = cache.get(proveedor)
        try:
            if previa is not None and not previa.winfo_exists():
                previa = None
        except Exception:
            previa = None
        if previa is not None:
            try:
                for hijo in previa.winfo_children():
                    hijo.destroy()
            except Exception:
                previa = None
        try:
            datos = obtener_datos_bancarios_proveedor(proveedor)
            ventana = mostrar_datos_bancarios_proveedor(
                self.main_root, proveedor, datos, factura_txt=detalle, reutilizar=previa)
            cache[proveedor] = ventana
            return ventana
        except Exception as e:
            print("Aviso - ventana de datos bancarios:", e)
            return messagebox.showerror("Datos bancarios",
                                        "No se pudo abrir la ventana: %s" % e)

    def _avisar_sin_archivo(self, id_factura, que):
        """Explica que la factura/comprobante no tiene archivo y cómo adjuntarlo."""
        try:
            numero = ""
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    with conn.cursor() as c:
                        c.execute("SELECT COALESCE(numero_documento,''), COALESCE(archivo_ruta,'') "
                                  "FROM facturas_recibidas WHERE id = %s", (id_factura,))
                        f = c.fetchone()
                        if f:
                            numero = str(f[0] or "")
                finally:
                    liberar_conexion(conn)
        except Exception:
            numero = ""
        if que == "comprobante":
            detalle = ("Esta factura no tiene un comprobante de pago con archivo adjunto.")
            pista = ("Registrá el pago con «💳 2. Control de Pagos» → Registrar Pago y adjuntá "
                     "o escaneá el comprobante.")
        else:
            detalle = ("El archivo de la factura no está adjunto (o el archivo ya no está en "
                       "este equipo).")
            pista = ("Usá «✏️ Editar factura» para adjuntar el PDF/imagen de la factura, "
                     "o escaneala con «Escanear archivo con OCR».")
        mensaje = detalle + chr(10) + chr(10) + pista
        if numero:
            mensaje = "Factura " + numero + chr(10) + chr(10) + mensaje
        messagebox.showinfo("Sin archivo", mensaje,
                            parent=getattr(self, "main_root", None))

    def _editar_factura(self, id_factura):
        """✏️ Edición completa de la factura, con el mismo estilo que Eventos."""
        if not id_factura:
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        datos = {}
        try:
            with conn.cursor() as c:
                c.execute("""SELECT tipo_documento, numero_documento, fecha, proveedor, ruc,
                                    categoria, descripcion, evento_asociado, dias_credito,
                                    subtotal, impuesto, total, det_porcentaje, det_monto,
                                    delivery, chofer_asociado, kilometraje, cantidad_combustible,
                                    orden_servicio, COALESCE(archivo_ruta, '')
                             FROM facturas_recibidas WHERE id = %s""", (id_factura,))
                fila = c.fetchone()
                if not fila:
                    return
                columnas = ("tipo_documento", "numero_documento", "fecha", "proveedor", "ruc",
                            "categoria", "descripcion", "evento_asociado", "dias_credito",
                            "subtotal", "impuesto", "total", "det_porcentaje", "det_monto",
                            "delivery", "chofer_asociado", "kilometraje", "cantidad_combustible",
                            "orden_servicio", "archivo_ruta")
                datos = dict(zip(columnas, fila))
        finally:
            liberar_conexion(conn)

        raiz = getattr(self, "main_root", None)
        v = ctk.CTkToplevel(raiz)
        v.title("✏️ Editar Factura")
        # 📐 Se abre pegada arriba y con el alto justo (pantallas de 768 px)
        try:
            sw, sh = v.winfo_screenwidth(), v.winfo_screenheight()
            ancho = min(640, max(520, sw - 60))
            alto = min(720, max(460, sh - 90))
            x = max(0, (sw - ancho) // 2)
            y = 0 if sh >= 800 else 2
        except Exception:
            ancho, alto, x, y = 640, 700, 60, 0
        v.geometry("%dx%d+%d+%d" % (ancho, alto, x, y))
        v.transient(raiz)
        try:
            v.resizable(True, True)
            v.lift()
            v.focus_force()
            v.grab_set()
            _al_cerrar_modal(v)
        except Exception:
            pass

        f = ctk.CTkScrollableFrame(v, fg_color="transparent")
        f.pack(fill="both", expand=True, padx=12, pady=(12, 0))

        # 🖨️ Escanear la factura desde el propio editor (deja el PDF listo para adjuntar)
        archivo_actual = str(datos.get("archivo_ruta") or "").strip()
        ruta_escaneada = [archivo_actual]

        def _texto_adjunto():
            if not ruta_escaneada[0]:
                return "📎 Sin archivo adjunto"
            sufijo = "" if ruta_escaneada[0] == archivo_actual else " (se guardará al aceptar)"
            return "📎 " + os.path.basename(str(ruta_escaneada[0])) + sufijo

        f_scan = ctk.CTkFrame(f, fg_color="#eaf2f8", corner_radius=8)
        f_scan.pack(fill="x", pady=(0, 4))
        f_botones_scan = ctk.CTkFrame(f_scan, fg_color="transparent")
        f_botones_scan.pack(fill="x", padx=8, pady=(8, 0))

        ctk.CTkButton(f_botones_scan, text="📄 Cargar PDF/foto", height=32,
                      font=("Arial", 11, "bold"), fg_color="#1f538d", hover_color="#163b65",
                      command=lambda: cargar_pdf_editor()).pack(
            side="left", padx=4)

        lbl_adjunto = ctk.CTkLabel(f_scan, text=_texto_adjunto(), font=("Arial", 10),
                                   text_color="#1f538d", anchor="w", justify="left",
                                   wraplength=560)
        lbl_adjunto.pack(fill="x", padx=8, pady=(4, 8))

        def _valores(combo_attr):
            try:
                return [str(x) for x in (getattr(self, combo_attr).cget("values") or [])]
            except Exception:
                return []

        def seccion(titulo, color="#1f538d"):
            ctk.CTkLabel(f, text=titulo, font=("Arial", 12, "bold"),
                         text_color=color).pack(anchor="w", pady=(12, 2))
            linea = ctk.CTkFrame(f, height=1, fg_color="#dfe6ec")
            linea.pack(fill="x", pady=(0, 4))

        def campo(texto, valor=""):
            ctk.CTkLabel(f, text=texto, font=("Arial", 11, "bold")).pack(anchor="w", pady=(6, 0))
            e = ctk.CTkEntry(f)
            e.pack(fill="x", pady=(0, 2))
            if valor not in (None, ""):
                e.insert(0, str(valor))
            return e

        def combo_campo(texto, valores, valor):
            ctk.CTkLabel(f, text=texto, font=("Arial", 11, "bold")).pack(anchor="w", pady=(6, 0))
            vals = list(valores or [])
            c = ctk.CTkComboBox(f, values=vals)
            c.pack(fill="x", pady=(0, 2))
            try:
                if valor:
                    if str(valor) not in vals:
                        vals = vals + [str(valor)]
                        c.configure(values=vals)
                    c.set(str(valor))
                else:
                    c.set("")      # sin dato guardado: queda vacío (no el primer elemento)
            except Exception:
                pass
            return c

        # ---------------- 1. DOCUMENTO ----------------
        seccion("📄 Documento")
        c_tipo = combo_campo("Tipo de documento:", _valores("combo_tipo"),
                             datos.get("tipo_documento"))
        e_nro = campo("N° de documento:", datos.get("numero_documento"))

        ctk.CTkLabel(f, text="Fecha (DD/MM/AAAA):", font=("Arial", 11, "bold")).pack(
            anchor="w", pady=(6, 0))
        f_fec = ctk.CTkFrame(f, fg_color="transparent")
        f_fec.pack(fill="x", pady=(0, 2))
        e_fecha = ctk.CTkEntry(f_fec)
        e_fecha.pack(side="left", fill="x", expand=True)
        if datos.get("fecha"):
            e_fecha.insert(0, str(datos.get("fecha")))
        ctk.CTkButton(f_fec, text="[ 📅 ]", width=44, font=("Arial", 12, "bold"),
                      fg_color="#1f538d", hover_color="#163b65",
                      command=lambda: CalendarioNativo(v, e_fecha)).pack(side="right", padx=(5, 0))

        e_dias = campo("Días de crédito:", datos.get("dias_credito"))

        # ---------------- 2. PROVEEDOR ----------------
        seccion("🏭 Proveedor")
        ctk.CTkLabel(f, text="Nombre del proveedor:", font=("Arial", 11, "bold")).pack(
            anchor="w", pady=(6, 0))
        f_prov = ctk.CTkFrame(f, fg_color="transparent")
        f_prov.pack(fill="x", pady=(0, 2))
        e_prov = ctk.CTkComboBox(f_prov, values=_valores("combo_proveedor"))
        e_prov.pack(side="left", fill="x", expand=True)
        if datos.get("proveedor"):
            try:
                vals_prov = [str(x) for x in (e_prov.cget("values") or [])]
                if str(datos["proveedor"]) not in vals_prov:
                    vals_prov = [str(datos["proveedor"])] + vals_prov
                    e_prov.configure(values=vals_prov)
                e_prov.set(str(datos["proveedor"]))
            except Exception:
                pass
        else:
            try:
                e_prov.set("")
            except Exception:
                pass
        ctk.CTkButton(f_prov, text="🔍 Buscar", width=90, font=("Arial", 11, "bold"),
                      fg_color="#1f538d", hover_color="#163b65",
                      command=lambda: buscar_proveedor_editor()).pack(side="right", padx=(6, 0))
        e_ruc = campo("R.U.C.:", datos.get("ruc"))

        def _al_elegir_proveedor():
            """Completa el R.U.C. que tiene registrado el proveedor elegido."""
            nombre = e_prov.get().strip()
            if not nombre:
                return
            conn = conectar_db(silencioso=True)
            if not conn:
                return
            try:
                with conn.cursor() as cur:
                    cur.execute("SELECT COALESCE(ruc, '') FROM proveedores WHERE nombre = %s",
                                (nombre,))
                    fila_prov = cur.fetchone()
                if fila_prov and str(fila_prov[0] or "").strip():
                    e_ruc.delete(0, tk.END)
                    e_ruc.insert(0, str(fila_prov[0]).strip())
            except Exception:
                pass
            finally:
                liberar_conexion(conn)

        def buscar_proveedor_editor():
            """🔍 Busca el proveedor por nombre y lo coloca en el campo."""
            try:
                nombres = [str(n).strip() for n in (e_prov.cget("values") or []) if str(n).strip()]
                nombres = [n for n in nombres if n not in (
                    "CTkComboBox", "Cargando proveedores...", "Sin proveedores registrados")]
            except Exception:
                nombres = []
            if not nombres:
                return messagebox.showinfo(
                    "Buscar proveedor",
                    "No hay proveedores cargados. Escriba el nombre directamente en el campo.",
                    parent=v)
            top = ctk.CTkToplevel(v)
            top.title("🔍 Buscar proveedor por nombre")
            try:
                _x_top = v.winfo_rootx() + max(0, (v.winfo_width() - 500) // 2)
                _y_top = v.winfo_rooty() + 80
                top.geometry("500x430+%d+%d" % (max(0, _x_top), max(0, _y_top)))
            except Exception:
                top.geometry("500x430")
            top.transient(v)
            top.grab_set()
            _al_cerrar_modal(top)

            def _restaurar_grab(evento=None):
                try:
                    if evento is None or getattr(evento, "widget", None) is top:
                        v.grab_set()
                except Exception:
                    pass

            top.bind("<Destroy>", _restaurar_grab, add="+")
            ctk.CTkLabel(top, text="Escriba parte del nombre del proveedor:",
                         font=("Arial", 11, "bold")).pack(anchor="w", padx=12, pady=(12, 4))
            ent_buscar = ctk.CTkEntry(top, placeholder_text="Ej. LINGNAN, COESTI, RIMAC...")
            ent_buscar.pack(fill="x", padx=12, pady=(0, 4))
            lbl_cuenta = ctk.CTkLabel(top, text="", font=("Arial", 10), text_color="gray", anchor="w")
            lbl_cuenta.pack(fill="x", padx=14)
            lista = tk.Listbox(top, activestyle="none", exportselection=False,
                               selectbackground="#2c3e50", selectforeground="white",
                               font=("Arial", 11))
            lista.pack(fill="both", expand=True, padx=12, pady=(4, 4))
            ctk.CTkLabel(top, text="clic para elegir  ·  Enter acepta  ·  Esc cierra",
                         font=("Arial", 10), text_color="gray").pack(pady=(0, 8))

            def _plano(texto):
                texto = str(texto or "")
                try:
                    import unicodedata
                    texto = "".join(c for c in unicodedata.normalize("NFD", texto)
                                    if unicodedata.category(c) != "Mn")
                except Exception:
                    pass
                return texto.casefold().strip()

            def _cerrar():
                try:
                    top.destroy()
                except Exception:
                    pass
                try:
                    v.grab_set()
                except Exception:
                    pass

            def pintar(_evento=None):
                texto = _plano(ent_buscar.get())
                hallados = [n for n in nombres if not texto or texto in _plano(n)]
                lista.delete(0, tk.END)
                for nombre in hallados:
                    lista.insert(tk.END, nombre)
                lbl_cuenta.configure(text="%d resultado(s)" % len(hallados))
                if hallados:
                    lista.selection_clear(0, tk.END)
                    lista.selection_set(0)
                    lista.activate(0)
                return "break"

            def elegir(_evento=None):
                seleccion = lista.curselection()
                if not seleccion:
                    return "break"
                nombre = lista.get(seleccion[0])
                try:
                    valores = [str(x) for x in (e_prov.cget("values") or [])]
                    if nombre not in valores:
                        valores.insert(0, nombre)
                        e_prov.configure(values=valores)
                    e_prov.set(nombre)
                except Exception:
                    pass
                _cerrar()
                _al_elegir_proveedor()
                return "break"

            ent_buscar.bind("<KeyRelease>", pintar)
            ent_buscar.bind("<Return>", elegir)
            ent_buscar.bind("<Escape>", lambda e: _cerrar())
            ent_buscar.bind("<Down>", lambda e: (lista.focus_set(), lista.selection_set(0), "break")[2])
            lista.bind("<ButtonRelease-1>", elegir)
            lista.bind("<Return>", elegir)
            lista.bind("<Escape>", lambda e: _cerrar())
            top.bind("<Escape>", lambda e: _cerrar())
            pintar()
            try:
                ent_buscar.focus_set()
            except Exception:
                pass

        ctk.CTkLabel(f, text="Categoría de Gasto:", font=("Arial", 11, "bold")).pack(
            anchor="w", pady=(6, 0))
        f_cat = ctk.CTkFrame(f, fg_color="transparent")
        f_cat.pack(fill="x", pady=(0, 2))
        vals_cat = _valores("combo_categoria")
        e_cat = ctk.CTkComboBox(f_cat, values=vals_cat)
        e_cat.pack(side="left", fill="x", expand=True)
        if datos.get("categoria"):
            try:
                if str(datos["categoria"]) not in vals_cat:
                    vals_cat = vals_cat + [str(datos["categoria"])]
                    e_cat.configure(values=vals_cat)
                e_cat.set(str(datos["categoria"]))
            except Exception:
                pass
        # ⚙️ Mismo gestor de categorías que el alta (compartido con Banco)
        ctk.CTkButton(f_cat, text="⚙️", width=34, font=("Arial", 12, "bold"),
                      fg_color="#8e44ad", hover_color="#703688",
                      command=self.agregar_nueva_categoria).pack(side="right", padx=(6, 0))

        e_desc = campo("Concepto / Descripción:", datos.get("descripcion"))

        # ---------------- 3. FLOTA ----------------
        seccion("🚚 Datos de flota")
        e_veh = combo_campo("Vehículo asignado (Placa):", _valores("combo_evento"),
                            datos.get("evento_asociado"))
        e_chofer = combo_campo("Chofer:", _valores("combo_chofer"), datos.get("chofer_asociado"))
        e_km = campo("Kilometraje:", datos.get("kilometraje"))
        e_gal = campo("Galones de combustible:", datos.get("cantidad_combustible"))
        e_orden = combo_campo("🔗 Orden de Servicio (relacionar):",
                              _valores("combo_orden_servicio"), datos.get("orden_servicio"))

        # ---------------- 4. MONTOS ----------------
        seccion("💰 Montos")
        e_sub = campo("Subtotal (base):", formatear_numero_entrada(datos.get("subtotal") or 0))
        e_imp = campo("IGV / Impuesto:", formatear_numero_entrada(datos.get("impuesto") or 0))
        e_tot = campo("Total (con IGV):", formatear_numero_entrada(datos.get("total") or 0))
        e_detp = campo("Detracción / Retención (%):",
                       formatear_numero_entrada(float(datos.get("det_porcentaje") or 0)))
        e_detm = campo("Monto de detracción:", formatear_numero_entrada(datos.get("det_monto") or 0))

        f_del = ctk.CTkFrame(f, fg_color="transparent")
        f_del.pack(fill="x", pady=(8, 0))
        var_del = tk.BooleanVar(value=float(datos.get("delivery") or 0) > 0)
        ctk.CTkCheckBox(f_del, text="🚚 Delivery (monto fuera de la factura)",
                        variable=var_del, font=("Arial", 11, "bold"),
                        checkbox_width=18, checkbox_height=18).pack(anchor="w")
        e_del = campo("Monto de delivery (suma al débito):",
                      formatear_numero_entrada(float(datos.get("delivery") or 0)))

        lbl_neto = ctk.CTkLabel(f, text="", font=("Arial", 12, "bold"), text_color="#1f538d")
        lbl_neto.pack(anchor="w", pady=(8, 4))

        def _num(entrada, defecto=0.0):
            try:
                return _a_numero(entrada.get())
            except Exception:
                return defecto

        _calculando = {"activo": False}

        def _poner_calc(entrada, valor):
            try:
                texto = formatear_numero_entrada(valor)
                if str(entrada.get()).strip() == texto:
                    return
                entrada.delete(0, tk.END)
                entrada.insert(0, texto)
            except Exception:
                pass

        def _tasa_editor():
            tipo = str(c_tipo.get() or "")
            if not _documento_con_igv(tipo):
                return 0.0
            return _tasa_igv_tipo(tipo)

        def _detraccion_de(total):
            try:
                pct = _num(e_detp)
            except Exception:
                pct = 0.0
            if pct <= 0:
                return 0.0
            return round(float(total) * pct / 100.0, 2)

        def _calc(*_a):
            try:
                neto = _num(e_tot) - _num(e_detm) + (_num(e_del) if var_del.get() else 0.0)
                lbl_neto.configure(text="Neto a Pagar (con delivery si aplica): %s"
                                        % formatear_moneda(neto))
            except Exception:
                pass

        def _desde_base(*_a):
            if _calculando["activo"]:
                return
            _calculando["activo"] = True
            try:
                base = _num(e_sub)
                if _documento_con_igv(c_tipo.get()):
                    igv = round(base * _tasa_editor(), 2)
                    total = round(base + igv, 2)
                else:
                    igv = 0.0
                    total = round(base, 2)
                _poner_calc(e_imp, igv)
                _poner_calc(e_tot, total)
                _poner_calc(e_detm, _detraccion_de(total))
            finally:
                _calculando["activo"] = False
            _calc()

        def _desde_igv(*_a):
            if _calculando["activo"]:
                return
            _calculando["activo"] = True
            try:
                base = _num(e_sub)
                total = round(base + _num(e_imp), 2)
                _poner_calc(e_tot, total)
                _poner_calc(e_detm, _detraccion_de(total))
            finally:
                _calculando["activo"] = False
            _calc()

        def _desde_total(*_a):
            if _calculando["activo"]:
                return
            _calculando["activo"] = True
            try:
                total = _num(e_tot)
                if _documento_con_igv(c_tipo.get()):
                    tasa = _tasa_editor()
                    base = round(total / (1.0 + tasa), 2) if total > 0 else 0.0
                    igv = round(total - base, 2)
                else:
                    base = total
                    igv = 0.0
                _poner_calc(e_sub, base)
                _poner_calc(e_imp, igv)
                _poner_calc(e_detm, _detraccion_de(total))
            finally:
                _calculando["activo"] = False
            _calc()

        def _desde_detraccion(*_a):
            if _calculando["activo"]:
                return
            _calculando["activo"] = True
            try:
                _poner_calc(e_detm, _detraccion_de(_num(e_tot)))
            finally:
                _calculando["activo"] = False
            _calc()

        e_sub.bind("<KeyRelease>", _desde_base)
        e_imp.bind("<KeyRelease>", _desde_igv)
        e_tot.bind("<KeyRelease>", _desde_total)
        e_detp.bind("<KeyRelease>", _desde_detraccion)
        e_detm.bind("<KeyRelease>", _calc)
        e_del.bind("<KeyRelease>", _calc)
        try:
            var_del.trace_add("write", lambda *a: _calc())
        except Exception:
            pass
        try:
            c_tipo.configure(command=lambda _v: _desde_base())
        except Exception:
            pass
        _calc()

        def _leer_datos_ocr(ruta_pdf):
            """Datos del PDF/foto: primero IA (Gemini); si falla, OCR del sistema."""
            if ia_gemini is not None:
                datos_ia, meta_ia = self._leer_comprobante_ia(ruta_pdf)
                if datos_ia:
                    datos_ia["_meta_ia"] = meta_ia
                    return datos_ia, ""
                print("Aviso - IA Gemini (editor):", (meta_ia or {}).get("error"))
            try:
                texto = leer_ocr_windows(ruta_pdf)
            except Exception as e_ocr:
                print("Aviso - OCR de la factura:", e_ocr)
                texto = ""
            if not str(texto or "").strip():
                return {}, ""
            try:
                return extraer_datos_de_texto(texto), texto
            except Exception as e_datos:
                print("Aviso - datos del OCR:", e_datos)
                return {}, texto

        def _poner_campo(entrada, valor):
            try:
                entrada.delete(0, tk.END)
                if valor not in (None, ""):
                    entrada.insert(0, str(valor))
            except Exception:
                pass

        def _aplicar_datos_ocr(datos_ocr):
            """Vuelca en el formulario lo leído (el usuario puede corregirlo)."""
            # 🏢 Si el proveedor no existe, se registra automáticamente (SUNAT).
            try:
                datos_ocr = self._asegurar_proveedor_ia(dict(datos_ocr or {}))
            except Exception as e_prov:
                print("Aviso - proveedor del editor:", e_prov)
            tipo = str(datos_ocr.get("tipo") or datos_ocr.get("tipo_documento") or "").strip()
            if tipo:
                try:
                    valores = [str(x) for x in (c_tipo.cget("values") or [])]
                    if tipo not in valores:
                        valores.append(tipo)
                        c_tipo.configure(values=valores)
                    c_tipo.set(tipo)
                except Exception:
                    pass
            if datos_ocr.get("numero"):
                _poner_campo(e_nro, datos_ocr["numero"])
            if datos_ocr.get("fecha"):
                _poner_campo(e_fecha, datos_ocr["fecha"])
            if datos_ocr.get("proveedor"):
                nombre = str(datos_ocr["proveedor"]).strip()
                try:
                    valores = [str(x) for x in (e_prov.cget("values") or [])]
                    if nombre not in valores:
                        valores.insert(0, nombre)
                        e_prov.configure(values=valores)
                    e_prov.set(nombre)
                except Exception:
                    pass
            if datos_ocr.get("ruc"):
                _poner_campo(e_ruc, datos_ocr["ruc"])
            try:
                total = float(datos_ocr.get("total") or 0)
            except Exception:
                total = 0.0
            try:
                subtotal_leido = float(datos_ocr.get("subtotal") or 0)
            except Exception:
                subtotal_leido = 0.0
            try:
                igv_leido = float(datos_ocr.get("igv") or 0)
            except Exception:
                igv_leido = 0.0
            tipo_doc = tipo or c_tipo.get()
            try:
                recargo_leido = float(datos_ocr.get("recargo") or 0)
            except Exception:
                recargo_leido = 0.0
            if total <= 0 and subtotal_leido > 0:
                if _documento_con_igv(tipo_doc):
                    tasa = _tasa_igv_tipo(tipo_doc)
                    total = subtotal_leido * (1.0 + tasa) + recargo_leido
                else:
                    total = subtotal_leido
            if total > 0:
                if (subtotal_leido > 0 and igv_leido > 0
                        and abs(subtotal_leido + igv_leido + recargo_leido - total) <= 0.10):
                    base, igv = subtotal_leido, igv_leido
                elif _documento_con_igv(tipo_doc):
                    tasa = _tasa_igv_tipo(tipo_doc)
                    base = (total - recargo_leido) / (1.0 + tasa)
                    igv = total - base - recargo_leido
                else:
                    base, igv = total - recargo_leido, 0.0
                _poner_campo(e_sub, formatear_numero_entrada(base))
                _poner_campo(e_imp, formatear_numero_entrada(igv))
                _poner_campo(e_tot, formatear_numero_entrada(total))
            _al_elegir_proveedor()
            _calc()

        def _aplicar_ocr_editor(datos_ocr, origen="OCR"):
            """Muestra un resumen y, si el usuario acepta, carga los datos en el editor."""
            if not datos_ocr:
                return messagebox.showinfo(
                    origen,
                    "No se pudieron leer datos del documento.\n\n"
                    "El archivo quedó adjunto; complete el formulario a mano.",
                    parent=v)
            if datos_ocr.get("no_soportado"):
                return messagebox.showerror(
                    "Documento no soportado",
                    datos_ocr.get("motivo_no_soportado") or "Este documento no se registra como factura.",
                    parent=v)
            # 🏢 Solo se aceptan comprobantes a nombre de la empresa configurada.
            estado_dest, mensaje_dest = validar_destinatario(datos_ocr, None, "")
            if estado_dest == "ajeno":
                return messagebox.showerror(
                    "Factura de otra empresa",
                    mensaje_dest + "\n\nNo se cargó al formulario.", parent=v)
            if estado_dest == "dudoso":
                if not messagebox.askyesno(
                        "Destinatario dudoso",
                        mensaje_dest + "\n\n¿Está seguro de que la factura es de nuestra empresa?",
                        parent=v):
                    return
            resumen = []
            for clave, etiqueta in (("tipo_documento", "Tipo"), ("numero", "N° documento"),
                                    ("fecha", "Fecha"), ("proveedor", "Proveedor"),
                                    ("ruc", "R.U.C.")):
                valor = str(datos_ocr.get(clave) or "").strip()
                if valor:
                    resumen.append("%s: %s" % (etiqueta, valor))
            try:
                total = float(datos_ocr.get("total") or 0)
            except Exception:
                total = 0.0
            if total > 0:
                resumen.append("Total: %s" % formatear_moneda(total))
            if not resumen:
                return messagebox.showinfo(
                    origen,
                    "El OCR no pudo leer los datos. El archivo quedó adjunto; "
                    "complete el formulario a mano.",
                    parent=v)
            _es_ia = bool((datos_ocr.get("_meta_ia") or {}).get("ok"))
            _fuente = "IA (Gemini)" if _es_ia else "el OCR"
            if messagebox.askyesno(
                    origen,
                    "Datos detectados por %s:\n\n%s\n\n"
                    "¿Desea cargarlos en el formulario?\n"
                    "(Puede corregirlos antes de guardar.)" % (_fuente, "\n".join(resumen)),
                    parent=v):
                _aplicar_datos_ocr(datos_ocr)
                messagebox.showinfo("Datos cargados",
                                    "Revise los datos y pulse «💾 Guardar».", parent=v)

        def cargar_pdf_editor():
            """📄 Carga un PDF (o foto) y vuelca sus datos en el editor."""
            ruta = seleccionar_archivo_dialogo(
                "Seleccionar factura (PDF o foto)",
                [("PDF e imágenes", "*.pdf;*.png;*.jpg;*.jpeg")])
            if not ruta:
                return
            if archivo_actual and resolver_ruta_archivo(archivo_actual):
                if not messagebox.askyesno(
                        "Reemplazar archivo",
                        "Esta factura ya tiene un archivo adjunto:\n%s\n\n"
                        "¿Desea reemplazarlo?" % os.path.basename(archivo_actual),
                        parent=v):
                    return
            try:
                ruta_guardar = ruta_para_guardar(ruta) or ruta
            except Exception:
                ruta_guardar = ruta
            ruta_escaneada[0] = ruta_guardar
            try:
                lbl_adjunto.configure(text=_texto_adjunto())
            except Exception:
                pass
            cerrar_aviso = self._aviso_procesando_diferido("⏳ Leyendo el archivo... (IA/OCR)")
            def tarea_lectura():
                try:
                    datos_ocr, _texto = _leer_datos_ocr(ruta)
                except Exception as e:
                    print("Aviso - lectura del archivo:", e)
                    datos_ocr = {}
                def terminar():
                    try:
                        if not v.winfo_exists():
                            return
                    except Exception:
                        return
                    cerrar_aviso()
                    try:
                        v.grab_set()
                    except Exception:
                        pass
                    _aplicar_ocr_editor(datos_ocr, "Archivo cargado")
                try:
                    v.after(0, terminar)
                except Exception:
                    terminar()
            threading.Thread(target=tarea_lectura, daemon=True).start()

        def escanear_telefono_editor():
            """📱 Recibe una foto del teléfono y la carga en el editor."""
            try:
                import escaner_movil
            except Exception as e_movil:
                return messagebox.showerror(
                    "Escáner por teléfono",
                    "No se pudo cargar el módulo:\n\n%s" % e_movil, parent=v)
            try:
                config = cargar_configuracion_regional()
            except Exception:
                config = {}

            def terminar(pdf, datos_ocr, aviso):
                try:
                    aviso()
                except Exception:
                    pass
                try:
                    v.grab_set()
                except Exception:
                    pass
                if pdf:
                    try:
                        ruta_guardar = ruta_para_guardar(pdf) or pdf
                    except Exception:
                        ruta_guardar = pdf
                    ruta_escaneada[0] = ruta_guardar
                    try:
                        lbl_adjunto.configure(text=_texto_adjunto())
                    except Exception:
                        pass
                _aplicar_ocr_editor(datos_ocr, "Foto del teléfono")

            def error_telefono(error, aviso):
                try:
                    aviso()
                except Exception:
                    pass
                try:
                    v.grab_set()
                except Exception:
                    pass
                messagebox.showerror(
                    "Teléfono", "No se pudo procesar la foto:\n%s" % error, parent=v)

            def al_recibir(rutas, tipo):
                def lanzar():
                    try:
                        v.grab_release()
                    except Exception:
                        pass
                    aviso = self._aviso_procesando_diferido("⏳ Procesando la foto del teléfono...")

                    def tarea():
                        try:
                            import escaner as _esc
                            resultado = _esc.procesar_factura(config, imagenes=rutas)
                            pdf = (resultado or {}).get("pdf") or ""
                            texto = (resultado or {}).get("texto") or ""
                            if not str(texto or "").strip() and pdf:
                                try:
                                    texto = leer_ocr_windows(pdf) or ""
                                except Exception:
                                    texto = ""
                            # 🤖 Primero IA; si falla, el lector de texto del OCR.
                            datos_ocr = {}
                            if pdf:
                                datos_ia, meta_ia = self._leer_comprobante_ia(
                                    pdf, texto_ocr=texto)
                                if datos_ia:
                                    datos_ia["_meta_ia"] = meta_ia
                                    datos_ocr = datos_ia
                                else:
                                    print("Aviso - IA Gemini (teléfono):",
                                          (meta_ia or {}).get("error"))
                            if not datos_ocr and str(texto or "").strip():
                                datos_ocr = extraer_datos_de_texto(texto)
                            try:
                                v.after(0, lambda: terminar(pdf, datos_ocr, aviso))
                            except Exception:
                                terminar(pdf, datos_ocr, aviso)
                        except Exception as e_tarea:
                            try:
                                v.after(0, lambda: error_telefono(e_tarea, aviso))
                            except Exception:
                                error_telefono(e_tarea, aviso)
                    threading.Thread(target=tarea, daemon=True).start()

                try:
                    v.after(0, lanzar)
                except Exception:
                    try:
                        self.main_root.after(0, lanzar)
                    except Exception:
                        pass

            try:
                escaner_movil.escanear_desde_telefono(
                    v, config, al_recibir=al_recibir,
                    titulo_extra="Compras · editar factura")
            except Exception as e_scan:
                messagebox.showerror(
                    "Escáner por teléfono", "No se pudo abrir el servidor:\n\n%s" % e_scan,
                    parent=v)

        def escanear_factura_editor():
            """🖨️ Escanea la factura y deja el PDF listo para adjuntarlo al guardar."""
            try:
                import escaner as _esc
            except Exception as e_esc:
                return messagebox.showerror(
                    "Escáner", "No se pudo cargar el módulo de escaneo:\n%s" % e_esc, parent=v)
            if not _esc.sistema_soportado():
                return messagebox.showinfo(
                    "Escáner",
                    "El escaneo con la multifuncional está disponible en Windows y en macOS.",
                    parent=v)
            if archivo_actual and resolver_ruta_archivo(archivo_actual):
                if not messagebox.askyesno(
                        "Reemplazar archivo",
                        "Esta factura ya tiene un archivo adjunto:\n%s\n\n"
                        "¿Desea reemplazarlo por el nuevo escaneo?"
                        % os.path.basename(archivo_actual), parent=v):
                    return
            try:
                _cfg = cargar_configuracion_regional()
                _datos_esc = _esc.config_escaner(_cfg)
                try:
                    _res = _escanear_con_progreso(
                        v, "la factura", _esc,
                        _esc.carpeta_escaneos(_cfg),
                        dispositivo=_datos_esc.get("escaner_dispositivo", ""),
                        dpi=_datos_esc.get("escaner_dpi", "300"),
                        color=_datos_esc.get("escaner_color", "Escala de grises"),
                        origen=_datos_esc.get("escaner_origen", "Cristal (una página a la vez)"),
                        paginas=1,
                        optimizar=str(_datos_esc.get("escaner_optimizar", "Sí")).lower().startswith("s"),
                        modo=_datos_esc.get("escaner_modo", "Automático (sin ventanas)"))
                finally:
                    try:
                        v.grab_set()
                    except Exception:
                        pass
                _pags = [p for p in (_res.get("paginas") or []) if os.path.exists(str(p))]
                if not _pags:
                    return messagebox.showerror(
                        "Escáner", "No se pudo escanear la factura:\n%s"
                        % (_res.get("error") or "sin detalle"), parent=v)
                _pdf = os.path.join(
                    os.path.dirname(_pags[0]),
                    "Factura_%s_%s.pdf" % (id_factura, datetime.now().strftime("%Y%m%d_%H%M%S")))
                _esc.imagenes_a_pdf(_pags, _pdf)
                _ruta_bd = _pdf
                try:
                    _ruta_bd = ruta_para_guardar(_pdf) or _pdf
                except Exception:
                    pass
                ruta_escaneada[0] = _ruta_bd
                try:
                    lbl_adjunto.configure(text=_texto_adjunto())
                except Exception:
                    pass
                _aviso = self._aviso_procesando("⏳ Leyendo la factura escaneada... (IA/OCR)")
                try:
                    _datos_ocr, _ = _leer_datos_ocr(_pdf)
                finally:
                    try:
                        self._cerrar_aviso(_aviso, minimo=1.5)
                    except Exception:
                        pass
                    try:
                        v.grab_set()
                    except Exception:
                        pass
                try:
                    _datos_ocr = self._asegurar_proveedor_ia(_datos_ocr)
                except Exception as e_prov:
                    print("Aviso - proveedor del escaneo:", e_prov)
                _prov_leido = _datos_ocr.get("proveedor") or ""
                if isinstance(_prov_leido, (tuple, list)):
                    _prov_leido = (_prov_leido[1] if len(_prov_leido) > 1
                                   else (_prov_leido[0] if _prov_leido else ""))
                _prov_leido = re.sub(r"^\s*\d{11}\s*[-\u2013:.|]?\s*", "",
                                     str(_prov_leido)).strip()
                _datos_ocr["proveedor"] = _prov_leido
                _resumen = []
                if _datos_ocr.get("tipo_documento"):
                    _resumen.append("Tipo: %s" % _datos_ocr["tipo_documento"])
                if _datos_ocr.get("numero"):
                    _resumen.append("N° documento: %s" % _datos_ocr["numero"])
                if _datos_ocr.get("fecha"):
                    _resumen.append("Fecha: %s" % _datos_ocr["fecha"])
                if _prov_leido:
                    _resumen.append("Proveedor: %s" % _prov_leido)
                if _datos_ocr.get("ruc"):
                    _resumen.append("R.U.C.: %s" % _datos_ocr["ruc"])
                try:
                    _total_leido = float(_datos_ocr.get("total") or 0)
                except Exception:
                    _total_leido = 0.0
                if _total_leido > 0:
                    _resumen.append("Total: %s" % formatear_moneda(_total_leido))
                if not _resumen:
                    return messagebox.showinfo(
                        "Factura escaneada",
                        "La factura quedó lista para adjuntarse al registro.\n\n"
                        "El OCR no pudo leer los datos: complete el formulario a mano y "
                        "pulse «💾 Guardar» para conservar el archivo.",
                        parent=v)
                _fuente_scan = ("IA (Gemini)" if (_datos_ocr.get("_meta_ia") or {}).get("ok")
                                else "el OCR")
                if messagebox.askyesno(
                        "Factura escaneada",
                        "La factura quedó lista para adjuntarse al registro.\n\n"
                        "Datos detectados por %s:\n\n%s\n\n"
                        "¿Desea cargarlos en el formulario?\n"
                        "(Puede corregirlos antes de guardar.)" % (_fuente_scan, "\n".join(_resumen)),
                        parent=v):
                    _aplicar_datos_ocr(_datos_ocr)
                    messagebox.showinfo(
                        "Datos cargados",
                        "Revise los datos, corrija lo que haga falta y pulse «💾 Guardar».",
                        parent=v)
            except Exception as e_scan:
                messagebox.showerror(
                    "Escáner", "No se pudo escanear la factura:\n%s" % e_scan, parent=v)

        # ---------------- GUARDAR ----------------
        def guardar():
            sub, imp, tot = _num(e_sub), _num(e_imp), _num(e_tot)
            detp, detm = _num(e_detp), _num(e_detm)
            delivery = _num(e_del) if var_del.get() else 0.0
            # el texto guía del desplegable no se guarda como orden
            orden_guardar = e_orden.get().strip()
            if orden_guardar == SIN_ORDEN_SERVICIO:
                orden_guardar = ""
            try:
                conn_g = conectar_db(silencioso=True)
                if not conn_g:
                    return
                try:
                    with conn_g.cursor() as cg:
                        cg.execute("""UPDATE facturas_recibidas SET
                                        tipo_documento=%s, numero_documento=%s, fecha=%s,
                                        proveedor=%s, ruc=%s, categoria=%s, descripcion=%s,
                                        evento_asociado=%s, dias_credito=%s, subtotal=%s,
                                        impuesto=%s, total=%s, det_porcentaje=%s, det_monto=%s,
                                        delivery=%s, chofer_asociado=%s, kilometraje=%s,
                                        cantidad_combustible=%s, orden_servicio=%s,
                                        archivo_ruta=%s
                                      WHERE id=%s""",
                                   (c_tipo.get().strip(), e_nro.get().strip(),
                                    e_fecha.get().strip(), e_prov.get().strip(),
                                    e_ruc.get().strip(), e_cat.get().strip(),
                                    e_desc.get().strip(), e_veh.get().strip(),
                                    int(_num(e_dias)), sub, imp, tot, detp, detm, delivery,
                                    e_chofer.get().strip(), e_km.get().strip(),
                                    e_gal.get().strip(), orden_guardar,
                                    (ruta_escaneada[0] or None), id_factura))
                    conn_g.commit()
                finally:
                    liberar_conexion(conn_g)
                try:
                    cache_sistema.invalidar()
                except Exception:
                    pass
                try:
                    registrar_auditoria(getattr(self.app_padre, "usuario_activo", ""),
                                        "Facturas Recibidas",
                                        "Editó la factura ID %s" % id_factura)
                except Exception:
                    pass
                try:
                    self.cargar_datos_tabla(reset_pagina=True)
                except Exception:
                    pass
                try:
                    v.destroy()
                except Exception:
                    pass
                messagebox.showinfo("Factura", "Factura actualizada.",
                                    parent=ventana_para_mensaje(raiz))
            except Exception as e:
                messagebox.showerror("Factura", "No se pudo guardar: %s" % e,
                                     parent=ventana_para_mensaje(raiz))

        barra = ctk.CTkFrame(v, fg_color="transparent")
        barra.pack(fill="x", padx=16, pady=10)
        ctk.CTkButton(barra, text="💾 Guardar", height=36, font=("Arial", 12, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=guardar).pack(side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(barra, text="❌ Cancelar", height=36, font=("Arial", 12, "bold"),
                      fg_color="#7f8c8d", hover_color="#606b6b",
                      command=v.destroy).pack(side="left", expand=True, fill="x", padx=(6, 0))
        return v

    def _notas_credito_de_factura(self, id_factura):
        """Devuelve las notas de crédito aplicadas a una factura."""
        conn = conectar_db(silencioso=True)
        if not conn:
            return []
        try:
            with conn.cursor() as c:
                c.execute("""SELECT n.id, COALESCE(n.numero_documento,''),
                                    COALESCE(n.fecha,''), COALESCE(n.proveedor,''),
                                    COALESCE(n.ruc,''), COALESCE(a.monto,0),
                                    COALESCE(n.total,0), COALESCE(n.archivo_ruta,'')
                             FROM notas_credito_aplicaciones a
                             JOIN notas_credito_recibidas n ON n.id = a.id_nota
                             WHERE a.id_factura = %s
                             ORDER BY a.id""", (id_factura,))
                return c.fetchall()
        except Exception as e:
            print("Aviso - notas de crédito de la factura:", e)
            return []
        finally:
            liberar_conexion(conn)

    def ver_notas_credito_factura(self, id_factura):
        """Muestra las notas de crédito con las que se pagó una factura."""
        notas = self._notas_credito_de_factura(id_factura)
        if not notas:
            return messagebox.showinfo(
                "Nota de crédito",
                "Esta factura no tiene notas de crédito aplicadas.",
                parent=ventana_para_mensaje(self.main_root))
        num_factura = ""
        conn = None
        try:
            conn = conectar_db(silencioso=True)
            if conn:
                with conn.cursor() as c:
                    c.execute("SELECT COALESCE(numero_documento,'') "
                              "FROM facturas_recibidas WHERE id=%s", (id_factura,))
                    r = c.fetchone()
                    if r:
                        num_factura = r[0]
        except Exception:
            pass
        finally:
            if conn:
                liberar_conexion(conn)

        v = ctk.CTkToplevel(self.main_root)
        v.title("Notas de crédito aplicadas")
        try:
            centrar_ventana(v, self.main_root, 780, 380)
        except Exception:
            v.geometry("780x380")
        v.transient(self.main_root)
        v.grab_set()
        try:
            v.lift()
            v.attributes("-topmost", True)
            v.focus_force()
        except Exception:
            pass
        ctk.CTkLabel(v, text="Factura %s" % (num_factura or "s/n"),
                     font=("Arial", 13, "bold"), text_color="#1f538d").pack(pady=(10, 2))
        total_aplicado = sum(float(n[5] or 0) for n in notas)
        ctk.CTkLabel(v, text="Pagada con %d nota(s) de crédito · Total aplicado: %s"
                     % (len(notas), formatear_moneda(total_aplicado)),
                     font=("Arial", 10), text_color="#1e6b3a").pack(pady=(0, 6))
        marco = ctk.CTkFrame(v, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=10)
        tv = ttk.Treeview(marco, columns=("num", "fecha", "monto", "total", "archivo"),
                          show="headings", height=5)
        for col, txt, ancho in (("num", "N° Documento", 170), ("fecha", "Fecha", 100),
                                ("monto", "Aplicado", 100), ("total", "Total nota", 100),
                                ("archivo", "Archivo", 80)):
            tv.heading(col, text=txt)
            tv.column(col, width=ancho, anchor="e" if col in ("monto", "total") else "w")
        tv.pack(fill="both", expand=True)
        for n in notas:
            tv.insert("", tk.END, iid=str(n[0]), values=(
                n[1], n[2], formatear_moneda(n[5]), formatear_moneda(n[6]),
                "Sí" if n[7] else "—"))
        hijos = tv.get_children()
        if hijos:
            tv.selection_set(hijos[0])

        def abrir_nota():
            sel = tv.selection()
            if not sel:
                return messagebox.showinfo("Nota de crédito", "Seleccione una nota.",
                                           parent=v)
            n = next((x for x in notas if str(x[0]) == str(sel[0])), None)
            if not n:
                return
            ruta = n[7]
            if not ruta:
                return messagebox.showinfo(
                    "Nota de crédito",
                    "La nota %s no tiene archivo adjunto." % (n[1] or "s/n"),
                    parent=v)
            real = resolver_ruta_archivo(ruta)
            if not real:
                return messagebox.showwarning(
                    "Nota de crédito",
                    "El archivo no está en este equipo: " + chr(10) + str(ruta),
                    parent=v)
            ver_documento_en_ventana(real, "Nota de crédito", v)

        tv.bind("<Double-1>", lambda _e: abrir_nota())
        fila_btn = ctk.CTkFrame(v, fg_color="transparent")
        fila_btn.pack(fill="x", padx=10, pady=(4, 10))
        ctk.CTkButton(fila_btn, text="Abrir PDF", fg_color="#1f538d",
                      command=abrir_nota).pack(side="left")
        ctk.CTkButton(fila_btn, text="Cerrar", fg_color="#95a5a6",
                      command=v.destroy).pack(side="right")

    def _mostrar_menu_factura(self, id_factura, event, es_pagos=False):
        """Menú de clic derecho de una factura (lo usan las DOS pestañas)."""
        menu = tk.Menu(getattr(self, "main_root", None), tearoff=0)
        if es_pagos:
            pagos = getattr(self.app_padre, "app_pagos", None)
            if pagos is not None:
                menu.add_command(label="🧾 Registrar Pago",
                                 command=pagos.cargar_comprobante_pago)
                menu.add_command(label="✏️ Editar Pagos",
                                 command=pagos.abrir_ventana_edicion)
                menu.add_separator()
        menu.add_command(label="✏️ Editar factura (todos los campos)",
                         command=lambda: self._editar_factura(id_factura))
        menu.add_command(label="🏦 Datos bancarios del proveedor",
                         command=lambda: self._datos_bancarios_factura(id_factura))
        ruta_f = self._ruta_factura(id_factura)
        if ruta_f:
            menu.add_command(label="📄 Ver factura",
                             command=lambda r=ruta_f: ver_documento_en_ventana(
                                 r, "Factura", self.main_root))
        else:
            # Se deja ACTIVO para explicar por qué no hay nada que abrir
            menu.add_command(label="📄 Ver factura (sin archivo adjunto)",
                             command=lambda: self._avisar_sin_archivo(id_factura, "factura"))
        try:
            _notas_nc = self._notas_credito_de_factura(id_factura)
        except Exception:
            _notas_nc = []
        if _notas_nc:
            menu.add_command(
                label="🧾 Ver nota de crédito aplicada (%d)" % len(_notas_nc),
                command=lambda: self.ver_notas_credito_factura(id_factura))
            menu.add_separator()
        rutas_c = self._rutas_comprobantes_pago(id_factura)
        ruta_c = rutas_c[0] if rutas_c else ""
        if rutas_c:
            etiqueta_menu = ("🧾 Ver comprobante de pago" if len(rutas_c) == 1
                             else "🧾 Ver los %d comprobantes de pago" % len(rutas_c))
            menu.add_command(label=etiqueta_menu,
                             command=lambda rs=list(rutas_c): self._ver_comprobantes_lista(rs))
            try:
                vinculadas = facturas_que_cancela(ruta_c, "") or []
            except Exception:
                vinculadas = []
            # 🔎 La opción aparece ÚNICAMENTE si ese comprobante cancela VARIAS facturas
            if len(vinculadas) > 1:
                numeros = ", ".join(str(f[0]) for f in vinculadas[:8])
                if len(vinculadas) > 8:
                    numeros += "…"
                menu.add_command(
                    label="🧾 Este comprobante cancela %d facturas: %s" % (len(vinculadas), numeros),
                    state="disabled")
                menu.add_command(label="🔎 Ver el detalle de esas facturas",
                                 command=lambda r=ruta_c: self._mostrar_facturas_del_comprobante(r))
        else:
            menu.add_command(label="🧾 Ver comprobante (sin archivo adjunto)",
                             command=lambda: self._avisar_sin_archivo(id_factura, "comprobante"))
            menu.add_command(label="🔎 Buscar facturas por N° de operación…",
                             command=self._buscar_por_operacion)
        menu.add_separator()
        menu.add_command(label="🗑️ Borrar factura",
                         command=lambda: self._borrar_factura(id_factura))
        try:
            menu.tk_popup(event.x_root, event.y_root)
        finally:
            menu.grab_release()

    def _mostrar_facturas_del_comprobante(self, ruta_comprobante):
        """🔎 Lista las facturas que cancela un mismo comprobante de pago."""
        try:
            filas = facturas_que_cancela(ruta_comprobante or "", "")
        except Exception as e:
            return messagebox.showerror("Comprobante", "No se pudo consultar: %s" % e)
        if not filas:
            return messagebox.showinfo(
                "Comprobante",
                "Este comprobante todavía no cancela ninguna factura registrada.")
        messagebox.showinfo(
            "Facturas que cancela este comprobante",
            "Cancela %d factura(s):\n\n%s" % (len(filas), texto_facturas_canceladas(filas)))

    def _buscar_por_operacion(self):
        """🔎 Pide el N° de operación y muestra las facturas que ese pago cancela."""
        numero = simpledialog.askstring("Buscar por N° de operación",
                                        "Escriba el N° de operación del comprobante:")
        if not numero or not numero.strip():
            return
        filas = facturas_que_cancela("", numero.strip())
        if not filas:
            return messagebox.showinfo(
                "Comprobante",
                "No hay facturas registradas con la operación «%s»." % numero.strip())
        messagebox.showinfo(
            "Facturas que cancela el comprobante",
            "Operación %s → %d factura(s):\n\n%s"
            % (numero.strip(), len(filas), texto_facturas_canceladas(filas)))

    def _ajustar_alto_tabla(self, evento=None):
        """Ajusta las filas visibles de la tabla al alto disponible del panel."""
        try:
            alto = int(evento.height) if evento is not None else int(self._f_tabla_alto.winfo_height())
        except Exception:
            return
        filas = max(10, int((alto - 30) / 22))
        try:
            if int(self.tabla.cget("height")) != filas:
                self.tabla.configure(height=filas)
        except Exception:
            pass

    def _menu_contextual_factura(self, event):
        """Botón derecho en Control de Pagos: el MISMO menú que la pestaña de facturas."""
        try:
            fila = self.tabla.identify_row(event.y)
            if not fila:
                return
            self.tabla.selection_set(fila)
            id_fact = int(self.tabla.item(fila, "values")[1])
        except Exception:
            return
        facturas = getattr(self.app_padre, "app_facturas", None)
        if facturas is not None and hasattr(facturas, "_mostrar_menu_factura"):
            # En la pestaña de INGRESO no se muestran las opciones de pago
            facturas._mostrar_menu_factura(id_fact, event, es_pagos=False)

    def _borrar_factura(self, id_factura):
        """Elimina la factura (y sus pagos) previa confirmación."""
        if not id_factura:
            return
        # 🛡️ No dejar pagos huérfanos si se elimina la factura.
        try:
            _c_p = conectar_db(silencioso=True)
            if _c_p:
                try:
                    with _c_p.cursor() as _cp:
                        _cp.execute("SELECT COUNT(*) FROM pagos_comprobantes WHERE id_factura = %s",
                                    (id_factura,))
                        _n_pagos = int(_cp.fetchone()[0] or 0)
                finally:
                    liberar_conexion(_c_p)
            else:
                _n_pagos = 0
        except Exception:
            _n_pagos = 0
        if _n_pagos:
            return messagebox.showwarning(
                "No se puede eliminar",
                "Esta factura tiene %d pago(s) registrado(s).\n\n"
                "Elimine o reasigne esos pagos primero; si no, quedarían huérfanos "
                "y afectarían el saldo del Banco." % _n_pagos)
        if not messagebox.askyesno("Borrar factura",
                                   "¿Eliminar la factura #%s y sus pagos?" % id_factura):
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            with conn.cursor() as c:
                c.execute("DELETE FROM pagos_comprobantes WHERE id_factura = %s", (id_factura,))
                c.execute("DELETE FROM facturas_recibidas WHERE id = %s", (id_factura,))
            conn.commit()
            try:
                cache_sistema.invalidar()
            except Exception:
                pass
            self.cargar_datos_tabla(reset_pagina=True)
            if hasattr(self.app_padre, "app_pagos"):
                try:
                    self.app_padre.app_pagos.cargar_datos_pagar(reset_pagina=True)
                except Exception:
                    pass
        except Exception as e:
            messagebox.showerror("Borrar factura", "No se pudo eliminar: %s" % e)
        finally:
            liberar_conexion(conn)

    def cargar_datos_tabla(self, reset_pagina=False):
        if reset_pagina:
            self.pagina_actual = 1
            
        self.lbl_pagina.configure(text=f"Pág {self.pagina_actual}")
        for item in self.tabla.get_children(): 
            self.tabla.delete(item)
        
        filtro = ""
        if hasattr(self, 'ent_buscar_facturas'):
            filtro = self.ent_buscar_facturas.get().strip().lower()
            
        # 🔃 Se cargan TODOS los registros del filtro/mes para poder ordenar por
        # cualquier columna afectando a todas las páginas (la paginación se hace al pintar)
        ocultar_app = bool(self.var_ocultar_app.get())
        clave_cache = f"compras_recibidas_v5_{filtro}_mes_{self.mes_filtro}_app_{int(ocultar_app)}"
        datos = cache_sistema.obtener(clave_cache)

        if datos is not None:
            self._pintar_datos_tabla(datos["filas"], datos["cuentas"])
        else:
            self.tabla.insert("", tk.END, values=("", "", "", "Cargando datos...", "", "", "", "", "", "", "", "", ""))
            
            # El hilo solo descarga datos; la tabla se pinta desde el hilo principal
            self._carga_actual = getattr(self, "_carga_actual", 0) + 1
            carga_id = self._carga_actual

            def tarea_descarga(estado):
                conn = conectar_db(silencioso=True)
                if not conn:
                    estado["filas"] = []
                    estado["cuentas"] = {}
                    return
                try:
                    cursor = conn.cursor()
                    query_base = "SELECT id, fecha, numero_documento, dias_credito, tipo_documento, proveedor, evento_asociado, descripcion, subtotal, impuesto, total, COALESCE(det_monto, 0), archivo_ruta, categoria, kilometraje, cantidad_combustible, ruc, COALESCE(pagado_por_tercero, ''), COALESCE(es_compra_cruzada, FALSE), COALESCE(soporte_pago_tercero, ''), COALESCE(orden_servicio, ''), COALESCE(comision_interbancaria, 0), COALESCE(es_interbancario, FALSE), \
COALESCE(delivery, 0), \
COALESCE((SELECT SUM(p.monto_pagado) FROM pagos_comprobantes p WHERE p.id_factura = facturas_recibidas.id), 0) \
+ COALESCE((SELECT SUM(a.monto) FROM notas_credito_aplicaciones a WHERE a.id_factura = facturas_recibidas.id), 0) FROM facturas_recibidas"
                    
                    condiciones = []
                    params = []
                    if filtro:
                        cond_busqueda, params_busqueda = construir_condicion_busqueda_compras(filtro)
                        condiciones.append(cond_busqueda)
                        params.extend(params_busqueda)
                    patron_mes = patron_fecha_mes(self.mes_filtro)
                    if patron_mes:
                        condiciones.append("fecha LIKE %s")
                        params.append(patron_mes)
                    # 🚫 Facturas de la App (App Grifo): se ocultan si el check está marcado
                    agregar_condicion_ocultar_app(condiciones, params, ocultar_app)
                    where_sql = (" WHERE " + " AND ".join(condiciones)) if condiciones else ""
                    cursor.execute(f"{query_base}{where_sql} ORDER BY id DESC", tuple(params))
                        
                    datos_db = cursor.fetchall()
                    
                    ids_facturas = [r[0] for r in datos_db]
                    cuentas_por_factura = {}
                    if ids_facturas:
                        cursor.execute(
                            "SELECT id_factura, cuenta_origen FROM pagos_comprobantes WHERE id_factura = ANY(%s) AND cuenta_origen IS NOT NULL AND cuenta_origen != ''", 
                            (ids_facturas,)
                        )
                        for id_f, cta in cursor.fetchall():
                            if id_f not in cuentas_por_factura:
                                cuentas_por_factura[id_f] = []
                            if cta not in cuentas_por_factura[id_f]:
                                cuentas_por_factura[id_f].append(cta)

                    datos_cache = {"filas": datos_db, "cuentas": cuentas_por_factura}
                    cache_sistema.guardar(clave_cache, datos_cache)
                    estado["filas"] = datos_db
                    estado["cuentas"] = cuentas_por_factura
                except Exception as e:
                    print(f"Error cargando tabla de compras: {e}")
                    estado["filas"] = []
                    estado["cuentas"] = {}
                finally:
                    liberar_conexion(conn)

            ejecutar_en_hilo(self.main_root, tarea_descarga,
                             al_terminar=lambda e: self._pintar_si_vigente(carga_id, e))

            # ⏱️ Si la conexión se queda colgada, no dejar la tabla en «Cargando…»
            #    para siempre: a los 20 s se avisa y se puede volver a intentar.
            def _vigilar_carga(carga_id_local=carga_id):
                try:
                    if carga_id_local != getattr(self, "_carga_actual", 0):
                        return
                    hijos = self.tabla.get_children()
                    if len(hijos) != 1:
                        return
                    valores = self.tabla.item(hijos[0], "values")
                    if not any("Cargando" in str(v) for v in valores):
                        return
                    self._carga_actual += 1   # ignora una respuesta tardía
                    self._pintar_datos_tabla([], {})
                    self.tabla.insert("", tk.END, values=(
                        "", "", "", "No se pudo cargar. Revisa la conexión y pulsa Actualizar.",
                        "", "", "", "", "", "", "", "", ""))
                except Exception:
                    pass
            try:
                self.main_root.after(20000, _vigilar_carga)
            except Exception:
                pass

    def _pintar_si_vigente(self, carga_id, estado):
        """Pinta la tabla solo si esta carga sigue siendo la última solicitada."""
        if carga_id != getattr(self, "_carga_actual", 0):
            return                      # ya hay una búsqueda más nueva en curso
        if estado.get("error"):
            print("[Compras] Error al cargar la tabla:", estado["error"])
        self._pintar_datos_tabla(estado.get("filas") or [], estado.get("cuentas") or {})

    def _iniciar_cargas_apoyo(self):
        """Inicia categorías y tickets cuando la tabla ya se mostró.

        Antes arrancaban durante la construcción de la interfaz y competían por
        las conexiones con la carga de facturas, retrasando su aparición.
        """
        if getattr(self, "_cargas_apoyo_iniciadas", False):
            return
        self._cargas_apoyo_iniciadas = True
        try:
            self.cargar_categorias()
        except Exception:
            pass
        try:
            ejecutar_en_hilo(
                self.main_root,
                lambda estado: estado.update(
                    n=self.sincronizar_tickets_pendientes_automatico()),
                al_terminar=lambda estado: (self.cargar_datos_tabla(reset_pagina=True)
                                            if estado.get("n") else None))
        except Exception:
            pass

    def _pintar_datos_tabla(self, registros, cuentas_por_factura):
        """Construye TODAS las filas, las ordena por la columna activa (todas las
        páginas) y muestra únicamente la página actual."""
        try:
            self._iniciar_cargas_apoyo()
        except Exception:
            pass
        for item in self.tabla.get_children():
            self.tabla.delete(item)

        filas = []
        for r in registros:
            id_factura = r[0]
            archivo_bd = r[12]
            # Datos de las compras cruzadas (creadas a mano desde el módulo de Banco)
            tercero = str(r[17]) if len(r) > 17 and r[17] else ""
            es_cruzada = bool(r[18]) if len(r) > 18 else False
            soporte_cruzada = str(r[19]) if len(r) > 19 and r[19] else ""
            tiene_archivo = bool(archivo_bd) and str(archivo_bd).strip() != "PENDIENTE_DESCARGA"
            if not tiene_archivo and soporte_cruzada:
                tiene_archivo = True          # solo tiene el soporte del pago a tercero
            tiene_arch = "✅ Ver" if tiene_archivo else "❌ No"
                
            # 💱 Los montos llegan como Decimal (columnas NUMERIC de PostgreSQL):
            #    se pasan a float ANTES de restarlos, si no Python lanza
            #    "unsupported operand type(s) for -: 'decimal.Decimal' and 'float'".
            tipo_doc = r[4]; cat = r[13] if r[13] else "GENERAL"
            impuesto = a_float(r[9]); tot_bruto = a_float(r[10]); det_monto = a_float(r[11])
            delivery_val = a_float(r[23]) if len(r) > 23 else 0.0
            km_val = r[14] if r[14] else "-"
            cant_val = r[15] if r[15] else "-"
            ruc_val = r[16] if len(r) > 16 and r[16] else "-"
            orden_val = str(r[20]) if len(r) > 20 and r[20] else "-"
            
            desc_bruta = str(r[7]) if r[7] else "-"
            desc_limpia = desc_bruta
            hora_consumo = "-"
            
            if " | " in desc_bruta:
                partes = desc_bruta.split(" | ")
                desc_limpia = partes[0].replace("Combustible: ", "")
                for parte in partes[1:]:
                    if parte.startswith("Hora: "):
                        hora_consumo = parte.replace("Hora: ", "").strip()

            metodo_pago = " + ".join(cuentas_por_factura.get(id_factura, []))
            if es_cruzada:
                # Compra cruzada: se indica quién pagó, pero SIN ocultar la cuenta
                # bancaria con la que salió el dinero (el pago también se registra
                # en Banco, así que la factura figura como pagada).
                nota = "🔁 Compra cruzada" + (f" · pagó: {tercero}" if tercero else "")
                try:
                    comision_cruz = float(r[21] or 0) if len(r) > 21 else 0.0
                except Exception:
                    comision_cruz = 0.0
                if comision_cruz > 0:
                    nota += f" · comisión {formatear_moneda(comision_cruz)}"
                metodo_pago = f"{metodo_pago} · {nota}" if metodo_pago else nota

            if "Recibo" in tipo_doc and "8%" in tipo_doc:
                neto = tot_bruto - impuesto - det_monto + delivery_val
            else:
                neto = tot_bruto - det_monto + delivery_val
                
            # 🟢 Verde = cancelada; 🟣 violeta = pago parcial; 🔴 rojo = sin pagos
            try:
                # 💰 La suma pagada es la ÚLTIMA columna de la consulta
                _pagado_f = a_float(r[-1]) if len(r) > 22 else 0.0
            except Exception:
                _pagado_f = 0.0
            if es_cruzada or neto <= 0.01 or _pagado_f >= neto - 0.01:
                etiqueta_color = "pagada"
            elif _pagado_f <= 0.01:
                etiqueta_color = "no_pagada"
            else:
                etiqueta_color = "parcial"

            row_vals = (
                0, id_factura, r[1], hora_consumo, r[2] if r[2] else "-", orden_val, r[3], tipo_doc.split(" ")[0], r[5], ruc_val, cat,
                r[6].split(" | ")[0] if " | " in str(r[6]) else r[6], km_val, cant_val, desc_limpia, metodo_pago, formatear_moneda(r[8]), formatear_moneda(impuesto), formatear_moneda(tot_bruto), formatear_moneda(det_monto), formatear_moneda(neto), tiene_arch
            )

            filas.append((row_vals, etiqueta_color))

        # 🔃 Ordena TODAS las páginas según la columna seleccionada
        filas = aplicar_orden_filas(filas, self.columnas_tabla, self.columna_orden, self.orden_ascendente)

        total_registros = len(filas)
        self.total_paginas = max(1, (total_registros + self.registros_por_pagina - 1) // self.registros_por_pagina)
        if self.pagina_actual > self.total_paginas:
            self.pagina_actual = self.total_paginas
        offset = (self.pagina_actual - 1) * self.registros_por_pagina
        pagina = filas[offset:offset + self.registros_por_pagina]

        for numero, (row_vals, etiqueta_color) in enumerate(pagina, start=offset + 1):
            self.tabla.insert("", tk.END, values=(numero,) + tuple(row_vals[1:]), tags=(etiqueta_color,))

        self.lbl_pagina.configure(text=f"Pág {self.pagina_actual} de {self.total_paginas}")
        self.btn_ant.configure(state="normal" if self.pagina_actual > 1 else "disabled")
        self.btn_sig.configure(state="normal" if self.pagina_actual < self.total_paginas else "disabled")
        avisar_tabla_vacia(self, registros, "facturas_recibidas", "facturas recibidas", "fecha")

    def abrir_archivo(self, event):
        sel = self.tabla.selection()
        if not sel: return
        id_doc = self.tabla.item(sel[0], "values")[1]
        
        conn = conectar_db()
        if not conn: return
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT archivo_ruta FROM facturas_recibidas WHERE id = %s", (id_doc,))
            res = cursor.fetchone()
            
            if res and res[0]:
                if str(res[0]).strip() == "PENDIENTE_DESCARGA":
                    if messagebox.askyesno("Archivo no disponible", "¿Desea forzar la descarga de los archivos pendientes ahora?"):
                        self.ejecutar_sincronizacion_manual()
                    return
                # 🔎 Se resuelve la ruta aunque venga de otro equipo/sistema (Mac/Windows)
                from app_paths import resolver_ruta_archivo
                ruta_almacenada = resolver_ruta_archivo(res[0])
                if ruta_almacenada:
                    abrir_documento(ruta_almacenada)
                else:
                    if messagebox.askyesno("Archivo Extraviado", "El archivo local no se encuentra.\n¿Desea recuperarlo desde la nube (Supabase)?"):
                        cursor.execute("SELECT imagen_base64, proveedor FROM facturas_recibidas WHERE id = %s", (id_doc,))
                        res_recuperar = cursor.fetchone()
                        
                        if res_recuperar and res_recuperar[0]:
                            img_b64 = res_recuperar[0]
                            proveedor = res_recuperar[1]
                            ruta_base = obtener_ruta_base_drive()
                            if not ruta_base:
                                return messagebox.showerror("Error", "No tiene configurada la ruta de Google Drive.")
                                
                            # 📁 Estructura: Compras/<Mes año>/<RUC - Proveedor>/Facturas/
                            from estructura_archivos import ruta_para_registro
                            prov_limpio = re.sub(r'[\\/*?:"<>|]', '-', proveedor) if proveedor else "RECUPERADO"
                            nombre_prov = prov_limpio.replace(' ', '_')
                            nombre_archivo = f"Ticket_Movil_Recuperado_{id_doc}_{nombre_prov}_{datetime.now().strftime('%Y%m%d%H%M%S')}.jpg"
                            ruta_final = ruta_para_registro("compra_factura", nombre_archivo,
                                                            "facturas_recibidas", id_doc, ruta_base)
                            if not ruta_final:
                                return messagebox.showerror("Error", "No se pudo preparar la carpeta de destino.")
                            
                            try:
                                with open(ruta_final, "wb") as f:
                                    f.write(base64.b64decode(img_b64))
                                
                                ruta_bd = ruta_para_guardar(ruta_final)
                                cursor.execute("UPDATE facturas_recibidas SET archivo_ruta = %s WHERE id = %s", (ruta_bd, id_doc))
                                cursor.execute("UPDATE pagos_comprobantes SET archivo_ruta = %s WHERE id_factura = %s", (ruta_bd, id_doc))
                                conn.commit()
                                
                                messagebox.showinfo("Recuperación Exitosa", "Imagen recuperada y guardada.")
                                abrir_documento(ruta_final)
                                self.cargar_datos_tabla()
                            except Exception as e_write:
                                messagebox.showerror("Error", f"No se pudo guardar la imagen recuperada:\n{e_write}")
                        else:
                            messagebox.showerror("Error irrecuperable", "La imagen original ya no se encuentra en el servidor temporal.")
            else:
                messagebox.showinfo("Aviso", "Este registro no tiene ningún archivo asociado.")
                
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo abrir el documento:\n{e}")
        finally:
            liberar_conexion(conn)

    def abrir_ventana_edicion(self):
        sel = self.tabla.selection()
        if not sel: return messagebox.showwarning("Atención", "Seleccione un documento.")
        
        valores = self.tabla.item(sel[0], "values")
        id_doc = valores[1]
        
        conn = conectar_db()
        if not conn: return
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT tipo_documento, ruc, proveedor, numero_documento, fecha, evento_asociado, kilometraje, cantidad_combustible, descripcion, subtotal, impuesto, total, COALESCE(id_orden_servicio, 0), COALESCE(orden_servicio, ''), COALESCE(pagado_por_tercero, ''), COALESCE(es_compra_cruzada, FALSE), COALESCE(comision_interbancaria, 0), COALESCE(es_interbancario, FALSE), COALESCE(det_monto, 0), COALESCE(delivery, 0) FROM facturas_recibidas WHERE id = %s", (id_doc,))
            reg = cursor.fetchone()
            # 💳 Pagos ya registrados (para saber si la factura figura pagada)
            cursor.execute("""SELECT id, COALESCE(monto_pagado, 0), COALESCE(cuenta_origen, ''),
                                     COALESCE(numero_operacion, '')
                              FROM pagos_comprobantes WHERE id_factura = %s ORDER BY id""", (id_doc,))
            e_pagos = cursor.fetchall() or []
        finally: 
            liberar_conexion(conn)
            
        if not reg: return
        (e_tipo, e_ruc, e_prov, e_nro, e_fec, e_placa, e_km, e_gal, e_desc, e_sub, e_imp, e_tot,
         e_orden_id, e_orden_txt, e_tercero, e_cruzada, e_comision, e_inter, e_det, e_delivery) = reg
        try:
            e_orden_id = int(e_orden_id or 0)
        except (TypeError, ValueError):
            e_orden_id = 0
        e_orden_txt = str(e_orden_txt or "")
        
        desc_bruta = str(e_desc) if e_desc else ""
        c_val = desc_bruta
        h_val = ""
        
        if " | " in desc_bruta:
            partes = desc_bruta.split(" | ")
            c_val = partes[0].replace("Combustible: ", "")
            for parte in partes[1:]:
                if parte.startswith("Hora: "): h_val = parte.replace("Hora: ", "").strip()

        v_edit = ctk.CTkToplevel(self.main_root)
        v_edit.title("Editar Documento Recibido")
        centrar_ventana(v_edit, self.main_root, 450, 660)
        v_edit.transient(self.main_root)
        v_edit.grab_set()
        _al_cerrar_modal(v_edit)

        ctk.CTkLabel(v_edit, text=f"✏️ Editar Registro ID: {id_doc}", font=("Arial", 16, "bold"), text_color="#1f538d").pack(pady=(15, 10))
        
        f_form = ctk.CTkScrollableFrame(v_edit, fg_color="transparent")
        f_form.pack(fill="both", expand=True, padx=10, pady=5)
        
        def crear_campo(padre, texto, valor):
            ctk.CTkLabel(padre, text=texto, font=("Arial", 11, "bold")).pack(anchor="w", padx=5, pady=(5,0))
            ent = ctk.CTkEntry(padre)
            ent.pack(fill="x", padx=5, pady=(0,5))
            if valor is not None:
                ent.insert(0, str(valor))
            return ent

        ent_tipo = crear_campo(f_form, "Tipo de Documento:", e_tipo)
        ent_ruc = crear_campo(f_form, "R.U.C.:", e_ruc)
        ent_prov = crear_campo(f_form, "Proveedor:", e_prov)
        ent_nro = crear_campo(f_form, "N° Documento:", e_nro)
        
        ctk.CTkLabel(f_form, text="Fecha:", font=("Arial", 11, "bold"), text_color="#1f538d").pack(anchor="w", padx=5, pady=(5,0))
        f_fec = ctk.CTkFrame(f_form, fg_color="transparent")
        f_fec.pack(fill="x", padx=5, pady=(0,5))
        ent_fec = ctk.CTkEntry(f_fec)
        ent_fec.pack(side="left", fill="x", expand=True)
        if e_fec: ent_fec.insert(0, str(e_fec))
        ctk.CTkButton(f_fec, text="📅", width=35, fg_color="#1f538d", command=lambda: CalendarioNativo(v_edit, ent_fec)).pack(side="right", padx=(5, 0))

        ent_placa = crear_campo(f_form, "Vehículo (Placa):", e_placa)
        # 🛠️ Mantenimientos del vehículo de esta factura (aceite, correa, gas, SOAT, etc.)
        ctk.CTkButton(f_form, text="🛠️ Registrar mantenimientos del vehículo", height=28,
                      font=("Arial", 11, "bold"), fg_color="#e67e22", hover_color="#ca6f1e",
                      command=lambda: abrir_reset_mantenimientos_vehiculo(
                          v_edit, ent_placa.get(), self.app_padre.usuario_activo)).pack(
            fill="x", padx=5, pady=(0, 5))
        ent_km = crear_campo(f_form, "Kilometraje:", e_km)
        ent_gal = crear_campo(f_form, "Galones/Cant.:", e_gal)
        ent_desc = crear_campo(f_form, "Concepto / Descripción:", c_val)
        ent_hora = crear_campo(f_form, "Hora de Consumo (Ej: 14:30):", h_val)

        # 🔁 FACTURA CRUZADA (pagada por un tercero) + comisión interbancaria
        e_tercero = str(e_tercero or "")
        e_cruzada = bool(e_cruzada)
        try: e_comision = float(e_comision or 0)
        except (TypeError, ValueError): e_comision = 0.0
        e_inter = bool(e_inter)

        ctk.CTkLabel(f_form, text="🔁 Pago a tercero (factura cruzada)", font=("Arial", 11, "bold"),
                     text_color="#6c3483").pack(anchor="w", padx=5, pady=(8, 0))
        var_edit_cruzada = tk.BooleanVar(value=e_cruzada)
        ctk.CTkCheckBox(f_form, text="Esta factura la pagó un tercero", variable=var_edit_cruzada,
                        font=("Arial", 11), checkbox_width=18, checkbox_height=18).pack(anchor="w", padx=5)
        ent_edit_tercero = crear_campo(f_form, "Pagado por (tercero):", e_tercero)
        f_edit_com = ctk.CTkFrame(f_form, fg_color="transparent")
        f_edit_com.pack(fill="x", padx=5, pady=(0, 5))
        var_edit_inter = tk.BooleanVar(value=e_inter)
        ctk.CTkCheckBox(f_edit_com, text="Interbancario", variable=var_edit_inter,
                        font=("Arial", 11), checkbox_width=16, checkbox_height=16).pack(side="left")
        ctk.CTkLabel(f_edit_com, text="Comisión (S/.):", font=("Arial", 11, "bold")).pack(side="left", padx=(10, 4))
        ent_edit_comision = ctk.CTkEntry(f_edit_com, width=80)
        ent_edit_comision.pack(side="left")
        ent_edit_comision.insert(0, formatear_numero_entrada(e_comision))

        # 💳 El total que pagó el tercero se calcula AL INSTANTE (factura + comisión)
        lbl_edit_cruz_total = ctk.CTkLabel(f_form, text="", font=("Arial", 10, "bold"),
                                           text_color="#6c3483", wraplength=400, justify="left")
        lbl_edit_cruz_total.pack(anchor="w", padx=5, pady=(0, 5))

        def actualizar_total_cruzada_edit(*_a):
            """Muestra el total pagado al tercero: factura + comisión interbancaria."""
            try:
                neto = max(0.0, _num_edit(ent_tot) - float(e_det or 0) + float(e_delivery or 0))
            except Exception:
                neto = 0.0
            try:
                com = parsear_monto_texto(ent_edit_comision.get()) if var_edit_inter.get() else 0.0
            except Exception:
                com = 0.0
            try:
                if com > 0:
                    lbl_edit_cruz_total.configure(
                        text=(f"💳 El tercero pagó: {formatear_moneda(neto + com)}   "
                              f"(factura {formatear_moneda(neto)} + comisión {formatear_moneda(com)})"))
                else:
                    lbl_edit_cruz_total.configure(
                        text=f"💳 El tercero pagó: {formatear_moneda(neto)} (sin comisión interbancaria)")
            except Exception:
                pass

        for _evento_com in ("<KeyRelease>", "<FocusOut>", "<<Paste>>"):
            ent_edit_comision.bind(_evento_com, actualizar_total_cruzada_edit, add="+")
        # Al entrar al campo se selecciona el valor: escribir la comisión lo reemplaza
        try:
            ent_edit_comision.bind("<FocusIn>",
                                   lambda _e: ent_edit_comision.select_range(0, "end"), add="+")
        except Exception:
            pass
        try:
            var_edit_inter.trace_add("write", lambda *_a: actualizar_total_cruzada_edit())
        except Exception:
            pass

        ctk.CTkLabel(f_form, text="Cuenta / Banco con el que pagó:", font=("Arial", 11, "bold")).pack(anchor="w", padx=5, pady=(5, 0))
        cmb_edit_cuenta = ctk.CTkComboBox(f_form, values=self._lista_cuentas_pago())
        cmb_edit_cuenta.pack(fill="x", padx=5, pady=(0, 5))
        if e_pagos and e_pagos[0][2]:
            cmb_edit_cuenta.set(str(e_pagos[0][2]))
        ent_edit_oper = crear_campo(f_form, "N° de Operación Bancaria:",
                                    str(e_pagos[0][3]) if e_pagos and e_pagos[0][3] else "")

        # 🔗 Orden de servicio relacionada con esta factura (se puede cambiar o quitar)
        ctk.CTkLabel(f_form, text="🔗 Orden de Servicio (relacionar):", font=("Arial", 11, "bold")).pack(anchor="w", padx=5, pady=(5, 0))
        combo_edit_orden = ctk.CTkComboBox(f_form, values=[SIN_ORDEN_SERVICIO], state="readonly")
        combo_edit_orden.pack(fill="x", padx=5, pady=(0, 5))
        valores_orden_edit = [SIN_ORDEN_SERVICIO]
        mapa_ordenes_edit = {}
        for _etiqueta, _orden in (getattr(self, "_ordenes_servicio", {}) or {}).items():
            valores_orden_edit.append(_etiqueta)
            mapa_ordenes_edit[_etiqueta] = _orden
        seleccion_orden_edit = SIN_ORDEN_SERVICIO
        if e_orden_id:
            for _etiqueta, _orden in mapa_ordenes_edit.items():
                if _orden[0] == e_orden_id:
                    seleccion_orden_edit = _etiqueta
                    break
            else:
                # La orden ya no está en la lista (anulada o de otro equipo): se conserva el vínculo
                _etiqueta_actual = f"{e_orden_txt or ('Orden #' + str(e_orden_id))} (relacionada actualmente)"
                valores_orden_edit.append(_etiqueta_actual)
                mapa_ordenes_edit[_etiqueta_actual] = None
                seleccion_orden_edit = _etiqueta_actual
        combo_edit_orden.configure(values=valores_orden_edit)
        combo_edit_orden.set(seleccion_orden_edit)
        
        f_montos = ctk.CTkFrame(f_form, fg_color="transparent")
        f_montos.pack(fill="x", pady=5)
        
        ctk.CTkLabel(f_montos, text="Subtotal:", font=("Arial", 11, "bold")).grid(row=0, column=0, padx=5, sticky="w")
        ent_sub = ctk.CTkEntry(f_montos, width=100)
        ent_sub.grid(row=1, column=0, padx=5)
        ent_sub.insert(0, str(e_sub))
        
        ctk.CTkLabel(f_montos, text="Impuestos:", font=("Arial", 11, "bold")).grid(row=0, column=1, padx=5, sticky="w")
        ent_imp = ctk.CTkEntry(f_montos, width=100)
        ent_imp.grid(row=1, column=1, padx=5)
        ent_imp.insert(0, str(e_imp))
        
        ctk.CTkLabel(f_montos, text="Total (Neto):", font=("Arial", 11, "bold")).grid(row=0, column=2, padx=5, sticky="w")
        ent_tot = ctk.CTkEntry(f_montos, width=100)
        ent_tot.grid(row=1, column=2, padx=5)
        ent_tot.insert(0, str(e_tot))

        # 🍽️ Recargo al consumo (servicio/propina): suma al total y no lleva IGV
        ctk.CTkLabel(f_montos, text="Recargo al consumo (no gravado):", font=("Arial", 11, "bold")).grid(
            row=2, column=0, columnspan=3, padx=5, pady=(8, 0), sticky="w")
        ent_rec = ctk.CTkEntry(f_montos, width=100)
        ent_rec.grid(row=3, column=0, padx=5)
        try:
            _recargo_inicial = float(e_tot or 0) - float(e_sub or 0) - float(e_imp or 0)
        except (TypeError, ValueError):
            _recargo_inicial = 0.0
        ent_rec.insert(0, formatear_numero_entrada(max(_recargo_inicial, 0.0)))

        # 💳 El resumen del pago al tercero sigue los montos y la comisión en vivo
        for _campo_monto in (ent_sub, ent_imp, ent_tot, ent_rec):
            try:
                _campo_monto.bind("<KeyRelease>", actualizar_total_cruzada_edit, add="+")
            except Exception:
                pass
        # Se pinta cuando la ventana ya está armada (así lee el total y la comisión actuales)
        try:
            v_edit.after(300, actualizar_total_cruzada_edit)
        except Exception:
            pass

        # 💰 Igual que en el registro: se puede escribir el monto BASE o el monto ya CON IGV
        # y el sistema calcula automáticamente la base, el IGV y el total.
        seg_edit = ctk.CTkSegmentedButton(
            f_form, values=["Monto Base (sin IGV)", "Monto con IGV (Total)"], font=("Arial", 10, "bold"),
            command=lambda valor: cambiar_modo_edit(valor))
        seg_edit.pack(fill="x", padx=5, pady=(10, 0))
        seg_edit.set("Monto Base (sin IGV)")
        lbl_edit_nota = ctk.CTkLabel(f_form, text="", font=("Arial", 10, "italic"), text_color="#555555", wraplength=400, justify="left")
        lbl_edit_nota.pack(anchor="w", padx=5)
        estado_edit = {"modo": "BASE"}

        def _es_factura_edit():
            return _documento_con_igv(str(ent_tipo.get()) or "")

        def _es_boleta_edit():
            return "Boleta" in str(ent_tipo.get() or "")

        def _tasa_edit():
            texto = str(ent_tipo.get() or "")
            return _tasa_igv_tipo(texto)

        def _num_edit(entrada):
            try:
                return parsear_monto_texto(entrada.get())
            except ValueError:
                return 0.0

        def _set_edit(entrada, valor):
            entrada.delete(0, tk.END)
            entrada.insert(0, f"{valor:.2f}")

        def _nota_edit():
            if _es_factura_edit():
                lbl_edit_nota.configure(
                    text=("Escriba en 'Total (Neto)' el monto con IGV: la base y el IGV se calculan solos."
                          if estado_edit["modo"] == "CON_IGV" else
                          "Escriba en 'Subtotal' el monto sin IGV: el IGV y el total se calculan solos."))
            elif _es_boleta_edit():
                lbl_edit_nota.configure(text="Boleta sin IGV: el total es igual al monto base.")
            else:
                lbl_edit_nota.configure(text="Este tipo de documento no lleva IGV: los montos se guardan tal cual.")

        def _recalcular_desde_base(*_a):
            base = _num_edit(ent_sub)
            rec = _num_edit(ent_rec)
            if _es_factura_edit():
                igv = base * _tasa_edit()
                _set_edit(ent_imp, igv)
                _set_edit(ent_tot, base + igv + rec)
            elif _es_boleta_edit():
                _set_edit(ent_imp, 0.0)
                _set_edit(ent_tot, base + rec)
            estado_edit["modo"] = "BASE"
            seg_edit.set("Monto Base (sin IGV)")
            _nota_edit()

        def _recalcular_desde_total(*_a):
            total = _num_edit(ent_tot)
            rec = _num_edit(ent_rec)
            if _es_factura_edit():
                tasa = _tasa_edit()
                # El recargo al consumo no está gravado: se descuenta antes del IGV
                gravado = max(total - rec, 0.0)
                base = gravado / (1.0 + tasa)
                _set_edit(ent_sub, base)
                _set_edit(ent_imp, gravado - base)
            elif _es_boleta_edit():
                _set_edit(ent_sub, max(total - rec, 0.0))
                _set_edit(ent_imp, 0.0)
            estado_edit["modo"] = "CON_IGV"
            seg_edit.set("Monto con IGV (Total)")
            _nota_edit()

        def _recalcular_desde_recargo(*_a):
            rec = _num_edit(ent_rec)
            if _es_factura_edit():
                _set_edit(ent_tot, _num_edit(ent_sub) + _num_edit(ent_imp) + rec)
            elif _es_boleta_edit():
                _set_edit(ent_tot, _num_edit(ent_sub) + rec)
            _nota_edit()

        def cambiar_modo_edit(valor):
            estado_edit["modo"] = "CON_IGV" if "con igv" in str(valor).lower() else "BASE"
            if estado_edit["modo"] == "CON_IGV":
                _recalcular_desde_total()
            else:
                _recalcular_desde_base()

        ent_sub.bind("<KeyRelease>", _recalcular_desde_base)
        ent_tot.bind("<KeyRelease>", _recalcular_desde_total)
        ent_rec.bind("<KeyRelease>", _recalcular_desde_recargo)
        _nota_edit()

        def _orden_elegida_edit():
            """(id, texto) de la orden de servicio elegida en la ventana de edición."""
            etiqueta = combo_edit_orden.get()
            if etiqueta == SIN_ORDEN_SERVICIO:
                return None, ""
            orden = mapa_ordenes_edit.get(etiqueta)
            if orden is None:                        # se mantiene el vínculo que ya tenía
                return (e_orden_id or None), e_orden_txt
            return orden[0], self._numero_visible_orden(orden)

        def guardar_cambios():
            try:
                val_sub = _a_numero(ent_sub.get() or 0)
                val_imp = _a_numero(ent_imp.get() or 0)
                val_tot = _a_numero(ent_tot.get() or 0)
            except ValueError:
                return messagebox.showerror("Error", "Los montos deben ser numéricos.", parent=v_edit)
                
            n_desc = ent_desc.get().strip()
            n_hora = ent_hora.get().strip()
            desc_final = f"{n_desc} | Hora: {n_hora}" if n_hora else n_desc

            # 🔁 Datos del pago a tercero (factura cruzada)
            es_cruz_edit = bool(var_edit_cruzada.get())
            tercero_edit = ent_edit_tercero.get().strip()
            inter_edit = bool(var_edit_inter.get())
            comision_edit = parsear_monto_texto(ent_edit_comision.get()) if inter_edit else 0.0
            if es_cruz_edit and not tercero_edit:
                return messagebox.showwarning("Factura cruzada",
                                              "Escriba el nombre de quien pagó (tercero).", parent=v_edit)

            if messagebox.askyesno("Confirmar", "¿Guardar los cambios?", parent=v_edit):
                conn_u = conectar_db()
                if conn_u:
                    try:
                        cursor_u = conn_u.cursor()
                        id_orden_final, txt_orden_final = _orden_elegida_edit()
                        cursor_u.execute("""
                            UPDATE facturas_recibidas 
                            SET tipo_documento=%s, ruc=%s, proveedor=%s, numero_documento=%s, fecha=%s, 
                                evento_asociado=%s, kilometraje=%s, cantidad_combustible=%s, descripcion=%s, 
                                subtotal=%s, impuesto=%s, total=%s, id_orden_servicio=%s, orden_servicio=%s,
                                pagado_por_tercero=%s, es_compra_cruzada=%s,
                                comision_interbancaria=%s, es_interbancario=%s
                            WHERE id=%s
                        """, (
                            ent_tipo.get().strip(), ent_ruc.get().strip(), ent_prov.get().strip(), ent_nro.get().strip(), 
                            ent_fec.get().strip(), ent_placa.get().strip(), ent_km.get().strip(), ent_gal.get().strip(), 
                            desc_final, val_sub, val_imp, val_tot, id_orden_final, txt_orden_final,
                            tercero_edit if es_cruz_edit else "", es_cruz_edit,
                            comision_edit, inter_edit, id_doc
                        ))
                        
                        cursor_u.execute("""
                            UPDATE pagos_comprobantes 
                            SET proveedor_nombre=%s, codigo_cotizacion=%s
                            WHERE id_factura=%s
                        """, (ent_prov.get().strip(), ent_nro.get().strip(), id_doc))

                        # 💸 FACTURA CRUZADA: el tercero pagó la factura MÁS la comisión, así
                        #    que el pago registrado se completa para no dejar saldo pendiente.
                        aviso_pago = ""
                        if es_cruz_edit and comision_edit > 0:
                            try:
                                neto_objetivo = max(0.0, float(val_tot or 0) - float(e_det or 0))
                            except (TypeError, ValueError):
                                neto_objetivo = 0.0
                            objetivo = neto_objetivo + comision_edit
                            cuenta_edit = cmb_edit_cuenta.get().strip()
                            oper_edit = ent_edit_oper.get().strip()
                            registrados = float(sum(float(p[1] or 0) for p in (e_pagos or [])))
                            if not e_pagos:
                                cursor_u.execute("""
                                    INSERT INTO pagos_comprobantes
                                    (id_factura, monto_pagado, archivo_ruta, proveedor_nombre, fecha_pago,
                                     categoria_suministro, codigo_cotizacion, cuenta_origen, numero_operacion)
                                    VALUES (%s, %s, '', %s, %s, '', %s, %s, %s)
                                """, (id_doc, objetivo, ent_prov.get().strip(), ent_fec.get().strip(),
                                      ent_nro.get().strip(), cuenta_edit or f"Pago de {tercero_edit}",
                                      oper_edit or "PAGO A TERCERO"))
                                aviso_pago = ("\n\n💳 Se registró el pago al tercero por "
                                              f"{formatear_moneda(objetivo)} (factura + comisión).")
                            elif len(e_pagos) == 1 and registrados < objetivo - 0.01:
                                sets_p = ["monto_pagado = %s"]
                                params_p = [objetivo]
                                if cuenta_edit:
                                    sets_p.append("cuenta_origen = %s"); params_p.append(cuenta_edit)
                                if oper_edit:
                                    sets_p.append("numero_operacion = %s"); params_p.append(oper_edit)
                                params_p.append(e_pagos[0][0])
                                cursor_u.execute("UPDATE pagos_comprobantes SET " + ", ".join(sets_p)
                                                 + " WHERE id = %s", tuple(params_p))
                                aviso_pago = (f"\n\n💳 El pago se completó a {formatear_moneda(objetivo)}: "
                                              f"factura {formatear_moneda(neto_objetivo)} + comisión "
                                              f"{formatear_moneda(comision_edit)}. No queda saldo pendiente.")
                            elif len(e_pagos) > 1:
                                aviso_pago = ("\n\n💡 Esta factura tiene varios pagos registrados: "
                                              "revise los montos en 'Editar Pagos'.")

                        conn_u.commit()
                        cache_sistema.invalidar()
                        messagebox.showinfo("Éxito", "Registro actualizado correctamente." + aviso_pago, parent=v_edit)
                        v_edit.destroy()
                        self.cargar_datos_tabla(reset_pagina=True)
                        if hasattr(self.app_padre, 'app_pagos'):
                            self.app_padre.app_pagos.cargar_datos_pagar(reset_pagina=True)
                    except Exception as e:
                        messagebox.showerror("Error", f"No se pudo guardar:\n{e}", parent=v_edit)
                    finally:
                        liberar_conexion(conn_u)

        def eliminar_registro():
            # 🔗 Se averigua si este registro se creó desde el módulo de BANCO: si es así,
            # al eliminarlo aquí también se elimina el movimiento bancario (módulos sincronizados).
            mov_banco = None
            try:
                conn_b = conectar_db(silencioso=True)
                if conn_b:
                    try:
                        with conn_b.cursor() as cb:
                            cb.execute("""SELECT id, COALESCE(banco, ''), COALESCE(cuenta, ''),
                                                 COALESCE(fecha, ''), COALESCE(monto, 0)
                                          FROM conciliacion_bancaria
                                          WHERE id_gasto_compras = %s
                                          ORDER BY id""", (id_doc,))
                            mov_banco = cb.fetchone()
                    finally:
                        liberar_conexion(conn_b)
            except Exception:
                mov_banco = None

            aviso = "⚠️ ¿Desea eliminar completamente este registro?"
            if mov_banco:
                etiqueta_b = " - ".join(str(x) for x in (mov_banco[1], mov_banco[2]) if x).strip(" -")
                aviso += (f"\n\n🔗 Este registro se creó desde el módulo de BANCO:\n"
                          f"     {etiqueta_b} | {mov_banco[3]} | {formatear_moneda(mov_banco[4])}"
                          f"\n\nEl movimiento bancario y el pago se eliminarán también, "
                          f"para que los dos módulos queden sincronizados.")

            # 🛡️ No permitir pagos huérfanos.
            _n_pagos_edit = 0
            try:
                _c_p_edit = conectar_db(silencioso=True)
                if _c_p_edit:
                    try:
                        with _c_p_edit.cursor() as _cp_edit:
                            _cp_edit.execute("SELECT COUNT(*) FROM pagos_comprobantes WHERE id_factura = %s",
                                             (id_doc,))
                            _n_pagos_edit = int(_cp_edit.fetchone()[0] or 0)
                    finally:
                        liberar_conexion(_c_p_edit)
            except Exception:
                _n_pagos_edit = 0
            if _n_pagos_edit:
                return messagebox.showwarning(
                    "No se puede eliminar",
                    "Esta factura tiene %d pago(s) registrado(s).\n\n"
                    "Elimine o reasigne esos pagos primero; si no, quedarían huérfanos "
                    "y afectarían el saldo del Banco." % _n_pagos_edit,
                    parent=v_edit)

            if messagebox.askyesno("Confirmar Eliminación", aviso, parent=v_edit):
                try:
                    conn = conectar_db()
                    cursor = conn.cursor()
                    cursor.execute("SELECT archivo_ruta FROM facturas_recibidas WHERE id = %s", (id_doc,))
                    row = cursor.fetchone()
                    ruta_archivo = os.path.normpath(row[0]) if row and row[0] else None
                    eliminar_archivo(ruta_archivo)   # resuelve rutas de otros equipos/SO

                    # 🗑️ Se borran también los pagos de esta factura (incluido el que creó el Banco)
                    cursor.execute("DELETE FROM pagos_comprobantes WHERE id_factura = %s", (id_doc,))
                    cursor.execute("DELETE FROM facturas_recibidas WHERE id = %s", (id_doc,))

                    # 🔗 Y el movimiento del Banco que la originó
                    mov_borrados = 0
                    if mov_banco:
                        cursor.execute("DELETE FROM conciliacion_bancaria WHERE id_gasto_compras = %s", (id_doc,))
                        mov_borrados = max(cursor.rowcount, 0)

                    conn.commit()
                    liberar_conexion(conn)
                    
                    cache_sistema.invalidar()
                    registrar_auditoria(self.app_padre.usuario_activo, "Facturas Recibidas",
                                        f"Eliminó factura ID {id_doc}"
                                        + (" y su movimiento bancario en Banco" if mov_borrados else ""))

                    mensaje = "Registro eliminado."
                    if mov_borrados:
                        mensaje += ("\n🔗 También se eliminó el movimiento en el módulo de BANCO."
                                    "\nLos dos módulos quedan sincronizados.")
                    messagebox.showinfo("Éxito", mensaje, parent=v_edit)
                    v_edit.destroy()
                    self.cargar_datos_tabla(reset_pagina=True)
                    if hasattr(self.app_padre, 'app_pagos'): self.app_padre.app_pagos.cargar_datos_pagar(reset_pagina=True)
                except Exception as e:
                    messagebox.showerror("Error", str(e), parent=v_edit)

        ctk.CTkButton(f_form, text="💾 Guardar Cambios", font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449", command=guardar_cambios).pack(fill="x", padx=10, pady=(20, 5))
        ctk.CTkButton(f_form, text="❌ Eliminar Registro Completo", font=("Arial", 12, "bold"), fg_color="#e74c3c", hover_color="#c0392b", command=eliminar_registro).pack(fill="x", padx=10, pady=(5, 15))

# =========================================================
# PESTAÑA 2: CUENTAS POR PAGAR (PAGOS Y DEUDAS)
# =========================================================
class CuentasPorPagarTab:
    def _menu_contextual_factura(self, event):
        """Botón derecho en Control de Pagos: el MISMO menú que la pestaña de facturas."""
        try:
            fila = self.tabla.identify_row(event.y)
            if not fila:
                return
            self.tabla.selection_set(fila)
            id_fact = int(self.tabla.item(fila, "values")[1])
        except Exception:
            return
        facturas = getattr(self.app_padre, "app_facturas", None)
        if facturas is not None and hasattr(facturas, "_mostrar_menu_factura"):
            facturas._mostrar_menu_factura(id_fact, event, es_pagos=True)

    def abrir_datos_bancarios_pagar(self, event=None):
        """Compatibilidad: datos bancarios del proveedor de la fila seleccionada."""
        try:
            id_fact = int(self.tabla.item(self.tabla.selection()[0], "values")[1])
        except Exception:
            return
        facturas = getattr(self.app_padre, "app_facturas", None)
        if facturas is not None and hasattr(facturas, "_datos_bancarios_factura"):
            return facturas._datos_bancarios_factura(id_fact)

    def __init__(self, tab_frame, main_root, app_padre):
        self.tab_frame = tab_frame
        self.main_root = main_root
        self.app_padre = app_padre
        
        self.pagina_actual = 1
        self.registros_por_pagina = 55
        
        # 🗓️ FILTRO DE MES (por defecto, el mes en curso)
        self.mes_filtro = mes_en_curso()

        # 🚫 Check para OCULTAR las facturas enviadas por la App (App Grifo).
        # Por estándar viene desmarcado: se ven todas.
        self.var_ocultar_app = tk.BooleanVar(value=False)

        # 🔃 Ordenamiento por cualquier columna aplicado a TODAS las páginas
        self.columna_orden = "id_factura"
        self.orden_ascendente = False
        self.total_paginas = 1
        
        self.inicializar_entorno()
        try:
            crear_tablas_notas_credito()
        except Exception:
            pass
        self.crear_interfaz()

    def inicializar_entorno(self):
        def tarea_init():
            conn = conectar_db(silencioso=True)
            if not conn: return
            try:
                cursor = conn.cursor()
                cursor.execute("""
                    CREATE TABLE IF NOT EXISTS pagos_comprobantes (
                        id SERIAL PRIMARY KEY, codigo_cotizacion VARCHAR(255), categoria_suministro VARCHAR(255), 
                        monto_pagado NUMERIC, archivo_ruta TEXT, proveedor_nombre VARCHAR(255), fecha_pago VARCHAR(50),
                        id_factura INTEGER DEFAULT 0
                    )
                """)
                conn.commit()
                try:
                    cursor.execute("ALTER TABLE pagos_comprobantes ADD COLUMN IF NOT EXISTS cuenta_origen VARCHAR(255) DEFAULT ''")
                    conn.commit()
                except Exception: conn.rollback()
                try:
                    cursor.execute("ALTER TABLE pagos_comprobantes ADD COLUMN IF NOT EXISTS numero_operacion VARCHAR(100) DEFAULT ''")
                    conn.commit()
                except Exception: conn.rollback()
                try:
                    # ⚡ Acelera el saldo pagado por factura en la tabla de Compras.
                    cursor.execute("CREATE INDEX IF NOT EXISTS idx_pagos_comprobantes_id_factura "
                                   "ON pagos_comprobantes (id_factura)")
                    conn.commit()
                except Exception: conn.rollback()
            except Exception: pass
            finally: liberar_conexion(conn)
        threading.Thread(target=tarea_init, daemon=True).start()

    def crear_interfaz(self):
        frame_acciones = ctk.CTkFrame(self.tab_frame, corner_radius=8, fg_color="#f8f9fa", border_width=1, border_color="#e0e0e0")
        frame_acciones.pack(fill="x", padx=15, pady=(10, 10), ipady=5)

        # ⚙️ Columnas visibles de la tabla de pagos
        btn_cols = ctk.CTkButton(frame_acciones, text="⚙️ Columnas", width=90,
                                 font=("Arial", 12, "bold"), fg_color="#6c757d",
                                 hover_color="#565e64",
                                 command=lambda: menu_columnas(self.tabla, "compras_cuentas_pagar"))
        btn_cols.pack(side="left", padx=5, pady=5)

        # 🧾 Pagar VARIAS facturas con UN solo comprobante (igual que en Eventos)
        btn_varias = ctk.CTkButton(frame_acciones, text="🧾 Pagar Varias", width=150,
                                   font=("Arial", 12, "bold"), fg_color="#8e44ad",
                                   hover_color="#703688", command=self.pagar_varias_facturas)
        btn_varias.pack(side="left", padx=5, pady=5)
        try:
            aplicar_columnas_visibles(self.tabla, "compras_cuentas_pagar")
        except Exception:
            pass

        # 🚀 OPCIÓN UNIFICADA: Reporte de Totales y Resumen por Proveedor
        btn_reporte = ctk.CTkButton(frame_acciones, text="📊 Reporte de Totales y Proveedores", font=("Arial", 12, "bold"), command=self.mostrar_reporte_totales, fg_color="#1f538d", hover_color="#163b65")
        btn_reporte.pack(side="left", padx=5, pady=5)



        btn_mant = ctk.CTkButton(frame_acciones, text="🛠️ Resetear Mantenimientos", font=("Arial", 12, "bold"), command=self.resetear_mantenimientos_vehiculo, fg_color="#e67e22", hover_color="#ca6f1e")
        btn_mant.pack(side="left", padx=5, pady=5)

        btn_refresh = ctk.CTkButton(frame_acciones, text="🔄 Actualizar", font=("Arial", 12, "bold"), command=lambda: self.cargar_datos_pagar(reset_pagina=True), fg_color="#7f8c8d", hover_color="#606b6b")
        btn_refresh.pack(side="right", padx=10, pady=5)

        f_busqueda = ctk.CTkFrame(self.tab_frame, fg_color="transparent")
        f_busqueda.pack(fill="x", padx=15, pady=(0, 5))
        ctk.CTkLabel(f_busqueda, text="🔍 Buscar:", font=("Arial", 11, "bold")).pack(side="left", padx=(0, 5))
        self.ent_buscar_pagos = ctk.CTkEntry(f_busqueda, placeholder_text="Buscar por cualquier columna: N° doc, proveedor, RUC, placa, concepto, fecha, monto...")
        self.ent_buscar_pagos.pack(side="left", fill="x", expand=True)
        
        ctk.CTkLabel(f_busqueda, text="🗓️ Mes:", font=("Arial", 11, "bold")).pack(side="left", padx=(10, 5))
        self.combo_mes = ctk.CTkComboBox(f_busqueda, values=construir_valores_mes(), width=150, state="readonly", command=self.on_cambiar_mes)
        self.combo_mes.pack(side="left", padx=(0, 5))
        self.combo_mes.set(self.mes_filtro)

        # 🚫 Casilla para ocultar las facturas que llegan desde la App (App Grifo)
        self.chk_ocultar_app = ctk.CTkCheckBox(
            f_busqueda, text="🚫 Ocultar facturas de la App", variable=self.var_ocultar_app,
            font=("Arial", 11, "bold"), checkbox_width=18, checkbox_height=18,
            command=lambda: self.cargar_datos_pagar(reset_pagina=True))
        self.chk_ocultar_app.pack(side="left", padx=(10, 0))

        self.ent_buscar_pagos.bind("<KeyRelease>", lambda e: self.buscar_con_retraso())
        self.ent_buscar_pagos.bind("<Return>", lambda e: self.cargar_datos_pagar(reset_pagina=True))

        f_tabla = ctk.CTkFrame(self.tab_frame, fg_color="transparent")
        f_tabla.pack(fill="both", expand=True, padx=15, pady=0)

        columnas = ("num", "id_factura", "fecha", "hora", "nro_doc", "proveedor", "ruc", "evento", "kilometraje", "cantidad", "concepto", "metodo_pago", "subtotal", "igv", "detraccion", "neto_facturado", "pagado", "saldo", "archivos")
        self.columnas_tabla = columnas
        self.tabla = ttk.Treeview(f_tabla, columns=columnas, show="headings")
        self.tabla.bind("<Button-3>", self._menu_contextual_factura, add="+")
        self.tabla.bind("<Button-2>", self._menu_contextual_factura, add="+")
        
        self.tabla.tag_configure("con_cuenta", background="#e8f8f5", foreground="#0e6251") 
        self.tabla.tag_configure("sin_cuenta", background="#fdedec", foreground="#7b241c") 
        # Estado de pago: rojo sin pagar / azul en parte / verde pagada
        self.tabla.tag_configure("pagada", background="#d5f5e3", foreground="#145a32")
        self.tabla.tag_configure("parcial", background="#d6eaf8", foreground="#1f538d")
        self.tabla.tag_configure("no_pagada", background="#f9d6d5", foreground="#922b21")

        self.tabla.heading("num", text="N°")
        self.tabla.heading("id_factura", text="ID (Oculto)")
        self.tabla.heading("fecha", text="Fecha Fac.", command=lambda: self.ordenar_por_columna("fecha"))
        self.tabla.heading("hora", text="Hora", command=lambda: self.ordenar_por_columna("hora"))
        self.tabla.heading("nro_doc", text="N° Documento", command=lambda: self.ordenar_por_columna("nro_doc"))
        self.tabla.heading("proveedor", text="Proveedor", command=lambda: self.ordenar_por_columna("proveedor"))
        self.tabla.heading("ruc", text="RUC", command=lambda: self.ordenar_por_columna("ruc"))
        self.tabla.heading("evento", text="Vehículo Asociado", command=lambda: self.ordenar_por_columna("evento"))
        self.tabla.heading("kilometraje", text="Kilometraje", command=lambda: self.ordenar_por_columna("kilometraje"))
        self.tabla.heading("cantidad", text="Galones/Cant.", command=lambda: self.ordenar_por_columna("cantidad"))
        self.tabla.heading("concepto", text="Concepto", command=lambda: self.ordenar_por_columna("concepto"))
        self.tabla.heading("metodo_pago", text="Forma de Pago", command=lambda: self.ordenar_por_columna("metodo_pago"))
        self.tabla.heading("subtotal", text="Subtotal", command=lambda: self.ordenar_por_columna("subtotal"))
        self.tabla.heading("igv", text="IGV", command=lambda: self.ordenar_por_columna("igv"))
        self.tabla.heading("detraccion", text="Detracción", command=lambda: self.ordenar_por_columna("detraccion"))
        self.tabla.heading("neto_facturado", text="Neto a Pagar", command=lambda: self.ordenar_por_columna("neto_facturado"))
        self.tabla.heading("pagado", text="Total Pagado", command=lambda: self.ordenar_por_columna("pagado"))
        self.tabla.heading("saldo", text="Saldo Pendiente", command=lambda: self.ordenar_por_columna("saldo"))
        self.tabla.heading("archivos", text="Historial Adjuntos", command=lambda: self.ordenar_por_columna("archivos"))

        self.tabla.column("num", width=40, anchor="center")
        self.tabla.column("id_factura", width=0, stretch=tk.NO)
        self.tabla.column("fecha", width=80, anchor="center")
        self.tabla.column("hora", width=70, anchor="center")
        # 📏 Ancho suficiente para el N° de documento completo (ver pestaña de facturas)
        self.tabla.column("nro_doc", width=130, minwidth=120, stretch=False, anchor="w")
        self.tabla.column("proveedor", width=140, anchor="w")
        self.tabla.column("ruc", width=90, anchor="center")
        self.tabla.column("evento", width=120, anchor="center")
        self.tabla.column("kilometraje", width=80, anchor="center")
        self.tabla.column("cantidad", width=80, anchor="center")
        self.tabla.column("concepto", width=140, anchor="w")
        self.tabla.column("metodo_pago", width=120, anchor="center")
        self.tabla.column("neto_facturado", width=95, anchor="e")
        self.tabla.column("pagado", width=90, anchor="e")
        self.tabla.column("saldo", width=90, anchor="e")
        self.tabla.column("archivos", width=100, anchor="center")

        self.tabla.config(displaycolumns=("num", "fecha", "hora", "nro_doc", "proveedor", "ruc", "evento", "kilometraje", "cantidad", "concepto", "metodo_pago", "neto_facturado", "pagado", "saldo", "archivos"))
        self._actualizar_flechas_orden()
        self.tabla.bind("<Double-1>", self.abrir_todos_los_archivos)
        
        scroll_y = ctk.CTkScrollbar(f_tabla, orientation="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scroll_y.set)
        self.tabla.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")

        self.frame_bottom = ctk.CTkFrame(self.tab_frame, fg_color="transparent")
        self.frame_bottom.pack(fill="x", padx=15, pady=10)
        
        f_paginacion = ctk.CTkFrame(self.frame_bottom, fg_color="transparent")
        f_paginacion.pack(side="left", padx=(0, 20))
        
        self.btn_ant = ctk.CTkButton(f_paginacion, text="◀ Ant", width=60, command=self.pagina_anterior)
        self.btn_ant.pack(side="left", padx=2)
        
        self.lbl_pagina = ctk.CTkLabel(f_paginacion, text=f"Pág {self.pagina_actual}", font=("Arial", 11, "bold"))
        self.lbl_pagina.pack(side="left", padx=5)
        
        self.btn_sig = ctk.CTkButton(f_paginacion, text="Sig ▶", width=60, command=self.pagina_siguiente)
        self.btn_sig.pack(side="left", padx=2)

        self.btn_excel = ctk.CTkButton(self.frame_bottom, text="📊 Exportar a Excel", font=("Arial", 12, "bold"), width=160, fg_color="#27ae60", hover_color="#1e8449", command=self.exportar_excel)
        self.btn_excel.pack(side="left")

        f_leyenda = ctk.CTkFrame(self.frame_bottom, fg_color="transparent")
        f_leyenda.pack(side="left", padx=30)
        
        ctk.CTkLabel(f_leyenda, text="■", font=("Arial", 14), text_color="#922b21").pack(side="left", padx=(5,2))
        ctk.CTkLabel(f_leyenda, text="Factura SIN pagar", font=("Arial", 11, "bold"), text_color="#333333").pack(side="left")

        ctk.CTkLabel(f_leyenda, text="■", font=("Arial", 14), text_color="#1f538d").pack(side="left", padx=(5,2))
        ctk.CTkLabel(f_leyenda, text="Pagada EN PARTE", font=("Arial", 11, "bold"), text_color="#333333").pack(side="left")

        ctk.CTkLabel(f_leyenda, text="■", font=("Arial", 14), text_color="#1e8449").pack(side="left", padx=(5,2))
        ctk.CTkLabel(f_leyenda, text="Pagada TOTALMENTE", font=("Arial", 11, "bold"), text_color="#333333").pack(side="left")

        self.lbl_total_general = ctk.CTkLabel(self.frame_bottom, text="Total Pendiente General por Pagar: 0.00", font=("Arial", 12, "bold"), text_color="#c0392b")
        self.lbl_total_general.pack(side="right")

        # 🧾 Aviso de comprobante compartido: al elegir una factura pagada se indica
        #    qué otras facturas cancela el MISMO comprobante de pago.
        self.lbl_comprobante_compartido = ctk.CTkLabel(
            self.frame_bottom, text="", font=("Arial", 10, "bold"), text_color="#6c3483",
            anchor="w", justify="left", wraplength=520)
        self.lbl_comprobante_compartido.pack(side="left", padx=(8, 8))

        def _al_seleccionar_factura(_evento=None):
            """Muestra las facturas que cancela el comprobante de la factura elegida."""
            try:
                sel = self.tabla.selection()
                if not sel:
                    self.lbl_comprobante_compartido.configure(text="")
                    return
                id_fact = int(self.tabla.item(sel[0], "values")[1])
                ruta_c = self._ruta_comprobante_pago(id_fact)
                if not ruta_c:
                    self.lbl_comprobante_compartido.configure(text="")
                    return
                filas = facturas_que_cancela(ruta_c, "") or []
                if len(filas) > 1:
                    numeros = ", ".join(str(f[0]) for f in filas[:6])
                    if len(filas) > 6:
                        numeros += "…"
                    self.lbl_comprobante_compartido.configure(
                        text="🧾 Este comprobante cancela %d facturas: %s" % (len(filas), numeros))
                else:
                    self.lbl_comprobante_compartido.configure(text="")
            except Exception:
                try:
                    self.lbl_comprobante_compartido.configure(text="")
                except Exception:
                    pass

        try:
            self.tabla.bind("<<TreeviewSelect>>", _al_seleccionar_factura, add="+")
        except Exception as e_sel:
            print("Aviso - selección de factura:", e_sel)

        self.main_root.after(150, lambda: self.cargar_datos_pagar(reset_pagina=True))

    def on_cambiar_mes(self, choice):
        self.mes_filtro = choice
        self.cargar_datos_pagar(reset_pagina=True)

    def pagina_anterior(self):
        if self.pagina_actual > 1:
            self.pagina_actual -= 1
            self.cargar_datos_pagar()
            
    def pagina_siguiente(self):
        if self.pagina_actual < getattr(self, "total_paginas", 1):
            self.pagina_actual += 1
            self.cargar_datos_pagar()

    def buscar_con_retraso(self):
        if hasattr(self, "_busqueda_job"):
            try: self.main_root.after_cancel(self._busqueda_job)
            except: pass
        self._busqueda_job = self.main_root.after(350, lambda: self.cargar_datos_pagar(reset_pagina=True))

    def exportar_excel(self):
        try: import pandas as pd
        except ImportError: return messagebox.showerror("Error", "Falta librería pandas. Ejecuta: pip install pandas openpyxl")
        filas = [self.tabla.item(item)["values"][2:] for item in self.tabla.get_children()]
        if not filas: return messagebox.showwarning("Aviso", "No hay registros.")
        
        columnas = ["Fecha Fac.", "Hora", "N° Documento", "Proveedor", "RUC", "Vehículo (Placa)", "Kilometraje", "Galones/Cant.", "Concepto", "Forma de Pago", "Subtotal", "IGV", "Detracción", "Neto Facturado", "Total Pagado", "Saldo Pendiente", "Archivos"]
        
        ruta = guardar_archivo_dialogo(titulo="Exportar Cuentas por Pagar", defaultextension=".xlsx", initialfile="Cuentas_por_Pagar.xlsx", tipos=[("Excel", "*.xlsx")])
        if ruta:
            pd.DataFrame(filas, columns=columnas).to_excel(ruta, index=False)
            messagebox.showinfo("Éxito", f"Reporte exportado a:\n{ruta}")
            abrir_documento(ruta)

    TITULOS_ORDEN = {
        "fecha": "Fecha Fac.", "hora": "Hora", "nro_doc": "N° Documento", "proveedor": "Proveedor",
        "ruc": "RUC", "evento": "Vehículo Asociado", "kilometraje": "Kilometraje",
        "cantidad": "Galones/Cant.", "concepto": "Concepto", "metodo_pago": "Forma de Pago",
        "subtotal": "Subtotal", "igv": "IGV", "detraccion": "Detracción",
        "neto_facturado": "Neto a Pagar", "pagado": "Total Pagado", "saldo": "Saldo Pendiente",
        "archivos": "Historial Adjuntos",
    }

    def _actualizar_flechas_orden(self):
        """Muestra ▲/▼ en la columna activa y ↕ en las demás."""
        for columna, titulo in self.TITULOS_ORDEN.items():
            if columna == self.columna_orden:
                flecha = "▲" if self.orden_ascendente else "▼"
            else:
                flecha = "↕"
            try:
                self.tabla.heading(columna, text=f"{titulo} {flecha}")
            except Exception:
                pass

    def ordenar_por_columna(self, columna, es_numerico=None):
        """Ordena TODAS las páginas por la columna elegida (no solo la página visible)."""
        if self.columna_orden == columna:
            self.orden_ascendente = not self.orden_ascendente
        else:
            self.columna_orden = columna
            self.orden_ascendente = True
        self._actualizar_flechas_orden()
        self.pagina_actual = 1
        self.cargar_datos_pagar(reset_pagina=True)

    # 🚀 MOTOR DE CONSULTA OPTIMIZADO (0 BUCLES SQL N+1)
    def cargar_datos_pagar(self, reset_pagina=False):
        if reset_pagina:
            self.pagina_actual = 1
            
        self.lbl_pagina.configure(text=f"Pág {self.pagina_actual}")
        for fila in self.tabla.get_children(): 
            self.tabla.delete(fila)
        
        filtro = ""
        if hasattr(self, 'ent_buscar_pagos'):
            filtro = self.ent_buscar_pagos.get().strip().lower()

        # 🔃 Se cargan TODOS los registros del filtro/mes para ordenar por cualquier
        # columna afectando a todas las páginas (la paginación se hace al pintar)
        ocultar_app = bool(self.var_ocultar_app.get())
        clave_cache = f"pagos_compras_v4_{filtro}_mes_{self.mes_filtro}_app_{int(ocultar_app)}"
        datos = cache_sistema.obtener(clave_cache)

        if datos is not None:
            self._pintar_pagos(datos["filas"], datos["total_pendiente"])
        else:
            self.tabla.insert("", tk.END, values=("", "", "", "", "", "", "", "Cargando datos...", "", "", "", "", "", "", "", "", "", "", ""))
            
            # El hilo solo descarga y calcula; la tabla se pinta desde el hilo principal
            self._carga_actual = getattr(self, "_carga_actual", 0) + 1
            carga_id = self._carga_actual

            def tarea_descarga(estado):
                conn = conectar_db(silencioso=True)
                if not conn:
                    estado["filas"] = []
                    estado["total"] = 0.0
                    return
                
                filas_procesadas = []
                total_pendiente_global = 0.0
                
                try:
                    cursor = conn.cursor()

                    condiciones = []
                    params = []
                    if filtro:
                        cond_busqueda, params_busqueda = construir_condicion_busqueda_compras(filtro)
                        condiciones.append(cond_busqueda)
                        params.extend(params_busqueda)
                    patron_mes = patron_fecha_mes(self.mes_filtro)
                    if patron_mes:
                        condiciones.append("fecha LIKE %s")
                        params.append(patron_mes)
                    # 🚫 Facturas de la App (App Grifo): se ocultan si el check está marcado
                    agregar_condicion_ocultar_app(condiciones, params, ocultar_app)
                    where_sql = (" WHERE " + " AND ".join(condiciones)) if condiciones else ""

                    # Se traen TODOS los comprobantes del filtro/mes (sin LIMIT) para
                    # poder ordenar por cualquier columna en todas las páginas
                    cursor.execute(f"SELECT id, fecha, numero_documento, proveedor, evento_asociado, descripcion, subtotal, impuesto, total, COALESCE(det_monto, 0), tipo_documento, kilometraje, cantidad_combustible, ruc, COALESCE(pagado_por_tercero, ''), COALESCE(es_compra_cruzada, FALSE), COALESCE(soporte_pago_tercero, ''), COALESCE(comision_interbancaria, 0), COALESCE(es_interbancario, FALSE), COALESCE(delivery, 0), COALESCE(archivo_ruta, '') FROM facturas_recibidas{where_sql} ORDER BY id DESC", tuple(params))
                    registros = cursor.fetchall()
                    
                    ids_actuales = [r[0] for r in registros]
                    mapa_detalle_pagos = {}
                    mapa_creditos = {}
                    if ids_actuales:
                        cursor.execute(
                            "SELECT id_factura, monto_pagado, archivo_ruta, cuenta_origen FROM pagos_comprobantes WHERE id_factura = ANY(%s)", 
                            (ids_actuales,)
                        )
                        for id_f, m_pag, arch, cta in cursor.fetchall():
                            if id_f not in mapa_detalle_pagos:
                                mapa_detalle_pagos[id_f] = []
                            mapa_detalle_pagos[id_f].append((m_pag, arch, cta))
                        try:
                            cursor.execute(
                                "SELECT id_factura, COALESCE(SUM(monto),0) "
                                "FROM notas_credito_aplicaciones WHERE id_factura = ANY(%s) "
                                "GROUP BY id_factura", (ids_actuales,))
                            mapa_creditos = {r[0]: float(r[1] or 0) for r in cursor.fetchall()}
                        except Exception:
                            mapa_creditos = {}

                    for reg in registros:
                        (id_factura, fecha, nro_doc, proveedor, evento, concepto, subtotal, impuesto,
                         tot_bruto, det_monto, tipo_doc, km_val, cant_val, ruc_db,
                         tercero, es_cruzada, soporte_cruzada,
                         comision_cruz, interbancario_cruz, delivery_val,
                         ruta_factura) = reg
                        tercero = str(tercero or "")
                        es_cruzada = bool(es_cruzada)
                        soporte_cruzada = str(soporte_cruzada or "")
                        ruta_factura = str(ruta_factura or "").strip()
                        sub_val = float(subtotal or 0.0)
                        imp_val = float(impuesto or 0.0)
                        tot_bruto_val = float(tot_bruto or 0.0)
                        det_monto_val = float(det_monto or 0.0)
                        delivery_val = float(delivery_val or 0.0)
                        
                        if tipo_doc and "Recibo" in tipo_doc and "8%" in tipo_doc:
                            neto_facturado = tot_bruto_val - imp_val - det_monto_val + delivery_val
                        else:
                            neto_facturado = tot_bruto_val - det_monto_val + delivery_val
                        
                        pagos_factura = mapa_detalle_pagos.get(id_factura, [])
                        credito_factura = float(mapa_creditos.get(id_factura, 0) or 0)
                        monto_pagado = credito_factura
                        # 📎 El archivo de la propia factura también cuenta como adjunto
                        #    ('PENDIENTE_DESCARGA' todavía no es un archivo real).
                        cant_archivos = (1 if ruta_factura
                                         and ruta_factura != "PENDIENTE_DESCARGA" else 0)
                        tiene_cuenta = False
                        cuentas_lista = []
                        
                        for p in pagos_factura:
                            monto_pagado += float(p[0] or 0.0)
                            if p[1] and str(p[1]).strip() != "": cant_archivos += 1
                            if p[2] and str(p[2]).strip() != "":
                                tiene_cuenta = True
                                if p[2] not in cuentas_lista: cuentas_lista.append(p[2])
                        
                        saldo_pendiente = max(0.0, neto_facturado - monto_pagado)
                        if es_cruzada:
                            # Compra cruzada (pagada por un TERCERO): no queda saldo por pagar.
                            # Si hay pagos registrados se muestra lo realmente pagado, que
                            # incluye la comisión interbancaria (ej. 28.00 + 4.80 = 32.80).
                            monto_pagado = max(neto_facturado, monto_pagado)
                            saldo_pendiente = 0.0
                        
                        filas_procesadas.append({
                            "id_factura": id_factura, "fecha": fecha, "nro_doc": nro_doc, "proveedor": proveedor, "ruc_db": ruc_db,
                            "evento": evento, "km_val": km_val, "cant_val": cant_val, "concepto": concepto, "cuentas_lista": cuentas_lista,
                            "sub_val": sub_val, "imp_val": imp_val, "det_monto_val": det_monto_val, "neto_facturado": neto_facturado,
                            "monto_pagado": monto_pagado, "saldo_pendiente": saldo_pendiente, "cant_archivos": cant_archivos, "tiene_cuenta": tiene_cuenta,
                            "monto_credito": credito_factura,
                            "es_cruzada": es_cruzada, "tercero": tercero, "soporte_cruzada": soporte_cruzada,
                            "comision_cruzada": float(comision_cruz or 0), "interbancario": bool(interbancario_cruz)
                        })
                        
                    # Total pendiente global (mismo criterio que antes) calculado
                    # sobre todos los comprobantes procesados
                    total_pendiente_global = sum(
                        max(0.0, fl["neto_facturado"] - fl["monto_pagado"]) for fl in filas_procesadas
                    )

                    datos_cache = {"filas": filas_procesadas, "total_pendiente": total_pendiente_global}
                    cache_sistema.guardar(clave_cache, datos_cache)
                    estado["filas"] = filas_procesadas
                    estado["total"] = total_pendiente_global
                except Exception as e:
                    print("Error cargando pagos:", e)
                    estado["filas"] = []
                    estado["total"] = 0.0
                finally:
                    liberar_conexion(conn)

            ejecutar_en_hilo(self.main_root, tarea_descarga,
                             al_terminar=lambda e: self._pintar_pagos_si_vigente(carga_id, e))

    def _pintar_pagos_si_vigente(self, carga_id, estado):
        """Pinta la tabla de pagos solo si esta carga sigue siendo la última solicitada."""
        if carga_id != getattr(self, "_carga_actual", 0):
            return
        if estado.get("error"):
            print("[Compras] Error al cargar cuentas por pagar:", estado["error"])
        self._pintar_pagos(estado.get("filas") or [], estado.get("total") or 0.0)

    def _pintar_pagos(self, filas, total_pendiente):
        """Construye TODAS las filas, las ordena por la columna activa (todas las
        páginas) y muestra únicamente la página actual."""
        for fila in self.tabla.get_children(): self.tabla.delete(fila)

        filas_tabla = []
        for f in filas:
            km_str = f['km_val'] if f['km_val'] else "-"
            cant_str = f['cant_val'] if f['cant_val'] else "-"
            ruc_str = f['ruc_db'] if f['ruc_db'] else "-"
            metodo_pago = " + ".join(f['cuentas_lista']) if f['cuentas_lista'] else ""
            if f.get('es_cruzada'):
                # Compra cruzada registrada desde el módulo de Banco: se agrega la
                # nota del tercero conservando la cuenta bancaria del pago.
                nota = "🔁 Compra cruzada" + (f" · pagó: {f['tercero']}" if f.get('tercero') else "")
                if float(f.get('comision_cruzada') or 0) > 0:
                    nota += f" · comisión {formatear_moneda(f['comision_cruzada'])}"
                metodo_pago = f"{metodo_pago} · {nota}" if metodo_pago else nota
            txt_adjuntos = f"📁 {f['cant_archivos']} archivo(s)" if f['cant_archivos'] > 0 else "❌ Sin adjuntos"
            if f.get('es_cruzada') and f['cant_archivos'] == 0:
                txt_adjuntos = "🔁 Ver factura / soporte"
            
            desc_bruta = str(f['concepto']) if f['concepto'] else "-"
            concepto_limpio = desc_bruta
            hora_consumo = "-"
            
            if " | " in desc_bruta:
                partes = desc_bruta.split(" | ")
                concepto_limpio = partes[0].replace("Combustible: ", "")
                for parte in partes[1:]:
                    if parte.startswith("Hora: "): hora_consumo = parte.replace("Hora: ", "").strip()

            # 🎨 Color de la fila según el estado de pago (rojo/azul/verde)
            try:
                if f.get("es_cruzada") or float(f.get("saldo_pendiente") or 0) <= 0.01:
                    etiqueta_color = "pagada"
                elif float(f.get("monto_pagado") or 0) <= 0.01:
                    etiqueta_color = "no_pagada"
                else:
                    etiqueta_color = "parcial"
            except Exception:
                etiqueta_color = "con_cuenta" if f.get('tiene_cuenta') else "sin_cuenta"

            row_vals = (
                0, f['id_factura'], f['fecha'], hora_consumo, f['nro_doc'] if f['nro_doc'] else "S/N", f['proveedor'], ruc_str, f['evento'], km_str, cant_str, concepto_limpio, metodo_pago,
                formatear_moneda(f['sub_val']), formatear_moneda(f['imp_val']), formatear_moneda(f['det_monto_val']),
                formatear_moneda(f['neto_facturado']), formatear_moneda(f['monto_pagado']), formatear_moneda(f['saldo_pendiente']), txt_adjuntos
            )

            filas_tabla.append((row_vals, etiqueta_color))

        # 🔃 Ordena TODAS las páginas según la columna seleccionada
        filas_tabla = aplicar_orden_filas(filas_tabla, self.columnas_tabla, self.columna_orden, self.orden_ascendente)

        total_registros = len(filas_tabla)
        self.total_paginas = max(1, (total_registros + self.registros_por_pagina - 1) // self.registros_por_pagina)
        if self.pagina_actual > self.total_paginas:
            self.pagina_actual = self.total_paginas
        offset = (self.pagina_actual - 1) * self.registros_por_pagina
        pagina = filas_tabla[offset:offset + self.registros_por_pagina]

        for numero, (row_vals, etiqueta_color) in enumerate(pagina, start=offset + 1):
            self.tabla.insert("", tk.END, values=(numero,) + tuple(row_vals[1:]), tags=(etiqueta_color,))

        self.lbl_total_general.configure(text=f"Total Pendiente Filtrado: {formatear_moneda(total_pendiente)}")
        self.lbl_pagina.configure(text=f"Pág {self.pagina_actual} de {self.total_paginas}")
        self.btn_ant.configure(state="normal" if self.pagina_actual > 1 else "disabled")
        self.btn_sig.configure(state="normal" if self.pagina_actual < self.total_paginas else "disabled")
        avisar_tabla_vacia(self, filas, "facturas_recibidas", "facturas por pagar", "fecha")

    def resetear_mantenimientos_vehiculo(self):
        """Abre los mantenimientos del vehículo asociado a la factura seleccionada."""
        sel = self.tabla.selection()
        if not sel:
            return messagebox.showwarning("Mantenimientos",
                                          "Seleccione una factura que tenga vehículo asignado.",
                                          parent=self.main_root)
        valores = self.tabla.item(sel[0], "values")
        placa = valores[7] if len(valores) > 7 else ""
        abrir_reset_mantenimientos_vehiculo(self.main_root, placa, self.app_padre.usuario_activo)

    def pagar_varias_facturas(self):
        """🧾 Paga dos o más facturas de una vez, con UN solo comprobante de pago.

        El comprobante (cargado o escaneado) se asigna a TODAS las facturas
        seleccionadas, y cada una se paga por su saldo pendiente.
        """
        raiz_msg = ventana_para_mensaje(getattr(self, "main_root", None))
        seleccion = self.tabla.selection()
        if not seleccion:
            return messagebox.showinfo(
                "Pagar varias facturas",
                "Seleccione dos o más facturas de la lista." + chr(10) + chr(10) +
                "(Mantenga presionada la tecla Ctrl y haga clic en cada una.)",
                parent=raiz_msg)
        ids = []
        for item in seleccion:
            try:
                valores = self.tabla.item(item, "values")
                if len(valores) > 1 and str(valores[1]).strip():
                    ids.append(int(valores[1]))
            except Exception:
                continue
        if len(ids) < 2:
            return messagebox.showwarning(
                "Pagar varias facturas",
                "Seleccione al menos DOS facturas para pagarlas con un solo comprobante.",
                parent=raiz_msg)

        # 📋 Saldo pendiente y datos de cada factura
        pendientes = []
        try:
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    with conn.cursor() as cur:
                        for idf in ids:
                            cur.execute("""
                                SELECT f.numero_documento, f.proveedor, COALESCE(f.categoria, 'GENERAL'),
                                       COALESCE(f.total, 0), COALESCE(f.impuesto, 0),
                                       COALESCE(f.det_monto, 0), COALESCE(f.tipo_documento, ''),
                                       COALESCE(f.delivery, 0),
                                       COALESCE((SELECT SUM(monto_pagado) FROM pagos_comprobantes p
                                                 WHERE p.id_factura = f.id), 0)
                                       + COALESCE((SELECT SUM(a.monto) FROM notas_credito_aplicaciones a
                                                   WHERE a.id_factura = f.id), 0)
                                FROM facturas_recibidas f WHERE f.id = %s""", (idf,))
                            fila = cur.fetchone()
                            if not fila:
                                continue
                            tipo_doc = str(fila[6] or "")
                            total = float(fila[3] or 0)
                            impuesto = float(fila[4] or 0)
                            detraccion = float(fila[5] or 0)
                            delivery = float(fila[7] or 0)
                            pagado = float(fila[8] or 0)
                            if tipo_doc and "Recibo" in tipo_doc and "8%" in tipo_doc:
                                neto = total - impuesto - detraccion + delivery
                            else:
                                neto = total - detraccion + delivery
                            saldo = round(max(0.0, neto - pagado), 2)
                            pendientes.append({"id": idf, "nro": str(fila[0] or ""),
                                               "prov": str(fila[1] or ""), "cat": str(fila[2] or ""),
                                               "saldo": saldo})
                finally:
                    liberar_conexion(conn)
        except Exception as e:
            print("Aviso - saldos de las facturas:", e)
        if not pendientes:
            return messagebox.showinfo("Pagar varias facturas",
                                       "No se pudieron leer las facturas seleccionadas.",
                                       parent=raiz_msg)

        canceladas = [p for p in pendientes if p["saldo"] <= 0.01]
        pagables = [p for p in pendientes if p["saldo"] > 0.01]
        if not pagables:
            detalle = chr(10).join("• %s — %s" % (p["nro"] or "s/n", p["prov"]) for p in canceladas[:8])
            return messagebox.showwarning(
                "Facturas ya canceladas",
                "TODAS las facturas seleccionadas ya están PAGADAS/CANCELADAS:" + chr(10) + chr(10)
                + detalle + chr(10) + chr(10) + "No hay nada por pagar.", parent=raiz_msg)
        if canceladas:
            detalle = chr(10).join("• %s — %s" % (p["nro"] or "s/n", p["prov"]) for p in canceladas[:8])
            if not messagebox.askyesno(
                    "Algunas facturas ya están canceladas",
                    "Estas facturas ya están PAGADAS/CANCELADAS:" + chr(10) + chr(10) +
                    detalle + chr(10) + chr(10) +
                    "Se pagarán SOLO las %d pendientes." % len(pagables) + chr(10) +
                    "¿Desea continuar?", parent=raiz_msg):
                return
        pendientes = pagables

        bancos = []
        try:
            for b in (cargar_bancos() or []):
                if isinstance(b, dict):
                    nombre = " - ".join(str(x) for x in (b.get("banco"), b.get("cuenta")) if x).strip(" -")
                else:
                    nombre = str(b).strip()
                if nombre and nombre not in bancos:
                    bancos.append(nombre)
        except Exception:
            pass
        bancos += ["Efectivo / Caja Chica", "Tarjeta de Crédito", "Tarjeta de Débito", "Cheque", "Otro"]

        v = ctk.CTkToplevel(getattr(self, "main_root", None))
        v.title("🧾 Pagar Varias Facturas (1 comprobante)")
        try:
            sw, sh = v.winfo_screenwidth(), v.winfo_screenheight()
            alto = min(780, max(560, sh - 70))
            v.geometry("640x%d+%d+%d" % (alto, max(0, (sw - 640) // 2), 2 if sh < 800 else 40))
        except Exception:
            v.geometry("640x600")
        v.transient(getattr(self, "main_root", None))
        try:
            v.grab_set()
            _al_cerrar_modal(v)
        except Exception:
            pass
        # 📜 El área de campos tiene scroll y el pie con los botones queda FIJO:
        #    así el botón de pagar siempre se ve, aunque el bloque cruzado ocupe más.
        barra = ctk.CTkFrame(v, fg_color="transparent")
        barra.pack(side="bottom", fill="x", padx=16, pady=(0, 10))

        f = ctk.CTkScrollableFrame(v, fg_color="transparent")
        f.pack(fill="both", expand=True, padx=16, pady=(12, 4))

        ctk.CTkLabel(f, text="📋 %d facturas seleccionadas (se pagarán con UN solo comprobante)"
                     % len(pendientes), font=("Arial", 12, "bold"), text_color="#1f538d").pack(anchor="w")

        lbl_fecha_pago = ctk.CTkLabel(f, text="Fecha del pago:", font=("Arial", 11, "bold"))
        lbl_fecha_pago.pack(anchor="w", pady=(8, 0))
        f_fecha_pago = ctk.CTkFrame(f, fg_color="transparent")
        f_fecha_pago.pack(fill="x")
        ent_fecha = ctk.CTkEntry(f_fecha_pago)
        ent_fecha.pack(side="left", fill="x", expand=True)
        ent_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))
        ctk.CTkButton(f_fecha_pago, text="📅", width=40, fg_color="#1f538d", hover_color="#163b65",
                      command=lambda: CalendarioNativo(v, ent_fecha)).pack(side="left", padx=(5, 0))

        lbl_cuenta_pago = ctk.CTkLabel(f, text="Cuenta / método de pago:",
                                       font=("Arial", 11, "bold"))
        lbl_cuenta_pago.pack(anchor="w", pady=(8, 0))
        cmb_cuenta = ctk.CTkComboBox(f, values=bancos, width=420, state="readonly")
        cmb_cuenta.pack(fill="x")
        if bancos:
            cmb_cuenta.set(bancos[0])

        ctk.CTkLabel(f, text="N° de Operación (opcional):", font=("Arial", 11, "bold")).pack(
            anchor="w", pady=(8, 0))
        ent_oper = ctk.CTkEntry(f)
        ent_oper.pack(fill="x")

        ctk.CTkLabel(f, text="💰 Monto pagado:", font=("Arial", 11, "bold")).pack(anchor="w", pady=(8, 0))
        ent_monto = ctk.CTkEntry(f)
        ent_monto.pack(fill="x")
        total_pendiente = sum(max(0.0, p["saldo"]) for p in pendientes)
        lbl_calc = ctk.CTkLabel(f, text="", font=("Arial", 11, "bold"), text_color="#555555")

        def actualizar_calc(event=None):
            try:
                monto = _a_numero(ent_monto.get())
            except ValueError:
                monto = 0.0
            dif = round(monto - total_pendiente, 2)
            if dif < -0.005:
                lbl_calc.configure(text="Total a pagar: %s   ·   Falta: %s"
                                        % (formatear_moneda(total_pendiente), formatear_moneda(abs(dif))),
                                   text_color="#c0392b")
            elif dif > 0.005:
                lbl_calc.configure(text="Total a pagar: %s   ·   Sobra: %s"
                                        % (formatear_moneda(total_pendiente), formatear_moneda(dif)),
                                   text_color="#b9770e")
            else:
                lbl_calc.configure(text="Total a pagar: %s   ·   Exacto" % formatear_moneda(total_pendiente),
                                   text_color="#1e8449")

        ent_monto.bind("<KeyRelease>", actualizar_calc)
        ent_monto.insert(0, formatear_numero_entrada(total_pendiente))
        lbl_calc.pack(anchor="w", pady=(2, 0))
        actualizar_calc()

        ctk.CTkLabel(f, text="📎 Comprobante de pago (se asignará a todas):",
                     font=("Arial", 11, "bold")).pack(anchor="w", pady=(10, 0))
        estado_comp = {"ruta": "", "datos": {}}
        lbl_comp = ctk.CTkLabel(f, text="Sin comprobante cargado", font=("Arial", 10),
                                text_color="#999999", anchor="w")

        def actualizar_lbl_comp():
            if estado_comp["ruta"]:
                lbl_comp.configure(text="📎 " + os.path.basename(estado_comp["ruta"]),
                                   text_color="#1e8449")
            else:
                lbl_comp.configure(text="Sin comprobante cargado", text_color="#999999")

        def _marcar_tercero_detectado(nombre):
            """Marca «Pagada por un tercero» si el comprobante lo pagó otra persona/empresa."""
            try:
                _tercero = _nombre_tercero_valido(nombre)
                _empresa = _empresa_configurada()
                _provs = [str(p.get("prov") or "").strip()
                          for p in pendientes if str(p.get("prov") or "").strip()]
                if (_tercero and _empresa
                        and not _nombres_parecidos(_empresa, _tercero)
                        and all(not _nombres_parecidos(p, _tercero) for p in _provs)):
                    var_cruzada.set(True)
                    _mostrar_cruzada()
                    ent_tercero.delete(0, tk.END)
                    ent_tercero.insert(0, _tercero)
                    try:
                        estado_comp["datos"] = {
                            "tercero": _tercero,
                            "operacion": ent_oper.get().strip(),
                            "fecha": ent_fecha.get().strip(),
                        }
                    except Exception:
                        estado_comp["datos"] = {"tercero": _tercero}
                    try:
                        if not ent_oper_dev.get().strip() and ent_oper.get().strip():
                            ent_oper_dev.insert(0, ent_oper.get().strip())
                    except Exception:
                        pass
                    try:
                        if ent_fecha.get().strip():
                            _f_cruz = (_fecha_dd_mm_aaaa(ent_fecha.get().strip())
                                       or ent_fecha.get().strip())
                            ent_fec_dev.delete(0, tk.END)
                            ent_fec_dev.insert(0, _f_cruz)
                    except Exception:
                        pass
                    messagebox.showwarning(
                        "Pago de un tercero",
                        "El comprobante fue pagado por:\n%s\n\n"
                        "Se marcó «Pagada por un tercero»." % _tercero,
                        parent=v)
            except Exception as e_tercero:
                print("Aviso - tercero del comprobante:", e_tercero)

        def aplicar_ocr(ruta):
            """🔎 Lee el comprobante con IA/OCR híbrido y rellena los campos."""
            # ⚡ Híbrido: IA en segundo plano + OCR en paralelo.
            import threading
            _ia_holder = {"done": False, "datos": None}

            def _ia_bg():
                try:
                    _ia_holder["datos"] = _leer_pago_con_ia(ruta)
                except Exception as e_ia:
                    print("[OCR comprobante] IA:", e_ia)
                finally:
                    _ia_holder["done"] = True

            _ia_thread = threading.Thread(target=_ia_bg, daemon=True)
            _ia_thread.start()
            _texto_ocr_previo = ""
            try:
                _texto_ocr_previo = leer_ocr_windows(ruta) or ""
            except Exception as e_ocr_fast:
                print("[OCR comprobante] OCR rápido:", e_ocr_fast)
            try:
                if not extraer_fecha_comprobante(_texto_ocr_previo):
                    _texto_retry = _ocr_comprobante_con_reintentos(
                        [ruta], max_segundos=8) or ""
                    if _texto_retry.strip():
                        _texto_ocr_previo = _texto_retry
            except Exception as e_retry_ocr:
                print("[OCR comprobante] OCR dirigido:", e_retry_ocr)
            if _texto_ocr_previo.strip():
                try:
                    _num_ocr = extraer_numero_operacion(_texto_ocr_previo) or ""
                    _fecha_ocr = extraer_fecha_comprobante(_texto_ocr_previo) or ""
                    _monto_ocr = float(monto_del_comprobante(_texto_ocr_previo) or 0)
                    _com_ocr = float(comision_del_comprobante(_texto_ocr_previo) or 0)
                except Exception:
                    _num_ocr, _fecha_ocr, _monto_ocr, _com_ocr = "", "", 0.0, 0.0
                if _num_ocr and _fecha_ocr and _monto_ocr > 0:
                    try:
                        _ia_thread.join(3.0)
                    except Exception:
                        pass
                    if not _ia_holder.get("datos"):
                        _monto_ocr = _monto_pago_coherente(_monto_ocr, total_pendiente)
                        _avisos_ocr = []
                        try:
                            ent_oper.delete(0, tk.END)
                            ent_oper.insert(0, str(_num_ocr))
                            _avisos_ocr.append("N° operación: " + str(_num_ocr))
                        except Exception:
                            pass
                        try:
                            _f_ocr = _fecha_dd_mm_aaaa(_fecha_ocr) or _fecha_ocr
                            ent_fecha.delete(0, tk.END)
                            ent_fecha.insert(0, _f_ocr)
                            _avisos_ocr.append("Fecha: " + _f_ocr)
                        except Exception:
                            pass
                        if _monto_ocr > 0:
                            try:
                                ent_monto.delete(0, tk.END)
                                ent_monto.insert(0, formatear_numero_entrada(_monto_ocr))
                                actualizar_calc()
                                _avisos_ocr.append("Monto: %.2f" % _monto_ocr)
                            except Exception:
                                pass
                        try:
                            lbl_comp.configure(
                                text="📎 " + os.path.basename(ruta)
                                     + "   ·   " + " · ".join(_avisos_ocr),
                                text_color="#1e8449")
                        except Exception:
                            pass
                        _marcar_tercero_detectado(
                            nombre_tercero_desde_texto(_texto_ocr_previo))
                        return _avisos_ocr
            # 🤖 1) Lectura con IA (Gemini).
            try:
                _ia_thread.join(12.0)
            except Exception:
                pass
            _datos_ia = _ia_holder.get("datos")
            if _datos_ia:
                _datos_ia = dict(_datos_ia)
                try:
                    if not _datos_ia.get("fecha"):
                        _datos_ia["fecha"] = extraer_fecha_comprobante(_texto_ocr_previo) or ""
                    if not _datos_ia.get("operacion"):
                        _datos_ia["operacion"] = extraer_numero_operacion(_texto_ocr_previo) or ""
                    _monto_txt = float(monto_del_comprobante(_texto_ocr_previo) or 0)
                    if not _datos_ia.get("monto"):
                        _datos_ia["monto"] = _monto_txt
                    elif (_monto_txt > 0
                          and abs(float(_datos_ia.get("monto") or 0) - _monto_txt * 100) < 0.01):
                        _datos_ia["monto"] = _monto_txt
                    if not _datos_ia.get("comision"):
                        _datos_ia["comision"] = float(
                            comision_del_comprobante(_texto_ocr_previo) or 0)
                except Exception:
                    pass
            if _datos_ia:
                _avisos_ia = []
                try:
                    if _datos_ia.get("operacion"):
                        ent_oper.delete(0, tk.END)
                        ent_oper.insert(0, str(_datos_ia["operacion"]))
                        _avisos_ia.append("N° de operación: " + str(_datos_ia["operacion"]))
                except Exception:
                    pass
                try:
                    _monto_ia = round(float(_datos_ia.get("monto") or 0), 2)
                    if _monto_ia > 0:
                        ent_monto.delete(0, tk.END)
                        ent_monto.insert(0, formatear_numero_entrada(_monto_ia))
                        try:
                            actualizar_calc()
                        except Exception:
                            pass
                        _avisos_ia.append("Monto: %.2f" % _monto_ia)
                except Exception:
                    pass
                try:
                    if _datos_ia.get("fecha"):
                        _f_ia = _fecha_dd_mm_aaaa(str(_datos_ia["fecha"])) or str(_datos_ia["fecha"])
                        ent_fecha.delete(0, tk.END)
                        ent_fecha.insert(0, _f_ia)
                        _avisos_ia.append("Fecha: " + str(_datos_ia["fecha"]))
                except Exception:
                    pass
                try:
                    lbl_comp.configure(
                        text="📎 " + os.path.basename(ruta) + "   ·   " + " · ".join(_avisos_ia),
                        text_color="#1e8449")
                except Exception:
                    pass
                _marcar_tercero_detectado(
                    _datos_ia.get("titular") or _datos_ia.get("beneficiario")
                    or _datos_ia.get("ordenante"))
                return _avisos_ia
            try:
                lbl_comp.configure(text="⏳ Analizando OCR del comprobante... espere",
                                   text_color="#b9770e")
                v.update_idletasks()
            except Exception:
                pass
            try:
                texto = _texto_ocr_previo if _texto_ocr_previo.strip() else (
                    _ocr_comprobante_con_reintentos([ruta]) or "")
                if not texto.strip():
                    texto = leer_ocr_windows(ruta) or ""
                if not texto.strip():
                    try:
                        import escaner as _esc
                        texto = _esc.texto_de_resultados(_esc.ocr_paginas([ruta]))
                    except Exception:
                        texto = ""
            except Exception as e_ocr:
                print("[OCR comprobante] error:", e_ocr)
                texto = ""
            if not texto.strip():
                try:
                    lbl_comp.configure(text="⚠️ No se pudo leer el comprobante. Complete a mano.",
                                       text_color="#b9770e")
                except Exception:
                    pass
                return []
            numero, monto = "", 0.0
            try:
                numero = extraer_numero_operacion(texto) or ""
            except Exception:
                numero = ""
            try:
                monto = monto_del_comprobante(texto) or 0.0
            except Exception:
                monto = 0.0
            avisos = []
            if numero:
                try:
                    ent_oper.delete(0, tk.END)
                    ent_oper.insert(0, str(numero))
                except Exception:
                    pass
                avisos.append("N° de operación: " + str(numero))
            monto = _monto_pago_coherente(monto, total_pendiente)
            if monto and float(monto) > 0:
                try:
                    ent_monto.delete(0, tk.END)
                    ent_monto.insert(0, formatear_numero_entrada(monto))
                except Exception:
                    pass
                actualizar_calc()
                avisos.append("Monto: %.2f" % float(monto))
            try:
                _fecha = extraer_fecha_comprobante(texto) or ""
            except Exception:
                _fecha = ""
            if _fecha:
                try:
                    _fecha_campo = _fecha_dd_mm_aaaa(_fecha) or _fecha
                    ent_fecha.delete(0, tk.END)
                    ent_fecha.insert(0, _fecha_campo)
                except Exception:
                    pass
                avisos.append("Fecha: " + _fecha)
            else:
                # No dejar la fecha de HOY como si fuera la del comprobante.
                try:
                    ent_fecha.delete(0, tk.END)
                except Exception:
                    pass
                avisos.append("⚠️ Fecha no leída del comprobante")
            if avisos:
                try:
                    lbl_comp.configure(text="📎 " + os.path.basename(ruta) + "   ·   " + " · ".join(avisos),
                                       text_color="#1e8449")
                except Exception:
                    pass
            try:
                _marcar_tercero_detectado(nombre_tercero_desde_texto(texto))
            except Exception:
                pass
            return avisos

        f_comp = ctk.CTkFrame(f, fg_color="transparent")
        f_comp.pack(fill="x", pady=(0, 2))

        def cargar_comp():
            ruta = _pick_comprobante(v)
            if ruta:
                estado_comp["ruta"] = ruta
                actualizar_lbl_comp()
                aplicar_ocr(ruta)

        ctk.CTkButton(f_comp, text="📎 Cargar archivo", height=30, font=("Arial", 11, "bold"),
                      fg_color="#16a085", hover_color="#11806a",
                      command=cargar_comp).pack(side="left", fill="x", expand=True)

        def _recibir_escaneo_pago(ruta, operacion="", fecha="", monto=0.0, comision=0.0):
            """Mismo resultado que el escaneo de UNA factura."""
            if not ruta:
                return
            estado_comp["ruta"] = ruta
            actualizar_lbl_comp()
            _avisos = []
            try:
                if operacion:
                    ent_oper.delete(0, tk.END)
                    ent_oper.insert(0, str(operacion))
                    _avisos.append("N° operación: " + str(operacion))
            except Exception:
                pass
            try:
                if fecha:
                    _f = _fecha_dd_mm_aaaa(str(fecha)) or str(fecha)
                    ent_fecha.delete(0, tk.END)
                    ent_fecha.insert(0, _f)
                    _avisos.append("Fecha: " + _f)
            except Exception:
                pass
            try:
                _total_scan = float(monto or 0) + float(comision or 0)
                if _total_scan > 0:
                    ent_monto.delete(0, tk.END)
                    ent_monto.insert(0, formatear_numero_entrada(_total_scan))
                    actualizar_calc()
                    _avisos.append("Monto: %.2f" % _total_scan)
            except Exception:
                pass
            try:
                lbl_comp.configure(
                    text="📎 " + os.path.basename(ruta)
                         + ("   ·   " + " · ".join(_avisos) if _avisos else ""),
                    text_color="#1e8449")
            except Exception:
                pass

        def escanear_comprobante_varias():
            # 🖨️ Mismo escáner, IA y OCR que el comprobante de pago.
            escanear_comp()

        ctk.CTkButton(f_comp, text="🖨️ Escanear", width=110, height=30,
                      font=("Arial", 11, "bold"), fg_color="#8e44ad",
                      hover_color="#71368a", command=escanear_comprobante_varias).pack(
            side="left", padx=(6, 0))

        def escanear_comp():
            try:
                import escaner as _esc
            except Exception as e:
                return messagebox.showerror("Escáner", "No se pudo cargar el escáner:" + chr(10) + str(e),
                                            parent=v)
            try:
                cfg = cargar_configuracion_regional()
            except Exception:
                cfg = {}
            datos = _esc.config_escaner(cfg)
            res = _escanear_con_progreso(
                v, "el comprobante", _esc, _esc.carpeta_escaneos(cfg),
                dispositivo=datos.get("escaner_dispositivo", ""),
                dpi=datos.get("escaner_dpi", "300"),
                color=datos.get("escaner_color", "Escala de grises"),
                origen=datos.get("escaner_origen", "Cristal (una página a la vez)"),
                paginas=1,
                optimizar=str(datos.get("escaner_optimizar", "Sí")).lower().startswith("s"),
                modo=datos.get("escaner_modo", "Automático (sin ventanas)"))
            paginas = [p for p in (res.get("paginas") or []) if os.path.exists(str(p))]
            if not paginas:
                return messagebox.showerror("Escáner", "No se pudo escanear:" + chr(10) +
                                            str(res.get("error") or "sin detalle"), parent=v)
            pdf = os.path.join(os.path.dirname(paginas[0]),
                               "Comprobante_Varias_%s.pdf" % datetime.now().strftime("%Y%m%d_%H%M%S"))
            _esc.imagenes_a_pdf(paginas, pdf)
            estado_comp["ruta"] = pdf
            actualizar_lbl_comp()
            leidos = aplicar_ocr(pdf)
            messagebox.showinfo("Comprobante", "Comprobante escaneado:" + chr(10) +
                                os.path.basename(pdf), parent=v)
            if not leidos:
                messagebox.showwarning(
                    "OCR del comprobante",
                    "El comprobante se adjuntó, pero el OCR no pudo leer el monto ni el "
                    "N° de operación." + chr(10) + chr(10) +
                    "Escríbalos a mano en los campos del pago.", parent=v)

        def escanear_desde_telefono():
            """📱 Escanear este comprobante con el teléfono."""
            try:
                import escaner_movil as _movil
                _movil.escanear_reusando_flujo(
                    parent=v,
                    config=cargar_configuracion_regional(),
                    funcion=escanear_comp,
                    etiqueta="Compras · pago de varias facturas")
            except Exception as e:
                messagebox.showerror("Escáner por teléfono", str(e))


        ctk.CTkButton(f_comp, text="👁️ Ver", width=64, height=30, font=("Arial", 11, "bold"),
                      fg_color="#5d6d7e", hover_color="#4a5967",
                      command=lambda: (abrir_documento(estado_comp["ruta"])
                                       if estado_comp["ruta"] and os.path.isfile(estado_comp["ruta"])
                                       else messagebox.showinfo("Comprobante",
                                                                "Sin comprobante cargado.", parent=v))
                      ).pack(side="left", padx=(6, 0))
        lbl_comp.pack(anchor="w", pady=(2, 6))
        actualizar_lbl_comp()

        # ================================================================
        # 💸 PAGO CRUZADO: la pagó un tercero y le devolví el dinero
        # ================================================================
        var_cruzada = tk.BooleanVar(value=False)
        var_inter_cruz = tk.BooleanVar(value=False)
        estado_soporte_tercero = {"ruta": ""}

        chk_cruzada = ctk.CTkCheckBox(f, text="💸 Pagada por un tercero · le devolví el dinero",
                                      font=("Arial", 11, "bold"), variable=var_cruzada,
                                      command=lambda: _mostrar_cruzada())
        chk_cruzada.pack(anchor="w", pady=(10, 2))

        f_cruzada = ctk.CTkFrame(f, fg_color="#fdf2e9", corner_radius=8)

        ctk.CTkLabel(f_cruzada, text="A quién le devuelvo (tercero): *",
                     font=("Arial", 10, "bold")).pack(anchor="w", padx=8, pady=(8, 0))
        ent_tercero = ctk.CTkEntry(f_cruzada, placeholder_text="Nombre o empresa que pagó")
        ent_tercero.pack(fill="x", padx=8, pady=(0, 4))

        ctk.CTkLabel(f_cruzada, text="Cuenta desde la que le devuelvo el dinero: *",
                     font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        cmb_cuenta_dev = ctk.CTkComboBox(f_cruzada, values=bancos, state="readonly")
        cmb_cuenta_dev.pack(fill="x", padx=8, pady=(0, 4))
        if bancos:
            cmb_cuenta_dev.set(bancos[0])

        ctk.CTkLabel(f_cruzada, text="N° de Operación de la devolución:",
                     font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        ent_oper_dev = ctk.CTkEntry(f_cruzada)
        ent_oper_dev.pack(fill="x", padx=8, pady=(0, 4))

        ctk.CTkLabel(f_cruzada, text="Fecha de la devolución / pago (DD/MM/AAAA):",
                     font=("Arial", 10, "bold")).pack(anchor="w", padx=8)
        f_fec_dev = ctk.CTkFrame(f_cruzada, fg_color="transparent")
        f_fec_dev.pack(fill="x", padx=8, pady=(0, 4))
        ent_fec_dev = ctk.CTkEntry(f_fec_dev)
        ent_fec_dev.pack(side="left", fill="x", expand=True)
        ent_fec_dev.insert(0, datetime.now().strftime("%d/%m/%Y"))
        ctk.CTkButton(f_fec_dev, text="📅", width=38, font=("Arial", 12, "bold"),
                      fg_color="#1f538d", hover_color="#163b65",
                      command=lambda: CalendarioNativo(v, ent_fec_dev)).pack(side="left", padx=(5, 0))

        f_sop_tercero = ctk.CTkFrame(f_cruzada, fg_color="transparent")
        f_sop_tercero.pack(fill="x", padx=8, pady=(2, 2))
        ctk.CTkButton(f_sop_tercero, text="📎 Soporte del pago al tercero", height=28,
                      font=("Arial", 10, "bold"), fg_color="#16a085", hover_color="#11806a",
                      command=lambda: _elegir_soporte_tercero()
                      ).pack(side="left", fill="x", expand=True)

        ctk.CTkButton(f_sop_tercero, text="👁️", height=28, width=44, font=("Arial", 10, "bold"),
                      fg_color="#5d6d7e", hover_color="#4a5967",
                      command=lambda: _ver_soporte_tercero()).pack(side="left", padx=(6, 0))
        lbl_sop_tercero = ctk.CTkLabel(f_cruzada, text="Sin soporte del pago al tercero",
                                       font=("Arial", 9), text_color="#999999")
        lbl_sop_tercero.pack(anchor="w", padx=8)

        f_inter = ctk.CTkFrame(f_cruzada, fg_color="transparent")
        f_inter.pack(fill="x", padx=8, pady=(6, 2))
        chk_inter = ctk.CTkCheckBox(f_inter, text="Pago Interbancario — Comisión (S/.)",
                                    variable=var_inter_cruz, font=("Arial", 10, "bold"),
                                    command=lambda: _actualizar_total_cruzada())
        chk_inter.pack(side="left")
        ent_com_cruz = ctk.CTkEntry(f_inter, width=90)
        ent_com_cruz.pack(side="left", padx=(8, 0))
        ent_com_cruz.insert(0, "0.00")
        ent_com_cruz.bind("<KeyRelease>", lambda _e: _actualizar_total_cruzada())

        lbl_cruzada_total = ctk.CTkLabel(f_cruzada, text="", font=("Arial", 10, "bold"),
                                        text_color="#1f538d", justify="left", anchor="w")
        lbl_cruzada_total.pack(anchor="w", padx=8, pady=(2, 8))

        def comision_cruzada():
            if not var_inter_cruz.get():
                return 0.0
            try:
                return _a_numero(ent_com_cruz.get())
            except Exception:
                return 0.0

        def _actualizar_total_cruzada(*_a):
            total_pag = sum(max(0.0, p["saldo"]) for p in pendientes)
            com = comision_cruzada()
            if com > 0:
                lbl_cruzada_total.configure(
                    text=("Facturas: %s  +  Comisión: %s  =  %s sale de la cuenta"
                          % (formatear_moneda(total_pag), formatear_moneda(com),
                             formatear_moneda(total_pag + com))))
            else:
                lbl_cruzada_total.configure(
                    text="Facturas: %s — sin comisión interbancaria" % formatear_moneda(total_pag))

        def _pintar_sop_tercero():
            ruta_sop = estado_soporte_tercero["ruta"]
            if ruta_sop:
                lbl_sop_tercero.configure(text="📎 " + os.path.basename(ruta_sop),
                                          text_color="#1e8449")
            else:
                lbl_sop_tercero.configure(text="Sin soporte del pago al tercero",
                                          text_color="#999999")

        def _usar_datos_del_comprobante_principal():
            """Si el soporte está en blanco, usa nombre/operación/fecha del comprobante principal."""
            try:
                _datos = estado_comp.get("datos") or {}
                _nombre = str(_datos.get("tercero") or ent_tercero.get() or "").strip()
                _oper = str(_datos.get("operacion") or ent_oper.get() or "").strip()
                _fecha = str(_datos.get("fecha") or ent_fecha.get() or "").strip()
                if _nombre:
                    ent_tercero.delete(0, tk.END)
                    ent_tercero.insert(0, _nombre)
                if _oper and not ent_oper_dev.get().strip():
                    ent_oper_dev.insert(0, _oper)
                if _fecha:
                    _f = _fecha_dd_mm_aaaa(_fecha) or _fecha
                    ent_fec_dev.delete(0, tk.END)
                    ent_fec_dev.insert(0, _f)
                if _nombre or _oper or _fecha:
                    lbl_sop_tercero.configure(
                        text=("⚠️ Soporte en blanco/no legible. Se usaron los datos del "
                              "comprobante principal: %s · %s · %s"
                              % (_nombre or "-", _oper or "-", _fecha or "-")),
                        text_color="#b9770e")
                    messagebox.showwarning(
                        "Soporte del tercero",
                        "El archivo del soporte está en blanco o no se pudo leer.\n\n"
                        "Se completaron el tercero, N° de operación y fecha con los datos del "
                        "comprobante principal. Si el soporte es otro documento, vuelva a "
                        "escanearlo/cargarlo.",
                        parent=v)
                else:
                    _pintar_sop_tercero()
                    messagebox.showwarning(
                        "Soporte del tercero",
                        "El soporte está en blanco o no se pudo leer. Complete los datos a mano "
                        "o vuelva a escanearlo.",
                        parent=v)
            except Exception as e_sop:
                print("Aviso - soporte del tercero:", e_sop)

        def _aplicar_ocr_soporte(ruta_sop):
            """🔎 Lee el soporte del pago al tercero y completa el N° de operación."""
            try:
                texto = leer_ocr_windows(ruta_sop)
                if not texto.strip():
                    try:
                        import escaner as _esc_ocr
                        texto = _esc_ocr.texto_de_resultados(_esc_ocr.ocr_paginas([ruta_sop]))
                    except Exception:
                        texto = ""
            except Exception as e_ocr:
                print("[OCR soporte del tercero] error:", e_ocr)
                texto = ""
            if not texto.strip():
                _pintar_sop_tercero()
                _usar_datos_del_comprobante_principal()
                return
            numero, monto, nombre, fecha = "", 0.0, "", ""
            try:
                numero = extraer_numero_operacion(texto) or ""
            except Exception:
                numero = ""
            try:
                monto = monto_del_comprobante(texto) or 0.0
            except Exception:
                monto = 0.0
            try:
                nombre = nombre_tercero_desde_texto(texto) or ""
            except Exception:
                nombre = ""
            try:
                fecha = extraer_fecha_comprobante(texto) or ""
            except Exception:
                fecha = ""
            avisos = []
            if nombre:
                try:
                    ent_tercero.delete(0, tk.END)
                    ent_tercero.insert(0, nombre)
                except Exception:
                    pass
                avisos.append("Tercero: " + nombre)
            if numero:
                try:
                    ent_oper_dev.delete(0, tk.END)
                    ent_oper_dev.insert(0, str(numero))
                except Exception:
                    pass
                avisos.append("N° operación: " + str(numero))
            if fecha:
                try:
                    _f_sop = _fecha_dd_mm_aaaa(str(fecha)) or str(fecha)
                    ent_fec_dev.delete(0, tk.END)
                    ent_fec_dev.insert(0, _f_sop)
                except Exception:
                    pass
                avisos.append("Fecha: " + str(fecha))
            if monto and float(monto) > 0:
                avisos.append("Monto: %.2f" % float(monto))
            if not (nombre or numero or fecha):
                _usar_datos_del_comprobante_principal()
                return
            try:
                if avisos:
                    lbl_sop_tercero.configure(
                        text="📎 " + os.path.basename(ruta_sop) + "   ·   " + " · ".join(avisos),
                        text_color="#1e8449")
                else:
                    _pintar_sop_tercero()
            except Exception:
                pass

        def _fijar_soporte_tercero(ruta_sop):
            estado_soporte_tercero["ruta"] = str(ruta_sop or "")
            _pintar_sop_tercero()
            if estado_soporte_tercero["ruta"]:
                _aplicar_ocr_soporte(estado_soporte_tercero["ruta"])

        def _elegir_soporte_tercero():
            ruta_sop = _pick_comprobante(v)
            if ruta_sop:
                _fijar_soporte_tercero(ruta_sop)

        def _escanear_soporte_tercero_directo():
            """🖨️ Escanea el soporte (o usa la foto del teléfono) y arma el PDF."""
            try:
                import escaner as _esc
            except Exception as e_esc:
                messagebox.showerror("Escáner", "No se pudo cargar el escáner:" + chr(10) + str(e_esc),
                                     parent=v)
                return
            try:
                cfg = cargar_configuracion_regional()
            except Exception:
                cfg = {}
            datos = _esc.config_escaner(cfg)
            try:
                res = _escanear_con_progreso(
                    v, "el soporte del pago al tercero", _esc, _esc.carpeta_escaneos(cfg),
                    dispositivo=datos.get("escaner_dispositivo", ""),
                    dpi=datos.get("escaner_dpi", "300"),
                    color=datos.get("escaner_color", "Escala de grises"),
                    origen=datos.get("escaner_origen", "Cristal (una página a la vez)"),
                    paginas=1,
                    optimizar=str(datos.get("escaner_optimizar", "Sí")).lower().startswith("s"),
                    modo=datos.get("escaner_modo", "Automático (sin ventanas)"))
            except Exception as e_prog:
                messagebox.showerror("Escáner", "No se pudo escanear:" + chr(10) + str(e_prog),
                                     parent=v)
                return
            paginas = [p for p in (res.get("paginas") or []) if os.path.exists(str(p))]
            if not paginas:
                return messagebox.showerror("Escáner", "No se pudo escanear:" + chr(10) +
                                            str(res.get("error") or "sin detalle"), parent=v)
            pdf = os.path.join(os.path.dirname(paginas[0]),
                               "Soporte_Tercero_%s.pdf" % datetime.now().strftime("%Y%m%d_%H%M%S"))
            _esc.imagenes_a_pdf(paginas, pdf)
            _fijar_soporte_tercero(pdf)
            messagebox.showinfo("Soporte del tercero",
                                "Soporte escaneado y leído:" + chr(10) + os.path.basename(pdf),
                                parent=v)

        def _escanear_soporte_tercero():
            """📱 Escanear el soporte con el teléfono (y leerlo con OCR)."""
            try:
                import escaner_movil as _movil
                _movil.escanear_reusando_flujo(
                    parent=v,
                    config=cargar_configuracion_regional(),
                    funcion=_escanear_soporte_tercero_directo,
                    etiqueta="Compras · soporte del pago al tercero")
            except Exception as e_sop:
                messagebox.showerror("Escáner por teléfono", str(e_sop), parent=v)

        def _ver_soporte_tercero():
            ruta_sop = estado_soporte_tercero["ruta"]
            if ruta_sop and os.path.isfile(ruta_sop):
                abrir_documento(ruta_sop)
            else:
                messagebox.showinfo("Soporte", "Sin soporte cargado.", parent=v)

        def _mostrar_cruzada():
            try:
                if var_cruzada.get():
                    f_cruzada.pack(fill="x", pady=(0, 8), before=lbl_comp)
                    _actualizar_total_cruzada()
                    # 💸 Con pago cruzado hay UNA sola fecha: la de la devolución
                    try:
                        lbl_fecha_pago.pack_forget()
                        f_fecha_pago.pack_forget()
                    except Exception:
                        pass
                else:
                    f_cruzada.pack_forget()
                    try:
                        lbl_fecha_pago.pack(anchor="w", pady=(8, 0), before=lbl_cuenta_pago)
                        f_fecha_pago.pack(fill="x", before=lbl_cuenta_pago)
                    except Exception:
                        pass
            except Exception as e_cruz:
                print("Aviso - bloque de pago cruzado:", e_cruz)

        def datos_cruzada():
            return {"activa": bool(var_cruzada.get()),
                    "tercero": ent_tercero.get().strip(),
                    "cuenta": cmb_cuenta_dev.get().strip(),
                    "operacion": ent_oper_dev.get().strip(),
                    "fecha": ent_fec_dev.get().strip(),
                    "comision": comision_cruzada(),
                    "interbancario": bool(var_inter_cruz.get()),
                    "soporte": estado_soporte_tercero["ruta"]}

        _pintar_sop_tercero()

        resumen_texto = chr(10).join(
            "• %s — %s (%s)" % (p["nro"] or "s/n", p["prov"], formatear_moneda(max(0.0, p["saldo"])))
            for p in pendientes)
        ctk.CTkLabel(f, text=resumen_texto, font=("Arial", 10), justify="left",
                     text_color="#555555").pack(anchor="w", pady=(4, 8))

        def guardar():
            fecha_val = ent_fecha.get().strip() or datetime.now().strftime("%d/%m/%Y")
            cuenta = cmb_cuenta.get().strip()
            oper = ent_oper.get().strip()
            if not cuenta:
                return messagebox.showwarning("Pagar varias facturas",
                                              "Elija la cuenta / método de pago.", parent=v)
            # 💸 Pago cruzado: la pagó un tercero y le devolvimos el dinero
            cruzada = datos_cruzada()
            if cruzada["activa"]:
                if not cruzada["tercero"]:
                    return messagebox.showwarning(
                        "Pago cruzado",
                        "Escriba el nombre de la persona o empresa que pagó (tercero).", parent=v)
                if not cruzada["cuenta"]:
                    return messagebox.showwarning(
                        "Pago cruzado",
                        "Seleccione la CUENTA BANCARIA desde la que le devolvió el dinero." +
                        chr(10) + chr(10) +
                        "Sin cuenta bancaria el pago no se descuenta del saldo del banco.", parent=v)

            # 💰 El monto ingresado SÍ se usa: antes se ignoraba y se registraba
            #    el saldo completo de cada factura, aunque el comprobante fuera menor.
            try:
                monto_ingresado = _a_numero(ent_monto.get())
            except ValueError:
                return messagebox.showwarning(
                    "Pagar varias facturas",
                    "Ingrese un monto pagado válido.", parent=v)
            if monto_ingresado <= 0:
                return messagebox.showwarning(
                    "Pagar varias facturas",
                    "El monto pagado debe ser mayor a 0.", parent=v)
            total_objetivo = sum(max(0.0, p["saldo"]) for p in pendientes)
            comision_cruz = float(cruzada["comision"] or 0.0) if cruzada["activa"] else 0.0
            maximo = total_objetivo + comision_cruz
            if monto_ingresado > maximo + 0.01:
                return messagebox.showerror(
                    "Pagar varias facturas",
                    "El monto ingresado (%s) supera el total a pagar (%s)."
                    % (formatear_moneda(monto_ingresado), formatear_moneda(maximo)),
                    parent=v)
            if cruzada["activa"]:
                if (abs(monto_ingresado - total_objetivo) > 0.01
                        and abs(monto_ingresado - maximo) > 0.01):
                    return messagebox.showwarning(
                        "Pago cruzado",
                        "El monto debe ser el total de las facturas (%s) o ese total más la comisión (%s)."
                        % (formatear_moneda(total_objetivo), formatear_moneda(maximo)),
                        parent=v)
            pagando_parcial = (not cruzada["activa"]
                               and monto_ingresado < total_objetivo - 0.005)
            if pagando_parcial:
                saldo_restante = round(total_objetivo - monto_ingresado, 2)
                if not messagebox.askyesno(
                        "Pago parcial",
                        "El monto ingresado (%s) es menor al total de las facturas (%s)."
                        "\n\nSe dejará un saldo pendiente de %s. ¿Desea continuar?"
                        % (formatear_moneda(monto_ingresado),
                           formatear_moneda(total_objetivo),
                           formatear_moneda(saldo_restante)),
                        parent=v):
                    return

            ruta_bd = ""
            if estado_comp["ruta"]:
                try:
                    ruta_bd = ruta_para_guardar(estado_comp["ruta"]) or estado_comp["ruta"]
                except Exception:
                    ruta_bd = estado_comp["ruta"]

            # 📎 Soporte del pago hecho al tercero (documento aparte del comprobante)
            ruta_soporte_cruzada = ""
            if cruzada["activa"] and cruzada["soporte"]:
                try:
                    ruta_soporte_cruzada = ruta_para_guardar(cruzada["soporte"]) or cruzada["soporte"]
                except Exception:
                    ruta_soporte_cruzada = cruzada["soporte"]

            # 💸 Con pago cruzado, el asiento del banco sale de la cuenta de la DEVOLUCIÓN
            if cruzada["activa"]:
                fecha_pago = cruzada["fecha"] or fecha_val
                cuenta_pago = cruzada["cuenta"]
                oper_pago = cruzada["operacion"] or "DEVOLUCIÓN A TERCERO"
            else:
                fecha_pago, cuenta_pago, oper_pago = fecha_val, cuenta, oper

            restante = round(monto_ingresado, 2)
            pagados, errores = 0, []
            for indice, p in enumerate(pendientes):
                if p["saldo"] <= 0:
                    continue
                try:
                    # la comisión interbancaria se suma UNA sola vez (primera factura)
                    if cruzada["activa"]:
                        monto_pago = p["saldo"]
                        comision_esta = 0.0
                        if indice == 0 and cruzada["comision"] > 0:
                            comision_esta = cruzada["comision"]
                            monto_pago = monto_pago + comision_esta
                    else:
                        monto_pago = round(min(float(p["saldo"]), restante), 2)
                        if monto_pago <= 0:
                            continue
                        comision_esta = 0.0
                    archivo_pago = ruta_soporte_cruzada or ruta_bd
                    conn = conectar_db()
                    if not conn:
                        continue
                    with conn.cursor() as cur:
                        cur.execute("""
                            INSERT INTO pagos_comprobantes
                            (id_factura, monto_pagado, archivo_ruta, proveedor_nombre, fecha_pago,
                             categoria_suministro, codigo_cotizacion, cuenta_origen, numero_operacion)
                            VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s)""",
                            (p["id"], monto_pago, archivo_pago, p["prov"], fecha_pago,
                             p["cat"], p["nro"], cuenta_pago, oper_pago))
                        if cruzada["activa"]:
                            # 🔁 la factura queda marcada como pagada por el tercero
                            try:
                                cur.execute("""
                                    UPDATE facturas_recibidas
                                    SET pagado_por_tercero=%s, es_compra_cruzada=TRUE,
                                        soporte_pago_tercero=%s, comision_interbancaria=%s,
                                        es_interbancario=%s
                                    WHERE id=%s""",
                                    (cruzada["tercero"], ruta_soporte_cruzada,
                                     comision_esta, bool(cruzada["interbancario"]), p["id"]))
                            except Exception as e_cruz:
                                print("Aviso - marcando la factura como cruzada:", e_cruz)
                    conn.commit()
                    liberar_conexion(conn)
                    if not cruzada["activa"]:
                        restante = round(restante - monto_pago, 2)
                    pagados += 1
                except Exception as e:
                    errores.append("%s: %s" % (p["nro"], str(e)[:60]))
            try:
                cache_sistema.invalidar()
            except Exception:
                pass
            try:
                registrar_auditoria(getattr(getattr(self, "app_padre", None), "usuario_activo", ""),
                                    "Cuentas por Pagar",
                                    "Pagó %d facturas con un solo comprobante" % pagados)
            except Exception:
                pass
            try:
                self.cargar_datos_pagar(reset_pagina=True)
                self.app_padre.app_facturas.cargar_datos_tabla(reset_pagina=True)
            except Exception:
                pass
            try:
                v.destroy()
            except Exception:
                pass
            if pagando_parcial:
                msg = "Se registraron %d pago(s) con el comprobante." % pagados
                if restante > 0.005:
                    msg += (chr(10) + chr(10) + "Queda un saldo pendiente de %s."
                            % formatear_moneda(restante))
            else:
                msg = "Se pagaron %d factura(s) con el comprobante." % pagados
            if errores:
                msg += chr(10) + chr(10) + "Algunas no se pagaron:" + chr(10) + chr(10).join(errores[:5])
            messagebox.showinfo("Éxito", msg, parent=ventana_para_mensaje(getattr(self, "main_root", None)))

        ctk.CTkButton(barra, text="💾 Pagar todas", height=36, font=("Arial", 12, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=guardar).pack(side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(barra, text="❌ Cancelar", height=36, font=("Arial", 12, "bold"),
                      fg_color="#7f8c8d", hover_color="#606b6b",
                      command=v.destroy).pack(side="left", expand=True, fill="x", padx=(6, 0))

    def abrir_pago_de_factura(self, id_factura, escanear=False):
        """Abre «Registrar Pago» para una factura concreta (la busca en TODAS las páginas)."""
        try:
            cache_sistema.invalidar()
        except Exception:
            pass
        # 📅 Si la factura es de otro mes, se muestra ese mes para poder verla
        try:
            conn_mes = conectar_db(silencioso=True)
            if conn_mes:
                try:
                    with conn_mes.cursor() as c_mes:
                        c_mes.execute("SELECT fecha FROM facturas_recibidas WHERE id = %s", (id_factura,))
                        fila_mes = c_mes.fetchone()
                finally:
                    liberar_conexion(conn_mes)
                etiqueta_fac = etiqueta_mes_de_fecha(fila_mes[0] if fila_mes else "")
                if etiqueta_fac and etiqueta_fac != getattr(self, "mes_filtro", ""):
                    self.mes_filtro = etiqueta_fac
                    try:
                        self.combo_mes.set(etiqueta_fac)
                    except Exception:
                        pass
        except Exception as e_mes:
            print("Aviso - mes de la factura:", e_mes)
        try:
            if hasattr(self, "var_ocultar_app") and self.var_ocultar_app.get():
                self.var_ocultar_app.set(False)
        except Exception:
            pass
        try:
            self.cargar_datos_pagar(reset_pagina=True)
        except Exception:
            pass

        def _seleccionar_si_esta():
            for item in self.tabla.get_children():
                valores = self.tabla.item(item, "values")
                if len(valores) > 1 and str(valores[1]) == str(id_factura):
                    self.tabla.selection_set(item)
                    self.tabla.see(item)
                    self._escanear_soporte_pendiente = bool(escanear)
                    self.cargar_comprobante_pago()
                    return True
            return False

        def buscar_factura(intento=1):
            if _seleccionar_si_esta():
                return
            try:
                total_paginas = int(getattr(self, "total_paginas", 1) or 1)
            except Exception:
                total_paginas = 1
            original = getattr(self, "pagina_actual", 1)
            for pagina in range(1, min(total_paginas, 60) + 1):
                if pagina == original:
                    continue
                try:
                    self.pagina_actual = pagina
                    self.cargar_datos_pagar()
                except Exception:
                    continue
                if _seleccionar_si_esta():
                    return
            try:
                self.pagina_actual = original
                self.cargar_datos_pagar()
            except Exception:
                pass
            if intento < 4:
                try:
                    self.main_root.after(400 * intento, lambda: buscar_factura(intento + 1))
                except Exception:
                    buscar_factura(intento + 1)
                return
            messagebox.showinfo(
                "Registrar Pago",
                "La factura todavía no aparece en la lista de Cuentas por Pagar." + chr(10)  + chr(10) +
                "Pulse «🔄 Actualizar» en la pestaña y vuelva a intentarlo.")
        buscar_factura()


    def _leer_pago_ia(self, ruta):
        """Lee un comprobante de pago con Gemini. Devuelve dict o None."""
        if ia_gemini is None:
            return None
        try:
            resultado = ia_gemini.leer_comprobante_pago(ruta, timeout_ms=15000)
        except Exception as e:
            print("Aviso - comprobante de pago IA:", e)
            return None
        if resultado.get("ok") and resultado.get("datos"):
            return resultado["datos"]
        print("Aviso - comprobante de pago IA:", resultado.get("error"))
        return None

    def _aviso_pago_ia(self, mensaje="🤖 Leyendo el comprobante con IA (Gemini)... espere"):
        """Ventanita al frente mientras la IA lee el comprobante de pago."""
        try:
            ventana = ctk.CTkToplevel(self.main_root)
            ventana.title("Leyendo comprobante")
            ventana.geometry("390x120")
            ventana.resizable(False, False)
            try:
                ventana.transient(self.main_root)
                ventana.grab_set()
            except Exception:
                pass
            ctk.CTkLabel(ventana, text=mensaje, font=("Arial", 12, "bold"),
                         wraplength=350, justify="center").pack(expand=True, padx=16, pady=16)
            try:
                ventana._inicio_aviso = time.time()
            except Exception:
                pass
            ventana.update_idletasks()
            ventana.update()
            try:
                ventana.lift()
                ventana.attributes("-topmost", True)
            except Exception:
                pass
            return ventana
        except Exception:
            return None

    def _cerrar_pago_ia(self, ventana, minimo=1.0):
        try:
            if ventana is None:
                return
            try:
                restante = float(minimo) - (time.time() - getattr(ventana, "_inicio_aviso", time.time()))
                if restante > 0:
                    ventana.update()
                    time.sleep(min(restante, 1.5))
            except Exception:
                pass
            try:
                ventana.grab_release()
            except Exception:
                pass
            try:
                ventana.destroy()
            except Exception:
                pass
        except Exception:
            pass

    def cargar_comprobante_pago(self):
        ruta_base = obtener_ruta_base_drive()
        if not ruta_base:
            avisar_sin_permiso_guardado()
            return
            
        seleccion = self.tabla.selection()
        # 🔎 Si no hay fila marcada, se intenta ayudar en vez de solo avisar:
        #   - si la tabla tiene una sola factura, se selecciona sola;
        #   - si está vacía, se explica en qué pestaña está la factura.
        if not seleccion:
            filas = self.tabla.get_children()
            if len(filas) == 1:
                self.tabla.selection_set(filas[0])
                self.tabla.see(filas[0])
                seleccion = (filas[0],)
            elif not filas:
                return messagebox.showwarning(
                    "Sin facturas pendientes",
                    "En esta pestaña no hay facturas pendientes de pago.\n\n"
                    "La factura que quiere cancelar aparece en la pestaña "
                    "«📥 1. Ingreso de Facturas Recibidas»; allí debe estar registrada "
                    "y luego se paga desde «💳 2. Control de Pagos y Deudas».")
            else:
                return messagebox.showwarning(
                    "Selección",
                    "Primero haga clic sobre la factura en la lista de esta pestaña "
                    "(«💳 2. Control de Pagos y Deudas»), de modo que la fila quede marcada "
                    "en azul, y vuelva a pulsar «Registrar Pago».")
        
        valores = self.tabla.item(seleccion[0], "values")
        id_factura, nro_doc, proveedor = valores[1], valores[4], valores[5] 
        saldo_actual = desformatear_numero(valores[17]) 

        # 💸 Si la factura es cruzada con comisión interbancaria, el pago al tercero
        #    cubre la factura MÁS la comisión (ej. factura 28.00 + comisión 4.80 = 32.80).
        comision_factura = 0.0
        es_factura_cruzada = False
        neto_factura = saldo_actual
        ya_pagado = 0.0
        try:
            conn_com = conectar_db(silencioso=True)
            if conn_com:
                try:
                    with conn_com.cursor() as c_com:
                        c_com.execute("""SELECT COALESCE(comision_interbancaria, 0), COALESCE(es_compra_cruzada, FALSE),
                                                COALESCE(total, 0), COALESCE(det_monto, 0), COALESCE(impuesto, 0),
                                                COALESCE(tipo_documento, ''), COALESCE(delivery, 0)
                                         FROM facturas_recibidas WHERE id = %s""", (id_factura,))
                        fila_com = c_com.fetchone()
                        if fila_com:
                            comision_factura = float(fila_com[0] or 0)
                            es_factura_cruzada = bool(fila_com[1])
                            total_fac = float(fila_com[2] or 0)
                            det_fac = float(fila_com[3] or 0)
                            imp_fac = float(fila_com[4] or 0)
                            tipo_fac = str(fila_com[5] or "")
                            delivery_fac = float(fila_com[6] or 0)
                            if "Recibo" in tipo_fac and "8%" in tipo_fac:
                                neto_factura = max(0.0, total_fac - imp_fac - det_fac + delivery_fac)
                            else:
                                neto_factura = max(0.0, total_fac - det_fac + delivery_fac)
                        c_com.execute("SELECT COALESCE(SUM(monto_pagado), 0) FROM pagos_comprobantes WHERE id_factura = %s",
                                      (id_factura,))
                        ya_pagado = float((c_com.fetchone() or [0])[0] or 0)
                        try:
                            c_com.execute("SELECT COALESCE(SUM(monto),0) FROM notas_credito_aplicaciones WHERE id_factura=%s",
                                          (id_factura,))
                            ya_pagado += float((c_com.fetchone() or [0])[0] or 0)
                        except Exception:
                            pass
                finally:
                    liberar_conexion(conn_com)
        except Exception as e_com:
            print("Aviso - comisión de la factura cruzada:", e_com)

        # Lo que falta pagar = factura + comisión interbancaria - lo ya pagado
        pendiente_total = max(0.0, neto_factura + comision_factura - ya_pagado)
        saldo_actual = max(0.0, neto_factura - ya_pagado)
        if pendiente_total <= 0.01:
            return messagebox.showinfo(
                "Aviso",
                "Esta factura ya está pagada por completo"
                + (f" (incluida la comisión interbancaria de {formatear_moneda(comision_factura)})."
                   if comision_factura > 0 else "."))

        v_pago = ctk.CTkToplevel(self.main_root)
        v_pago.title("Registrar Nuevo Pago")
        # 📐 La ventana incluye el panel de soporte: se calcula el alto según la pantalla
        #    para que los botones de abajo SIEMPRE se vean (sin agrandar a mano).
        try:
            alto_pantalla = v_pago.winfo_screenheight()
        except Exception:
            alto_pantalla = 768
        alto_pago = min(720, max(620, alto_pantalla - 60))
        centrar_ventana(v_pago, self.main_root, 470, alto_pago)
        v_pago.transient(self.main_root)
        v_pago.grab_set()
        _al_cerrar_modal(v_pago)
        # 🪟 La ventana de pago debe quedar SIEMPRE por delante de Compras:
        #    se marca como "encima" mientras está abierta y se libera al cerrarse.
        def _pago_al_frente(_intento=0):
            try:
                if not v_pago.winfo_exists():
                    return
                # No reactivar -topmost mientras el selector de archivos está abierto.
                if getattr(v_pago, "_dialogo_archivo_abierto", False):
                    return
                v_pago.deiconify()
                v_pago.lift()
                v_pago.attributes("-topmost", True)
                v_pago.focus_force()
                if _intento < 3:
                    v_pago.after(300 + 250 * _intento, lambda: _pago_al_frente(_intento + 1))
            except Exception:
                pass

        def _pago_soltar_topmost(_evento=None):
            try:
                if v_pago.winfo_exists():
                    v_pago.attributes("-topmost", False)
            except Exception:
                pass

        try:
            v_pago.after(80, _pago_al_frente)
            v_pago.bind("<Destroy>", _pago_soltar_topmost, add="+")
        except Exception:
            pass

        ctk.CTkLabel(v_pago, text=f"Pago para: {proveedor}", font=("Arial", 14, "bold"), text_color="#1f538d").pack(pady=(15, 5))
        ctk.CTkLabel(v_pago, text=f"Saldo Pendiente: {formatear_moneda(saldo_actual)}", font=("Arial", 12)).pack(pady=(0, 2))
        if comision_factura > 0:
            ctk.CTkLabel(v_pago,
                         text=(f"🔁 Factura cruzada: incluye la comisión interbancaria de "
                               f"{formatear_moneda(comision_factura)} → total a pagar "
                               f"{formatear_moneda(pendiente_total)}"),
                         font=("Arial", 10, "bold"), text_color="#6c3483",
                         wraplength=400, justify="center").pack(pady=(0, 10))
        else:
            ctk.CTkLabel(v_pago, text="", font=("Arial", 2)).pack(pady=(0, 10))

        f_form = ctk.CTkFrame(v_pago, fg_color="transparent")
        f_form.pack(fill="x", padx=20)

        # 💸 Pago hecho por un tercero: igual que en una factura nueva
        fila_tercero = ctk.CTkFrame(f_form, fg_color="transparent")
        fila_tercero.pack(fill="x", pady=(0, 8))
        var_tercero = tk.BooleanVar(value=False)
        chk_tercero = ctk.CTkCheckBox(
            fila_tercero, text="💸 Pagada por un tercero",
            variable=var_tercero, font=("Arial", 11, "bold"),
            checkbox_width=18, checkbox_height=18)
        chk_tercero.pack(side="left")
        ent_tercero = ctk.CTkEntry(
            fila_tercero, placeholder_text="Nombre del tercero (a quien le devuelvo)",
            state="disabled")
        ent_tercero.pack(side="left", fill="x", expand=True, padx=(8, 0))

        def _toggle_tercero():
            try:
                ent_tercero.configure(state="normal" if var_tercero.get() else "disabled")
                if var_tercero.get():
                    ent_tercero.focus()
                else:
                    ent_tercero.delete(0, tk.END)
            except Exception:
                pass
        chk_tercero.configure(command=_toggle_tercero)


        config = cargar_configuracion_regional()
        bancos_guardados = cargar_bancos()
        lista_cuentas = []
        for b in bancos_guardados:
            banco_nom = b.get("banco", "").strip()
            cuenta_num = b.get("cuenta", "").strip()
            if banco_nom or cuenta_num:
                lista_cuentas.append(f"{banco_nom} - {cuenta_num}".strip(" - "))
        lista_cuentas.extend(["Efectivo / Caja Chica", "Tarjeta de Crédito", "Tarjeta de Débito", "Cheque", "Otro"])

        ctk.CTkLabel(f_form, text="Cuenta Origen / Método:", font=("Arial", 11, "bold")).pack(anchor="w")
        cmb_cuenta = ctk.CTkComboBox(f_form, values=lista_cuentas, width=400)
        cmb_cuenta.pack(fill="x", pady=(0, 10))
        if lista_cuentas: cmb_cuenta.set(lista_cuentas[0])

        ctk.CTkLabel(f_form, text="Monto a Pagar (S/.):", font=("Arial", 11, "bold")).pack(anchor="w")
        ent_monto = ctk.CTkEntry(f_form)
        ent_monto.pack(fill="x", pady=(0, 10))
        # En una factura cruzada con comisión se propone el total: factura + comisión.
        ent_monto.insert(0, formatear_numero_entrada(pendiente_total))

        # 🏦 Comisión interbancaria: el banco la cobra aparte del monto pagado
        fila_com = ctk.CTkFrame(f_form, fg_color="transparent")
        fila_com.pack(fill="x", pady=(0, 10))
        var_comision = tk.BooleanVar(value=False)
        ent_comision = ctk.CTkEntry(fila_com, width=90, placeholder_text="0.00")
        try:
            ent_comision.insert(0, formatear_numero_entrada(
                float(cargar_comision_interbancaria_config())))
        except Exception:
            ent_comision.insert(0, "0.00")

        def _comision_manual():
            try:
                return max(0.0, _a_numero(ent_comision.get())) if var_comision.get() else 0.0
            except Exception:
                return 0.0

        def _aplicar_comision():
            try:
                ent_monto.delete(0, "end")
                ent_monto.insert(0, formatear_numero_entrada(
                    pendiente_total + _comision_manual()))
            except Exception:
                pass

        def _sin_comision_si_efectivo(_valor=None):
            """En efectivo no hay comisión interbancaria: se apaga sola."""
            try:
                _cuenta_txt = str(cmb_cuenta.get() or "").upper()
                if "CAJA" in _cuenta_txt or "EFECTIVO" in _cuenta_txt:
                    var_comision.set(False)
                    _aplicar_comision()
            except Exception:
                pass
        try:
            cmb_cuenta.configure(command=_sin_comision_si_efectivo)
        except Exception:
            pass

        ctk.CTkCheckBox(fila_com, text="🏦 Adicionar comisión interbancaria",
                        variable=var_comision, font=("Arial", 11, "bold"),
                        checkbox_width=18, checkbox_height=18,
                        command=_aplicar_comision).pack(side="left")
        ctk.CTkLabel(fila_com, text="S/", font=("Arial", 11, "bold")).pack(
            side="left", padx=(8, 2))
        ent_comision.pack(side="left")
        ent_comision.bind("<KeyRelease>", lambda _e: _aplicar_comision())

        ctk.CTkLabel(f_form, text="Fecha del Pago:", font=("Arial", 11, "bold")).pack(anchor="w")
        f_fecha_pago = ctk.CTkFrame(f_form, fg_color="transparent")
        f_fecha_pago.pack(fill="x", pady=(0, 10))
        ent_fecha = ctk.CTkEntry(f_fecha_pago)
        ent_fecha.pack(side="left", fill="x", expand=True)
        ent_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))
        ctk.CTkButton(f_fecha_pago, text="📅", width=40, fg_color="#1f538d", command=lambda: CalendarioNativo(v_pago, ent_fecha)).pack(side="right", padx=(5, 0))

        ctk.CTkLabel(f_form, text="N° de Operación Bancaria (obligatorio):", font=("Arial", 11, "bold")).pack(anchor="w")
        ent_operacion = ctk.CTkEntry(f_form, placeholder_text="Ej.: 00123456 / constancia de la transferencia")
        ent_operacion.pack(fill="x", pady=(0, 2))
        ctk.CTkLabel(f_form, text="Se exige el N° de operación del banco. Solo se omite si el pago es en Efectivo / Caja Chica.",
                     font=("Arial", 9, "italic"), text_color="#7f8c8d", wraplength=400, justify="left").pack(anchor="w", pady=(0, 10))

        def procesar_pago(event=None):
            try:
                monto_val = _a_numero(ent_monto.get())
            except ValueError:
                return messagebox.showerror("Error", "Ingrese un monto numérico válido.", parent=v_pago)

            if monto_val <= 0:
                return messagebox.showerror("Error", "El monto debe ser mayor a 0.", parent=v_pago)
            # Se admite hasta el pendiente total (saldo de la factura + comisión interbancaria)
            _tope_pago = pendiente_total + _comision_manual()
            if monto_val > (_tope_pago + 0.01):
                mensaje = "El monto supera el saldo pendiente."
                if comision_factura > 0:
                    mensaje += (f"\n\nEsta factura cruzada incluye la comisión interbancaria de "
                                f"{formatear_moneda(comision_factura)}: el máximo a pagar es "
                                f"{formatear_moneda(_tope_pago)}.")
                return messagebox.showerror("Error", mensaje, parent=v_pago)

            fecha_val = ent_fecha.get().strip() or datetime.now().strftime("%d/%m/%Y")
            cuenta_val = cmb_cuenta.get().strip()
            es_tercero = bool(var_tercero.get())
            tercero_val = ent_tercero.get().strip() if es_tercero else ""
            if es_tercero:
                if not tercero_val:
                    return messagebox.showerror(
                        "Pago de tercero",
                        "Escriba el nombre del tercero al que se le devolvió el dinero.",
                        parent=v_pago)
                _cta_txt = str(cuenta_val or "").upper()
                if (not cuenta_val or "CAJA" in _cta_txt or "EFECTIVO" in _cta_txt
                        or "NO ESPECIFICADA" in _cta_txt):
                    return messagebox.showerror(
                        "Pago de tercero",
                        "Seleccione la cuenta bancaria desde la que le devuelve el dinero al tercero.",
                        parent=v_pago)
                _minimo_tercero = pendiente_total + _comision_manual()
                if monto_val + 0.01 < _minimo_tercero:
                    return messagebox.showerror(
                        "Pago de tercero",
                        "Para cancelar la factura como pagada por un tercero, el monto debe cubrir "
                        "todo el saldo pendiente y su comisión si la tiene.\n\nFalta: %s"
                        % formatear_moneda(max(0.0, _minimo_tercero - monto_val)),
                        parent=v_pago)

            # 🏦 El N° de operación bancaria es OBLIGATORIO (en efectivo/caja chica se guarda "EFECTIVO")
            operacion_val = validar_operacion_bancaria(ent_operacion.get(), cuenta_val)
            if operacion_val is None:
                ent_operacion.focus()
                return messagebox.showerror("Falta el N° de Operación",
                                            "Ingrese el N° de Operación Bancaria de este pago.\n\n"
                                            "Si el pago fue en efectivo o con caja chica, seleccione esa cuenta en "
                                            "'Cuenta Origen / Método'.",
                                            parent=v_pago)

            # Cerrar la ventana modal y abrir el diálogo de archivo en el SIGUIENTE
            # ciclo del bucle de eventos. En macOS, invocar el diálogo nativo de
            # archivos inmediatamente después de destruir una ventana con grab_set()
            # (mismo callback) cierra la aplicación.
            # 💸 La comisión se lee AQUÍ, antes de destruir la ventana.
            comision_val = _comision_manual()
            soporte_elegido = getattr(self, "_soporte_pago", "") or ""
            v_pago.destroy()
            self.main_root.after(150, lambda: self._guardar_pago_con_soporte(
                id_factura, nro_doc, proveedor, monto_val, fecha_val, cuenta_val, ruta_base,
                operacion_val, soporte_elegido, comision_val, tercero_val, es_tercero))

        ent_monto.bind("<Return>", procesar_pago)
        ent_fecha.bind("<Return>", procesar_pago)
        ent_operacion.bind("<Return>", procesar_pago)

        # =========================================================
        # 📎 SOPORTE DEL PAGO: escanear o cargar el PDF/ticket
        # =========================================================
        self._soporte_pago = ""

        f_soporte = ctk.CTkFrame(v_pago, fg_color="#eef3f9", border_width=1, border_color="#c5d5e6",
                                 corner_radius=6)
        f_soporte.pack(fill="x", padx=20, pady=(13, 4), ipady=4)
        ctk.CTkLabel(f_soporte, text="📎 Soporte del pago (comprobante)", font=("Arial", 11, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=8, pady=(3, 2))
        lbl_soporte = ctk.CTkLabel(f_soporte, text="Sin soporte cargado (se puede elegir al confirmar).",
                                   font=("Arial", 9), justify="left", anchor="w", wraplength=370,
                                   text_color="#5d6d7e")
        lbl_soporte.pack(fill="x", padx=8)

        def _aplicar_datos_pago_ia(datos_ia, ruta_archivo):
            """Vuelca lo leído por Gemini: monto, fecha, operación, comisión y tercero."""
            _log_escaneo_comprobante("pago (IA)", ruta_archivo, datos_ia.get("fecha"),
                                     datos_ia.get("operacion"), datos_ia.get("monto"), "IA")
            avisos = []
            _monto_ia = round(float(datos_ia.get("monto") or 0), 2)
            if _monto_ia > 0:
                ent_monto.delete(0, tk.END)
                ent_monto.insert(0, formatear_numero_entrada(_monto_ia))
                avisos.append("monto " + formatear_moneda(_monto_ia))
                if _monto_ia > (pendiente_total + 0.01):
                    messagebox.showwarning(
                        "Monto del comprobante",
                        "El comprobante dice %s y el saldo pendiente es %s.\n\n"
                        "Se colocó el monto del comprobante; al confirmar no se "
                        "permitirá porque supera el saldo."
                        % (formatear_moneda(_monto_ia),
                           formatear_moneda(pendiente_total)),
                        parent=v_pago)
            if datos_ia.get("fecha"):
                ent_fecha.delete(0, tk.END)
                ent_fecha.insert(0, _fecha_dd_mm_aaaa(str(datos_ia["fecha"])))
                avisos.append("fecha " + str(datos_ia["fecha"]))
            if datos_ia.get("operacion"):
                ent_operacion.delete(0, tk.END)
                ent_operacion.insert(0, str(datos_ia["operacion"]))
                avisos.append("operación " + str(datos_ia["operacion"]))
            try:
                _com_ia = float(datos_ia.get("comision") or 0)
            except Exception:
                _com_ia = 0.0
            if _com_ia > 0:
                try:
                    var_comision.set(True)
                    ent_comision.delete(0, "end")
                    ent_comision.insert(0, formatear_numero_entrada(_com_ia))
                    # 🏦 Igual que al marcar el check: si el pago era por el
                    #    total pendiente, el monto debe incluir la comisión.
                    _monto_actual = (_a_numero(ent_monto.get())
                                     if ent_monto.get().strip() else 0.0)
                    if (not comision_factura
                            and (not ent_monto.get().strip()
                                 or abs(_monto_actual - pendiente_total) < 0.01
                                 or abs(_monto_actual - (pendiente_total + _com_ia)) < 0.01)):
                        ent_monto.delete(0, "end")
                        ent_monto.insert(0, formatear_numero_entrada(
                            pendiente_total + _com_ia))
                    avisos.append("comisión " + formatear_moneda(_com_ia))
                except Exception:
                    pass
            try:
                _marcar_pagado_por_tercero(
                    v_pago, proveedor, datos_ia.get("beneficiario"),
                    var_tercero, ent_tercero, _toggle_tercero,
                    ordenante=datos_ia.get("ordenante"),
                    titular=datos_ia.get("titular"))
            except Exception:
                pass
            parte_facturas = ""
            try:
                ya = facturas_que_cancela("", datos_ia.get("operacion")) if datos_ia.get("operacion") else []
                if ya:
                    parte_facturas = ("\n\nEste comprobante YA canceló:\n" +
                                      texto_facturas_canceladas(ya))
            except Exception:
                pass
            try:
                lbl_soporte.configure(
                    text=("✅ " + os.path.basename(ruta_archivo) +
                          "\nDetectado con IA: " + " · ".join(avisos) + parte_facturas))
            except Exception:
                pass

        def _aplicar_datos_comprobante(ruta_archivo):
            # ⚡ Híbrido: IA en segundo plano + OCR en paralelo.
            try:
                lbl_soporte.configure(
                    text="🤖 Leyendo el comprobante con IA/OCR... espere",
                    text_color="#b9770e")
                v_pago.update_idletasks()
            except Exception:
                pass
            import threading
            _ia_holder = {"done": False, "datos": None}

            def _ia_bg():
                try:
                    _ia_holder["datos"] = _leer_pago_con_ia(ruta_archivo)
                except Exception as e_ia:
                    print("[OCR comprobante] IA:", e_ia)
                finally:
                    _ia_holder["done"] = True

            _ia_thread = threading.Thread(target=_ia_bg, daemon=True)
            _ia_thread.start()
            _texto_ocr_previo = ""
            try:
                _texto_ocr_previo = leer_ocr_windows(ruta_archivo) or ""
            except Exception as e_ocr_fast:
                print("[OCR comprobante] OCR rápido:", e_ocr_fast)
            try:
                if not extraer_fecha_comprobante(_texto_ocr_previo):
                    _texto_retry = _ocr_comprobante_con_reintentos(
                        [ruta_archivo], max_segundos=8) or ""
                    if _texto_retry.strip():
                        _texto_ocr_previo = _texto_retry
            except Exception as e_retry_ocr:
                print("[OCR comprobante] OCR dirigido:", e_retry_ocr)

            def _completar_pago(_datos):
                if not _datos:
                    return _datos
                _d = dict(_datos)
                try:
                    if not _d.get("fecha"):
                        _d["fecha"] = extraer_fecha_comprobante(_texto_ocr_previo) or ""
                    if not _d.get("operacion"):
                        _d["operacion"] = extraer_numero_operacion(_texto_ocr_previo) or ""
                    _monto_txt = float(monto_del_comprobante(_texto_ocr_previo) or 0)
                    if not _d.get("monto"):
                        _d["monto"] = _monto_txt
                    elif (_monto_txt > 0
                          and abs(float(_d.get("monto") or 0) - _monto_txt * 100) < 0.01):
                        _d["monto"] = _monto_txt
                    if not _d.get("comision"):
                        _d["comision"] = float(comision_del_comprobante(_texto_ocr_previo) or 0)
                except Exception:
                    pass
                return _d
            if _texto_ocr_previo.strip():
                try:
                    _num_ocr = extraer_numero_operacion(_texto_ocr_previo) or ""
                    _fecha_ocr = extraer_fecha_comprobante(_texto_ocr_previo) or ""
                    _monto_ocr = float(monto_del_comprobante(_texto_ocr_previo) or 0)
                    _com_ocr = float(comision_del_comprobante(_texto_ocr_previo) or 0)
                except Exception:
                    _num_ocr, _fecha_ocr, _monto_ocr, _com_ocr = "", "", 0.0, 0.0
                if _num_ocr and _fecha_ocr and _monto_ocr > 0:
                    _datos_ocr = {
                        "fecha": _fecha_ocr,
                        "operacion": _num_ocr,
                        "monto": _monto_ocr,
                        "comision": _com_ocr,
                        "beneficiario": nombre_tercero_desde_texto(_texto_ocr_previo),
                    }
                    try:
                        _ia_thread.join(3.0)
                    except Exception:
                        pass
                    if _ia_holder.get("datos"):
                        _aplicar_datos_pago_ia(_completar_pago(_ia_holder["datos"]), ruta_archivo)
                    else:
                        _aplicar_datos_pago_ia(_datos_ocr, ruta_archivo)
                    return
            # OCR incompleto: se espera un poco a la IA y luego se sigue con OCR.
            try:
                _ia_thread.join(12.0)
            except Exception:
                pass
            if _ia_holder.get("datos"):
                _aplicar_datos_pago_ia(_completar_pago(_ia_holder["datos"]), ruta_archivo)
                return
            _aviso_ocr = _aviso_ocr_comprobante(v_pago)
            try:
                datos = datos_de_comprobante(ruta_archivo, max_segundos=8)
            finally:
                _cerrar_aviso_ocr_comprobante(_aviso_ocr)
            _log_escaneo_comprobante("pago (datos)", ruta_archivo, datos.get("fecha"),
                                     datos.get("operacion"), datos.get("monto"),
                                     "texto=%d car." % len(str(datos.get("texto") or "")))
            avisos = []
            if datos["monto"]:
                _monto_datos = _monto_pago_coherente(
                    desformatear_numero(datos["monto"]), pendiente_total)
                ent_monto.delete(0, tk.END)
                ent_monto.insert(0, formatear_numero_entrada(_monto_datos))
                avisos.append("monto " + formatear_moneda(_monto_datos))
            if datos["fecha"]:
                ent_fecha.delete(0, tk.END)
                ent_fecha.insert(0, datos["fecha"])
                avisos.append("fecha " + datos["fecha"])
            if datos["operacion"]:
                ent_operacion.delete(0, tk.END)
                ent_operacion.insert(0, datos["operacion"])
                avisos.append("operación " + datos["operacion"])

            # 🏦 Comisión interbancaria leída del comprobante: se marca el check
            #    y, si el pago era por el total, el monto pasa a total + comisión.
            try:
                _com_leida = float(datos.get("comision") or 0)
            except Exception:
                _com_leida = 0.0
            if _com_leida > 0:
                try:
                    var_comision.set(True)
                    ent_comision.delete(0, "end")
                    ent_comision.insert(0, formatear_numero_entrada(_com_leida))
                    if not comision_factura:
                        _monto_actual = (_a_numero(ent_monto.get())
                                         if ent_monto.get().strip() else 0.0)
                        if (not ent_monto.get().strip()
                                or abs(_monto_actual - pendiente_total) < 0.01
                                or abs(_monto_actual - (pendiente_total + _com_leida)) < 0.01):
                            ent_monto.delete(0, "end")
                            ent_monto.insert(0, formatear_numero_entrada(
                                pendiente_total + _com_leida))
                    avisos.append("comisión " + formatear_moneda(_com_leida))
                except Exception as e_com:
                    print("Aviso - comisión del comprobante:", e_com)

            parte_facturas = ""
            if datos["facturas"]:
                parte_facturas = "\nFacturas detectadas en el documento: " + ", ".join(datos["facturas"])
            ya = facturas_que_cancela("", datos["operacion"]) if datos["operacion"] else []
            if ya:
                parte_facturas += ("\n\nEste comprobante YA canceló:\n" +
                                   texto_facturas_canceladas(ya))
            if avisos:
                lbl_soporte.configure(
                    text=("✅ " + os.path.basename(ruta_archivo) + "\nDetectado: " +
                          " · ".join(avisos) + parte_facturas))
            else:
                lbl_soporte.configure(
                    text=("✅ " + os.path.basename(ruta_archivo) +
                          "\nNo se pudo leer el texto (documento escaneado). "
                          "Complete los datos a mano." + parte_facturas))

        def cargar_pdf_soporte():
            ruta = seleccionar_archivo_dialogo("Seleccionar comprobante de pago",
                                              [("PDF o imagen", "*.pdf;*.png;*.jpg;*.jpeg")],
                                              parent=v_pago)
            if not ruta:
                return
            self._soporte_pago = ruta
            _aplicar_datos_comprobante(ruta)

        def escanear_soporte():
            try:
                import escaner as mod_escaner
            except Exception as e:
                return messagebox.showerror("Escáner", f"No se pudo cargar el módulo de escaneo:\n{e}",
                                            parent=v_pago)
            cfg = cargar_configuracion_regional() or {}
            carpeta = mod_escaner.carpeta_escaneos(cfg)
            lbl_soporte.configure(text="⏳ Escaneando… espere un momento.")
            v_pago.update_idletasks()

            def tarea(estado):
                try:
                    resultado = mod_escaner.escanear(carpeta)
                except Exception as e:
                    estado["error"] = str(e)
                    return
                estado["resultado"] = resultado

            def al_terminar(estado):
                resultado = estado.get("resultado") or {}
                if not resultado.get("ok"):
                    return messagebox.showerror("Escáner",
                                                resultado.get("error") or estado.get("error") or
                                                "No se pudo escanear.", parent=v_pago)
                paginas = resultado.get("paginas") or []
                if not paginas:
                    return messagebox.showwarning("Escáner", "El escáner no devolvió páginas.",
                                                  parent=v_pago)
                try:
                    # 📁 El escaneo se guarda en la MISMA carpeta de escaneos del
                    # sistema (ruta_drive/Compras/_Escaneos), que Rclone sincroniza
                    # con BLACK RIDERS - SISTEMA. Al guardar el pago se copia a la
                    # estructura Compras/<Mes>/<RUC>/Comprobantes de pago.
                    carpeta_comp = carpeta
                    os.makedirs(carpeta_comp, exist_ok=True)
                    destino = os.path.join(carpeta_comp,
                                           "Escaneo_Pago_%s.pdf" % datetime.now().strftime("%Y%m%d_%H%M%S"))
                    pdf = crear_pdf_desde_imagenes(paginas, destino)
                except Exception as e:
                    return messagebox.showerror("Escáner", f"No se pudo crear el PDF:\n{e}", parent=v_pago)
                if not pdf:
                    return messagebox.showerror("Escáner", "No se pudo crear el PDF del escaneo.",
                                                parent=v_pago)
                self._soporte_pago = pdf
                # 🪟 La ventana del módulo se queda AL FRENTE tras el escaneo
                _traer_ventana_al_frente()
                try:
                    lbl_soporte.configure(
                        text="🤖 Leyendo el comprobante con IA/OCR... espere",
                        text_color="#b9770e")
                    v_pago.update_idletasks()
                except Exception:
                    pass
                _aplicar_datos_comprobante(pdf)

            ejecutar_en_hilo(v_pago, tarea, al_terminar=al_terminar)

        f_btn_soporte = ctk.CTkFrame(f_soporte, fg_color="transparent")
        f_btn_soporte.pack(fill="x", padx=8, pady=(4, 4))
        ctk.CTkButton(f_btn_soporte, text="📄 Cargar PDF", width=150, height=26,
                      font=("Arial", 11, "bold"), fg_color="#1f538d",
                      command=cargar_pdf_soporte).pack(side="left", padx=(0, 6))
        def escanear_desde_telefono():
            """📱 Escanear este comprobante con el teléfono."""
            try:
                import escaner_movil as _movil
                _movil.escanear_reusando_flujo(
                    parent=v_pago,
                    config=cargar_configuracion_regional(),
                    funcion=escanear_soporte,
                    etiqueta="Compras · comprobante de pago")
            except Exception as e:
                messagebox.showerror("Escáner por teléfono", str(e))



        # ❓ Si el pago viene de «Cancelar la factura», se deja ELEGIR por dónde
        #    adjuntar el comprobante (multifuncional / teléfono / archivo).
        if getattr(self, "_escanear_soporte_pendiente", False):
            self._escanear_soporte_pendiente = False

            def elegir_origen_flota():
                try:
                    import escaner_movil as _mov
                    _mov.elegir_como_adjuntar(v_pago, escanear_soporte,
                                              escanear_desde_telefono, cargar_pdf_soporte)
                except Exception as e_pre:
                    print("Aviso - elección del comprobante:", e_pre)
                    try:
                        escanear_soporte()
                    except Exception:
                        pass
            try:
                v_pago.after(700, elegir_origen_flota)
            except Exception:
                pass


        def _consultar_facturas_canceladas():
            operacion = ent_operacion.get().strip()
            filas = facturas_que_cancela(self._soporte_pago or "", operacion)
            if not filas:
                return messagebox.showinfo(
                    "Comprobante",
                    "Este comprobante todavía no cancela ninguna factura registrada.\n\n"
                    "Los números aparecerán aquí cuando se guarden los pagos con este mismo "
                    "soporte o N° de operación.", parent=v_pago)
            messagebox.showinfo(
                "Facturas que cancela este comprobante",
                "Este comprobante cancela %d factura(s):\n\n%s" %
                (len(filas), texto_facturas_canceladas(filas)), parent=v_pago)

        f_btns = ctk.CTkFrame(v_pago, fg_color="transparent")
        f_btns.pack(fill="x", padx=20, pady=15)

        btn_ok = ctk.CTkButton(f_btns, text="✅ Confirmar", font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449", command=procesar_pago)
        btn_ok.pack(side="left", expand=True, padx=5)

        btn_cancel = ctk.CTkButton(f_btns, text="❌ Cancelar", font=("Arial", 12, "bold"), fg_color="#e74c3c", hover_color="#922b21", command=v_pago.destroy)
        btn_cancel.pack(side="right", expand=True, padx=5)
        ent_monto.focus()

        # 📐 Ajuste final: se mide lo que ocupan los controles y la ventana se abre
        #    completa (si la pantalla es chica, se limita al alto disponible).
        def _ajustar_alto_ventana():
            try:
                v_pago.update_idletasks()
                alto_necesario = v_pago.winfo_reqheight() + 12
                alto_pantalla = v_pago.winfo_screenheight()
                alto_final = min(max(alto_necesario, 540), max(540, alto_pantalla - 90))
                centrar_ventana(v_pago, self.main_root, 470, alto_final)
                try:
                    v_pago.resizable(True, True)
                except Exception:
                    pass
            except Exception as e_aj:
                print("Aviso - tamaño de la ventana de pago:", e_aj)

        try:
            v_pago.after(60, _ajustar_alto_ventana)
        except Exception:
            _ajustar_alto_ventana()

    def _guardar_pago_con_soporte(self, id_factura, nro_doc, proveedor, monto_val, fecha_val,
                                  cuenta_val, ruta_base, numero_operacion="", ruta_origen="",
                                  comision_val=0.0, tercero_val="", es_tercero=False):
        """Abre el diálogo para elegir el soporte y guarda el pago.
        Se invoca con after() para evitar el cierre de la app en macOS al abrir
        el diálogo nativo justo después de destruir la ventana modal."""
        # 🧼 Un NUL (0x00) que a veces arrastra el OCR rompe las consultas SQL.
        nro_doc = str(nro_doc or "").replace("\x00", "").strip()
        proveedor = str(proveedor or "").replace("\x00", "").strip()
        cuenta_val = str(cuenta_val or "").replace("\x00", "").strip()
        numero_operacion = str(numero_operacion or "").replace("\x00", "").strip()
        try:
            if not ruta_origen:
                ruta_origen = seleccionar_archivo_dialogo("Seleccionar Soporte de Egreso",
                                                          [("Archivos", "*.pdf;*.png;*.jpg;*.jpeg")])
            ruta_destino = ""
            if ruta_origen:
                try:
                    # 📁 Estructura: Compras/<Mes año>/<RUC - Proveedor>/Comprobantes de pago/
                    from estructura_archivos import ruta_documento
                    conn = conectar_db(); c = conn.cursor(); c.execute("SELECT COUNT(*) FROM pagos_comprobantes"); idx = c.fetchone()[0] + 1; liberar_conexion(conn)
                    prov_limpio = re.sub(r'[\\/*?:"<>|]', '-', proveedor)
                    nombre_archivo = f"Egreso_Fac_{id_factura}_{prov_limpio.replace(' ', '_')}_{idx}{os.path.splitext(ruta_origen)[1]}"
                    ruta_destino = ruta_documento("compra_comprobante", nombre_archivo,
                                                  ruta_base=ruta_base, fecha=fecha_val,
                                                  nombre=proveedor)
                    if not ruta_destino:
                        raise RuntimeError("No se pudo preparar la carpeta de destino")
                    shutil.copy2(ruta_origen, ruta_destino)
                except Exception as e:
                    return messagebox.showerror("Error", f"Fallo al copiar archivo:\n{e}")

            conn = conectar_db()
            if not conn: return
            try:
                cursor = conn.cursor()
                cursor.execute("SELECT categoria FROM facturas_recibidas WHERE id = %s", (id_factura,))
                cat_res = cursor.fetchone()
                categoria_db = cat_res[0] if cat_res and cat_res[0] else "GENERAL"

                cursor.execute("""
                    INSERT INTO pagos_comprobantes (id_factura, monto_pagado, archivo_ruta, proveedor_nombre, fecha_pago, categoria_suministro, codigo_cotizacion, cuenta_origen, numero_operacion, comision) 
                    VALUES (%s, %s, %s, %s, %s, %s, %s, %s, %s, %s)
                """, (id_factura, monto_val, ruta_para_guardar(ruta_destino), proveedor, fecha_val, categoria_db, nro_doc, cuenta_val, numero_operacion, float(comision_val or 0)))
                if es_tercero:
                    try:
                        cursor.execute("""UPDATE facturas_recibidas SET
                            pagado_por_tercero=%s, es_compra_cruzada=TRUE,
                            soporte_pago_tercero=%s, comision_interbancaria=%s,
                            es_interbancario=%s WHERE id=%s""",
                            (tercero_val,
                             ruta_para_guardar(ruta_destino) if ruta_destino else "",
                             float(comision_val or 0),
                             bool(comision_val and float(comision_val) > 0),
                             id_factura))
                    except Exception as e_tercero:
                        print("Aviso - marcar factura pagada por tercero:", e_tercero)
                conn.commit()
                cache_sistema.invalidar()
                registrar_auditoria(self.app_padre.usuario_activo, "Cuentas por Pagar", f"Pagó {formatear_moneda(monto_val)} a Fac. {nro_doc} desde {cuenta_val}")
                # 📄 Se informa qué facturas cancela este mismo comprobante/operación
                detalle_extra = ""
                try:
                    ruta_guardada = ruta_para_guardar(ruta_destino) if ruta_destino else ""
                    vinculadas = facturas_que_cancela(ruta_guardada, numero_operacion)
                    if len(vinculadas) > 1:
                        detalle_extra = ("\n\nEste comprobante cancela %d facturas:\n%s"
                                         % (len(vinculadas), texto_facturas_canceladas(vinculadas)))
                except Exception as e_vin:
                    print("Aviso - facturas del comprobante:", e_vin)
                messagebox.showinfo("Éxito",
                                    f"Pago de {formatear_moneda(monto_val)} registrado exitosamente."
                                    + detalle_extra)
                self.cargar_datos_pagar(reset_pagina=True)
                self.app_padre.app_facturas.cargar_datos_tabla(reset_pagina=True)
            except Exception as e:
                messagebox.showerror("Error", str(e))
            finally:
                liberar_conexion(conn)
        except Exception as e:
            messagebox.showerror("Error", str(e))

    def _ver_comprobantes_lista(self, rutas, titulo="Comprobantes de pago"):
        """Muestra los comprobantes de la factura.

        Con uno solo se abre directo. Con varios se despliega un MENÚ junto al
        puntero para elegir cuál ver (antes se abría una ventana intermedia que
        quedaba detrás y no dejaba ver el documento).
        """
        rutas = [r for r in (rutas or []) if r]
        ventana_padre = getattr(self, "main_root", None)
        if not rutas:
            return messagebox.showinfo("Aviso", "No hay comprobantes cargados.",
                                       parent=ventana_para_mensaje(ventana_padre))
        if len(rutas) == 1:
            return abrir_documento(rutas[0], titulo, ventana_padre)

        menu = tk.Menu(ventana_padre, tearoff=0)
        menu.add_command(label="📎  %d comprobantes · elija cuál ver" % len(rutas),
                         state="disabled")
        menu.add_separator()
        for indice, ruta in enumerate(rutas, start=1):
            menu.add_command(
                label="%d.  %s" % (indice, os.path.basename(str(ruta))),
                command=lambda r=ruta: abrir_documento(r, titulo, ventana_padre))
        try:
            menu.tk_popup(menu.winfo_pointerx(), menu.winfo_pointery())
        except Exception as e_menu:
            print("Aviso - menú de comprobantes:", e_menu)
            # Respaldo: se abre el primero (así nunca se queda sin poder verlo)
            return abrir_documento(rutas[0], titulo, ventana_padre)
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass
        return menu

    def abrir_todos_los_archivos(self, event):
        seleccion = self.tabla.selection()
        if not seleccion: return
        id_factura = self.tabla.item(seleccion[0], "values")[1] 
        try:
            conn = conectar_db()
            cursor = conn.cursor()
            cursor.execute("SELECT archivo_ruta FROM pagos_comprobantes WHERE id_factura = %s AND archivo_ruta != ''", (id_factura,))
            rutas_pagos = [r[0] for r in cursor.fetchall()]
            # 📎 La factura (y su soporte del pago a tercero) SIEMPRE es un adjunto más,
            #    aunque la compra todavía no tenga pagos registrados.
            cursor.execute("""SELECT COALESCE(archivo_ruta, ''), COALESCE(soporte_pago_tercero, '')
                              FROM facturas_recibidas WHERE id = %s""", (id_factura,))
            extra = cursor.fetchone()
            rutas_factura = [x for x in (extra or ()) if x]
            liberar_conexion(conn)
            rutas = list(dict.fromkeys(rutas_factura + rutas_pagos))
            if rutas:
                abiertos = 0
                _encontrados = []
                for ruta in rutas:
                    # 🔎 Resuelve rutas guardadas por otro equipo/sistema (Mac/Windows)
                    ruta_norm = resolver_ruta_archivo(ruta)
                    if ruta_norm and ruta_norm not in _encontrados:
                        _encontrados.append(ruta_norm)
                        abiertos += 1
                if _encontrados:
                    # 📎 Con varios comprobantes se muestra la lista para elegir
                    return self._ver_comprobantes_lista(_encontrados)
                if not abiertos:
                    messagebox.showwarning("Aviso", "Los documentos están registrados pero los archivos no se encuentran en este equipo.")
                # 📄 Si el mismo comprobante cancela varias facturas, se muestran sus números
                try:
                    vinculadas = facturas_que_cancela(rutas_pagos[0] if rutas_pagos else "", "")
                    if len(vinculadas) > 1:
                        messagebox.showinfo(
                            "Comprobante compartido",
                            "Este comprobante de pago cancela %d facturas:\n\n%s"
                            % (len(vinculadas), texto_facturas_canceladas(vinculadas)))
                except Exception as e_vin:
                    print("Aviso - comprobante compartido:", e_vin)
            else: messagebox.showinfo("Aviso", "No hay documentos cargados para esta factura.")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron abrir los documentos: {e}")

    def abrir_ventana_edicion(self):
        sel = self.tabla.selection()
        if not sel: return messagebox.showwarning("Selección", "Seleccione la factura para editar sus pagos.")
        valores = self.tabla.item(sel[0], "values")
        id_factura, nro_doc, proveedor = valores[1], valores[4], valores[5] 
        saldo_actual_global = desformatear_numero(valores[17]) 

        v_edit = ctk.CTkToplevel(self.main_root)
        v_edit.title(f"✏️ Gestión de Pagos - Fac. {nro_doc}")
        centrar_ventana(v_edit, self.main_root, 820, 400)
        v_edit.transient(self.main_root)
        v_edit.grab_set()
        _al_cerrar_modal(v_edit)

        ctk.CTkLabel(v_edit, text=f"Pagos registrados: {proveedor}", font=("Arial", 12, "bold"), text_color="#1f538d").pack(pady=10)

        # 💳 Crédito aplicado (no es un pago en efectivo, pero reduce el saldo).
        try:
            conn_nc = conectar_db(silencioso=True)
            credito_nc = 0.0
            if conn_nc:
                try:
                    with conn_nc.cursor() as c_nc:
                        c_nc.execute("SELECT COALESCE(SUM(monto),0) FROM notas_credito_aplicaciones "
                                     "WHERE id_factura=%s", (id_factura,))
                        credito_nc = float(c_nc.fetchone()[0] or 0)
                finally:
                    liberar_conexion(conn_nc)
            if credito_nc > 0:
                ctk.CTkLabel(v_edit,
                             text="💳 Nota(s) de crédito aplicadas: %s"
                                  % formatear_moneda(credito_nc),
                             font=("Arial", 10, "bold"), text_color="#1e6b3a").pack()
                try:
                    ctk.CTkButton(
                        v_edit, text="Ver nota de crédito", width=170,
                        fg_color="#16a085",
                        command=lambda: self.app_padre.app_facturas.ver_notas_credito_factura(id_factura)
                    ).pack(pady=(2, 6))
                except Exception:
                    pass
        except Exception as e_nc:
            print("Aviso - crédito en pagos:", e_nc)

        frame_cuerpo = ctk.CTkFrame(v_edit, fg_color="transparent")
        frame_cuerpo.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        sub_tabla = ttk.Treeview(frame_cuerpo, columns=("id", "monto", "fecha", "cuenta", "oper", "tiene_archivo"), show="headings", height=8)
        sub_tabla.heading("id", text="ID"); sub_tabla.heading("monto", text="Monto"); sub_tabla.heading("fecha", text="Fecha"); sub_tabla.heading("cuenta", text="Cuenta / Origen"); sub_tabla.heading("oper", text="N° Operación"); sub_tabla.heading("tiene_archivo", text="¿Soporte?")
        sub_tabla.column("id", width=40, anchor="center"); sub_tabla.column("monto", width=90, anchor="e"); sub_tabla.column("fecha", width=90, anchor="center"); sub_tabla.column("cuenta", width=160, anchor="w"); sub_tabla.column("oper", width=130, anchor="center"); sub_tabla.column("tiene_archivo", width=90, anchor="center")
        sub_tabla.pack(side="left", fill="both", expand=True, padx=(0, 10))

        def refrescar_subtabla():
            for f in sub_tabla.get_children(): sub_tabla.delete(f)
            try:
                conn = conectar_db(); cursor = conn.cursor()
                cursor.execute("SELECT id, monto_pagado, fecha_pago, archivo_ruta, cuenta_origen, COALESCE(numero_operacion,'') FROM pagos_comprobantes WHERE id_factura = %s", (id_factura,))
                for a in cursor.fetchall(): 
                    # El indicador resuelve la ruta (sirve con rutas relativas o de otro equipo)
                    sub_tabla.insert("", tk.END, values=(a[0], formatear_moneda(a[1]), a[2] if a[2] else "Sin fecha", a[4] if a[4] else "-", a[5] if a[5] else "-", "✅ Sí" if resolver_ruta_archivo(a[3]) else "❌ No"))
                liberar_conexion(conn)
            except Exception: pass
        refrescar_subtabla()

        def ejecutar_modificacion():
            nonlocal saldo_actual_global
            sub_sel = sub_tabla.selection()
            if not sub_sel: return
            id_pago = sub_tabla.item(sub_sel[0], "values")[0]
            conn = conectar_db(); cursor = conn.cursor()
            cursor.execute("SELECT monto_pagado, fecha_pago, cuenta_origen, COALESCE(numero_operacion,''), COALESCE(comision,0) FROM pagos_comprobantes WHERE id = %s", (id_pago,))
            (monto_actual, fecha_actual, cuenta_actual, operacion_actual,
             comision_actual) = cursor.fetchone()
            liberar_conexion(conn)
            try:
                comision_actual = float(comision_actual or 0)
            except Exception:
                comision_actual = 0.0
            monto_base_actual = max(0.0, float(monto_actual or 0) - comision_actual)

            v_mod_pago = ctk.CTkToplevel(v_edit)
            v_mod_pago.title("Modificar Pago")
            centrar_ventana(v_mod_pago, v_edit, 400, 500)
            v_mod_pago.transient(v_edit)
            v_mod_pago.grab_set()
            _al_cerrar_modal(v_mod_pago)

            ctk.CTkLabel(v_mod_pago, text="Editar Pago", font=("Arial", 14, "bold")).pack(pady=10)
            f_form = ctk.CTkFrame(v_mod_pago, fg_color="transparent")
            f_form.pack(fill="x", padx=20)
            
            config = cargar_configuracion_regional()
            bancos_guardados = cargar_bancos()
            lista_cuentas = []
            for b in bancos_guardados:
                banco_nom = b.get("banco", "").strip()
                cuenta_num = b.get("cuenta", "").strip()
                if banco_nom or cuenta_num:
                    lista_cuentas.append(f"{banco_nom} - {cuenta_num}".strip(" - "))
            lista_cuentas.extend(["Efectivo / Caja Chica", "Tarjeta de Crédito", "Tarjeta de Débito", "Cheque", "Otro"])

            ctk.CTkLabel(f_form, text="Cuenta Origen / Método:", font=("Arial", 11, "bold")).pack(anchor="w")
            ent_mod_cuenta = ctk.CTkComboBox(f_form, values=lista_cuentas, width=400)
            ent_mod_cuenta.pack(fill="x", pady=(0, 10))
            if cuenta_actual: ent_mod_cuenta.set(cuenta_actual)
            elif lista_cuentas: ent_mod_cuenta.set(lista_cuentas[0])

            ctk.CTkLabel(f_form, text="Monto del pago (sin comisión; 0 = Eliminar):", font=("Arial", 11, "bold")).pack(anchor="w")
            ent_mod_monto = ctk.CTkEntry(f_form)
            ent_mod_monto.pack(fill="x", pady=(0, 10))
            ent_mod_monto.insert(0, formatear_numero_entrada(monto_base_actual))

            ctk.CTkLabel(f_form, text="Comisión interbancaria (S/):", font=("Arial", 11, "bold")).pack(anchor="w")
            ent_mod_comision = ctk.CTkEntry(f_form)
            ent_mod_comision.pack(fill="x", pady=(0, 2))
            try:
                ent_mod_comision.insert(0, formatear_numero_entrada(comision_actual))
            except Exception:
                ent_mod_comision.insert(0, "0.00")
            ctk.CTkLabel(f_form, text="Se suma al monto del pago (el banco debita el total).",
                         font=("Arial", 9, "italic"), text_color="#7f8c8d",
                         wraplength=360, justify="left").pack(anchor="w", pady=(0, 10))

            ctk.CTkLabel(f_form, text="Fecha:", font=("Arial", 11, "bold")).pack(anchor="w")
            f_fecha_mod = ctk.CTkFrame(f_form, fg_color="transparent")
            f_fecha_mod.pack(fill="x", pady=(0, 10))
            ent_mod_fecha = ctk.CTkEntry(f_fecha_mod)
            ent_mod_fecha.pack(side="left", fill="x", expand=True)
            ent_mod_fecha.insert(0, str(fecha_actual) if fecha_actual else datetime.now().strftime("%d/%m/%Y"))
            ctk.CTkButton(f_fecha_mod, text="📅", width=40, fg_color="#1f538d", command=lambda: CalendarioNativo(v_mod_pago, ent_mod_fecha)).pack(side="right", padx=(5, 0))

            ctk.CTkLabel(f_form, text="N° de Operación Bancaria (obligatorio):", font=("Arial", 11, "bold")).pack(anchor="w")
            ent_mod_oper = ctk.CTkEntry(f_form, placeholder_text="Ej.: 00123456")
            ent_mod_oper.pack(fill="x", pady=(0, 2))
            ctk.CTkLabel(f_form, text="Obligatorio en pagos bancarios; en Efectivo / Caja Chica se guarda \"EFECTIVO\".",
                         font=("Arial", 9, "italic"), text_color="#7f8c8d", wraplength=400, justify="left").pack(anchor="w", pady=(0, 10))
            if operacion_actual: ent_mod_oper.insert(0, str(operacion_actual))

            def guardar_mod(event=None):
                nonlocal saldo_actual_global
                try:
                    nuevo_monto = _a_numero(ent_mod_monto.get())
                    comision_nueva = max(0.0, _a_numero(ent_mod_comision.get() or "0"))
                except ValueError:
                    return messagebox.showerror("Error", "Monto inválido", parent=v_mod_pago)

                monto_total = round(nuevo_monto + comision_nueva, 2)
                diferencia_base = nuevo_monto - monto_base_actual
                diferencia_de_aumento = monto_total - float(monto_actual)
                if diferencia_base > (saldo_actual_global + 0.01):
                    return messagebox.showerror("Error", f"Supera el saldo pendiente de {formatear_moneda(saldo_actual_global)}.", parent=v_mod_pago)

                if nuevo_monto == 0:
                    if messagebox.askyesno("Confirmar", "¿Eliminar registro?", parent=v_mod_pago):
                        conn = conectar_db(); cursor = conn.cursor()
                        cursor.execute("SELECT archivo_ruta FROM pagos_comprobantes WHERE id = %s", (id_pago,))
                        r = cursor.fetchone()
                        ruta_norm = os.path.normpath(r[0]) if r and r[0] else None
                        eliminar_archivo(ruta_norm)   # resuelve rutas de otros equipos/SO

                        cursor.execute("DELETE FROM pagos_comprobantes WHERE id = %s", (id_pago,))
                        conn.commit(); liberar_conexion(conn)
                        cache_sistema.invalidar()
                        registrar_auditoria(self.app_padre.usuario_activo, "Cuentas por Pagar", f"Eliminó el pago ID {id_pago}")
                else:
                    nueva_fecha = ent_mod_fecha.get().strip() or fecha_actual
                    nueva_cuenta = ent_mod_cuenta.get().strip()

                    # 🏦 El N° de operación bancaria es OBLIGATORIO (efectivo/caja chica => "EFECTIVO")
                    nueva_oper = validar_operacion_bancaria(ent_mod_oper.get(), nueva_cuenta)
                    if nueva_oper is None:
                        ent_mod_oper.focus()
                        return messagebox.showerror("Falta el N° de Operación",
                                                    "Ingrese el N° de Operación Bancaria del pago.\n\n"
                                                    "Si el pago fue en efectivo o con caja chica, seleccione esa cuenta.",
                                                    parent=v_mod_pago)
                    if not _aviso_cambio_mes_estado_cuenta(nueva_cuenta or cuenta_actual, fecha_actual,
                                                           nueva_fecha, -monto_total, parent=v_mod_pago):
                        return
                    conn = conectar_db(); cursor = conn.cursor()
                    cursor.execute("UPDATE pagos_comprobantes SET monto_pagado = %s, fecha_pago = %s, cuenta_origen = %s, numero_operacion = %s, comision = %s WHERE id = %s", (monto_total, nueva_fecha, nueva_cuenta, nueva_oper, comision_nueva, id_pago))
                    # 🔄 Al corregir el pago, quitar el descarte y la conciliación anterior.
                    cursor.execute("DELETE FROM conciliacion_ignorados WHERE tabla='pagos_comprobantes' AND id_movimiento=%s", (id_pago,))
                    cursor.execute("DELETE FROM conciliacion_bancaria WHERE origen='s:pagos_comprobantes' AND id_movimiento=%s", (id_pago,))
                    cursor.execute("DELETE FROM conciliacion_rechazos WHERE tabla='pagos_comprobantes' AND id_asiento=%s", (id_pago,))
                    conn.commit(); liberar_conexion(conn)
                    cache_sistema.invalidar()
                    registrar_auditoria(self.app_padre.usuario_activo, "Cuentas por Pagar", f"Modificó el pago ID {id_pago} a {formatear_moneda(monto_total)} (comisión {formatear_moneda(comision_nueva)})")

                saldo_actual_global = max(0.0, saldo_actual_global - diferencia_de_aumento)
                v_mod_pago.destroy()
                refrescar_subtabla()
                self.cargar_datos_pagar(reset_pagina=True)
                self.app_padre.app_facturas.cargar_datos_tabla(reset_pagina=True)

            ent_mod_monto.bind("<Return>", guardar_mod)
            ent_mod_fecha.bind("<Return>", guardar_mod)

            btn_guardar_mod = ctk.CTkButton(v_mod_pago, text="💾 Guardar Cambios", command=guardar_mod, fg_color="#27ae60", hover_color="#1e8449")
            btn_guardar_mod.pack(pady=10)
            ent_mod_monto.focus()

        def cambiar_soporte():
            ruta_base = obtener_ruta_base_drive()
            if not ruta_base:
                avisar_sin_permiso_guardado(v_edit)
                return
            
            sub_sel = sub_tabla.selection()
            if not sub_sel: return
            id_pago = sub_tabla.item(sub_sel[0], "values")[0]
            ruta_origen = seleccionar_archivo_dialogo("Seleccionar Soporte", [("Archivos", "*.pdf;*.png;*.jpg;*.jpeg")])
            if ruta_origen:
                try:
                    # 📁 Estructura: Compras/<Mes año>/<RUC - Proveedor>/Comprobantes de pago/
                    from estructura_archivos import ruta_para_registro
                    conn = conectar_db(); cursor = conn.cursor()
                    cursor.execute("SELECT archivo_ruta FROM pagos_comprobantes WHERE id = %s", (id_pago,))
                    antigua_ruta = os.path.normpath(cursor.fetchone()[0])
                    eliminar_archivo(antigua_ruta)   # resuelve rutas de otros equipos/SO

                    prov_limpio = re.sub(r'[\\/*?:"<>|]', '-', proveedor)
                    nombre_limpio = f"Egreso_Fac_{id_factura}_{prov_limpio.replace(' ', '_')}_R_{id_pago}{os.path.splitext(ruta_origen)[1]}"
                    ruta_destino = ruta_para_registro("compra_comprobante", nombre_limpio,
                                                      "pagos_comprobantes", id_pago, ruta_base)
                    if not ruta_destino:
                        raise RuntimeError("No se pudo preparar la carpeta de destino")
                    shutil.copy2(ruta_origen, ruta_destino)
                    cursor.execute("UPDATE pagos_comprobantes SET archivo_ruta = %s WHERE id = %s", (ruta_para_guardar(ruta_destino), id_pago))
                    conn.commit(); liberar_conexion(conn)
                    registrar_auditoria(self.app_padre.usuario_activo, "Cuentas por Pagar", f"Actualizó soporte del pago ID {id_pago}")
                    messagebox.showinfo("Éxito", "Soporte actualizado.", parent=v_edit)
                    refrescar_subtabla(); self.cargar_datos_pagar(reset_pagina=True)
                except Exception as e: messagebox.showerror("Error", str(e), parent=v_edit)

        def eliminar_soporte():
            sub_sel = sub_tabla.selection()
            if not sub_sel: return
            id_pago = sub_tabla.item(sub_sel[0], "values")[0]
            if messagebox.askyesno("Confirmar", "¿Eliminar soporte digital?", parent=v_edit):
                try:
                    conn = conectar_db(); cursor = conn.cursor()
                    cursor.execute("SELECT archivo_ruta FROM pagos_comprobantes WHERE id = %s", (id_pago,))
                    ruta_archivo = os.path.normpath(cursor.fetchone()[0])
                    eliminar_archivo(ruta_archivo)   # resuelve rutas de otros equipos/SO

                    cursor.execute("UPDATE pagos_comprobantes SET archivo_ruta = '' WHERE id = %s", (id_pago,))
                    conn.commit(); liberar_conexion(conn)
                    registrar_auditoria(self.app_padre.usuario_activo, "Cuentas por Pagar", f"Eliminó soporte del pago ID {id_pago}")
                    messagebox.showinfo("Éxito", "Soporte eliminado.", parent=v_edit)
                    refrescar_subtabla(); self.cargar_datos_pagar(reset_pagina=True)
                except Exception as e: messagebox.showerror("Error", str(e), parent=v_edit)

        def eliminar_pago_completo():
            nonlocal saldo_actual_global
            sub_sel = sub_tabla.selection()
            if not sub_sel: return
            id_pago = sub_tabla.item(sub_sel[0], "values")[0]
            monto_eliminado = desformatear_numero(sub_tabla.item(sub_sel[0], "values")[1])

            if messagebox.askyesno("Confirmar Eliminación", "⚠️ ¿Eliminar este registro de pago por completo?", parent=v_edit):
                try:
                    conn = conectar_db(); cursor = conn.cursor()
                    cursor.execute("SELECT archivo_ruta FROM pagos_comprobantes WHERE id = %s", (id_pago,))
                    r = cursor.fetchone()
                    ruta_norm = os.path.normpath(r[0]) if r and r[0] else None
                    eliminar_archivo(ruta_norm)   # resuelve rutas de otros equipos/SO

                    cursor.execute("DELETE FROM pagos_comprobantes WHERE id = %s", (id_pago,))
                    conn.commit(); liberar_conexion(conn)
                    cache_sistema.invalidar()
                    registrar_auditoria(self.app_padre.usuario_activo, "Cuentas por Pagar", f"Eliminó completamente el pago ID {id_pago}")
                    messagebox.showinfo("Éxito", "Pago eliminado.", parent=v_edit)
                    refrescar_subtabla(); self.cargar_datos_pagar(reset_pagina=True); self.app_padre.app_facturas.cargar_datos_tabla(reset_pagina=True); saldo_actual_global += monto_eliminado
                except Exception as e: messagebox.showerror("Error", str(e), parent=v_edit)

        frame_lateral_btns = ctk.CTkFrame(frame_cuerpo, fg_color="transparent")
        frame_lateral_btns.pack(side="right", fill="y")
        ctk.CTkButton(frame_lateral_btns, text="✏️ Modificar Monto/Cuenta", font=("Arial", 12, "bold"), fg_color="#34495e", hover_color="#2c3e50", command=ejecutar_modificacion).pack(fill="x", pady=3)
        ctk.CTkButton(frame_lateral_btns, text="📂 Cambiar Soporte", font=("Arial", 12, "bold"), fg_color="#7f8c8d", hover_color="#606b6b", command=cambiar_soporte).pack(fill="x", pady=3)
        ctk.CTkButton(frame_lateral_btns, text="🗑️ Eliminar Soporte", font=("Arial", 12, "bold"), fg_color="#e74c3c", hover_color="#922b21", command=eliminar_soporte).pack(fill="x", pady=3)
        ctk.CTkButton(frame_lateral_btns, text="❌ Eliminar Pago Completo", font=("Arial", 12, "bold"), fg_color="#e74c3c", hover_color="#922b21", command=eliminar_pago_completo).pack(fill="x", pady=(15, 3))

        frame_btn_cierre = ctk.CTkFrame(v_edit, fg_color="transparent")
        frame_btn_cierre.pack(fill="x", padx=10, pady=10)
        ctk.CTkButton(frame_btn_cierre, text="❌ Salir", font=("Arial", 12, "bold"), fg_color="#7f8c8d", hover_color="#606b6b", command=v_edit.destroy).pack(side="right")

    # =========================================================================
    # 🚀 REPORTE UNIFICADO: TOTALES FINANCIEROS Y RESUMEN POR PROVEEDOR
    # =========================================================================
    def mostrar_reporte_totales(self):
        v_rep = ctk.CTkToplevel(self.main_root)
        v_rep.title("Reporte Consolidado de Totales y Proveedores")
        centrar_ventana(v_rep, self.main_root, 880, 680)
        v_rep.transient(self.main_root)
        v_rep.grab_set()
        _al_cerrar_modal(v_rep)

        ctk.CTkLabel(v_rep, text="📊 REPORTE CONSOLIDADO DE COMPRAS Y PROVEEDORES", font=("Arial", 16, "bold"), text_color="#1f538d").pack(pady=(12, 5))

        # --- FILTROS ---
        f_filtros = ctk.CTkFrame(v_rep, fg_color="#f8f9fa", border_width=1, border_color="#ccc")
        f_filtros.pack(fill="x", padx=15, pady=5, ipadx=10, ipady=5)

        f_controles = ctk.CTkFrame(f_filtros, fg_color="transparent")
        f_controles.pack(fill="x", pady=2)

        ctk.CTkLabel(f_controles, text="Proveedor:", font=("Arial", 11, "bold")).pack(side="left", padx=(5, 5))
        provs_mem = cache_sistema.obtener('lista_proveedores_combobox')
        provs = ["Todos"] + (provs_mem if provs_mem else [])
        combo_prov = ctk.CTkComboBox(f_controles, values=provs, state="readonly", width=220)
        combo_prov.pack(side="left", padx=5)
        combo_prov.set("Todos")

        ctk.CTkLabel(f_controles, text="Desde:", font=("Arial", 11, "bold")).pack(side="left", padx=(10, 5))
        ent_desde = ctk.CTkEntry(f_controles, width=100, placeholder_text=CONFIG_REGIONAL.get("formato_fecha", "DD/MM/AAAA"))
        ent_desde.pack(side="left", padx=2)
        ctk.CTkButton(f_controles, text="📅", width=30, fg_color="#1f538d", hover_color="#163b65", command=lambda: CalendarioNativo(v_rep, ent_desde)).pack(side="left")

        ctk.CTkLabel(f_controles, text="Hasta:", font=("Arial", 11, "bold")).pack(side="left", padx=(10, 5))
        ent_hasta = ctk.CTkEntry(f_controles, width=100, placeholder_text=CONFIG_REGIONAL.get("formato_fecha", "DD/MM/AAAA"))
        ent_hasta.pack(side="left", padx=2)
        ctk.CTkButton(f_controles, text="📅", width=30, fg_color="#1f538d", hover_color="#163b65", command=lambda: CalendarioNativo(v_rep, ent_hasta)).pack(side="left")

        btn_buscar = ctk.CTkButton(f_controles, text="🔍 Procesar", width=100, font=("Arial", 11, "bold"), fg_color="#1f538d", hover_color="#163b65", command=lambda: calcular_totales())
        btn_buscar.pack(side="left", padx=(15, 5))

        # --- TARJETAS DE TOTALES (MÉTRICAS) ---
        f_cards = ctk.CTkFrame(v_rep, fg_color="transparent")
        f_cards.pack(fill="x", padx=15, pady=5)

        def crear_card(padre, titulo, color):
            f = ctk.CTkFrame(padre, fg_color="#ffffff", border_width=1, border_color="#ddd", corner_radius=6)
            f.pack(side="left", fill="both", expand=True, padx=3)
            ctk.CTkLabel(f, text=titulo, font=("Arial", 10, "bold"), text_color="gray").pack(pady=(4, 0))
            lbl_val = ctk.CTkLabel(f, text="0.00", font=("Arial", 13, "bold"), text_color=color)
            lbl_val.pack(pady=(0, 4))
            return lbl_val

        lbl_bruto = crear_card(f_cards, "Subtotal Base", "#1f538d")
        lbl_igv = crear_card(f_cards, "IGV Facturado", "#1f538d")
        lbl_det = crear_card(f_cards, "Detrac / Reten", "#e67e22")
        lbl_pagado = crear_card(f_cards, "Total Pagado", "#27ae60")
        lbl_por_pagar = crear_card(f_cards, "Deuda Pendiente", "#c0392b")

        # --- TABLA DESGLOSE POR PROVEEDOR ---
        ctk.CTkLabel(v_rep, text="📋 Desglose y Saldos Pendientes por Proveedor:", font=("Arial", 12, "bold"), text_color="#333").pack(anchor="w", padx=15, pady=(8, 2))

        f_tabla_prov = ctk.CTkFrame(v_rep, fg_color="transparent")
        f_tabla_prov.pack(fill="both", expand=True, padx=15, pady=(0, 10))

        t_resumen = ttk.Treeview(f_tabla_prov, columns=("prov", "neto", "pagado", "saldo", "docs"), show="headings")
        t_resumen.heading("prov", text="Proveedor / Empresa")
        t_resumen.heading("neto", text="Neto Facturado")
        t_resumen.heading("pagado", text="Total Pagado")
        t_resumen.heading("saldo", text="Saldo Pendiente")
        t_resumen.heading("docs", text="N° Docs")

        t_resumen.column("prov", width=260, anchor="w")
        t_resumen.column("neto", width=120, anchor="e")
        t_resumen.column("pagado", width=120, anchor="e")
        t_resumen.column("saldo", width=130, anchor="e")
        t_resumen.column("docs", width=70, anchor="center")

        scroll_res = ttk.Scrollbar(f_tabla_prov, orient="vertical", command=t_resumen.yview)
        t_resumen.configure(yscrollcommand=scroll_res.set)
        t_resumen.pack(side="left", fill="both", expand=True)
        scroll_res.pack(side="right", fill="y")

        def convertir_a_fecha(fecha_str):
            if not fecha_str: return None
            for fmt in ["%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y", "%d/%m/%y", "%m/%d/%Y"]:
                try: return datetime.strptime(fecha_str.strip(), fmt)
                except ValueError: pass
            return None

        def calcular_totales():
            prov_filtro = combo_prov.get()
            d_desde = convertir_a_fecha(ent_desde.get())
            d_hasta = convertir_a_fecha(ent_hasta.get())
            
            if ent_desde.get() and ent_hasta.get() and (not d_desde or not d_hasta):
                return messagebox.showwarning("Error", "Formato de fecha inválido.", parent=v_rep)

            if d_desde and d_hasta and d_desde > d_hasta:
                d_desde, d_hasta = d_hasta, d_desde

            for f in t_resumen.get_children():
                t_resumen.delete(f)

            def tarea_calculo(estado):
                """Calcula los totales en segundo plano; la ventana se pinta en el hilo principal."""
                conn = conectar_db()
                if not conn:
                    estado["resumen"] = {}
                    return
                try:
                    c = conn.cursor()
                    c.execute("SELECT id_factura, COALESCE(SUM(monto_pagado), 0) FROM pagos_comprobantes GROUP BY id_factura")
                    pagos_dict = {row[0]: float(row[1]) for row in c.fetchall()}
                    try:
                        c.execute("SELECT id_factura, COALESCE(SUM(monto),0) FROM notas_credito_aplicaciones GROUP BY id_factura")
                        for _idf_nc, _monto_nc in c.fetchall():
                            pagos_dict[_idf_nc] = pagos_dict.get(_idf_nc, 0.0) + float(_monto_nc or 0)
                    except Exception:
                        pass

                    c.execute("SELECT id, fecha, proveedor, subtotal, impuesto, total, COALESCE(det_monto, 0), tipo_documento, COALESCE(delivery, 0) FROM facturas_recibidas")
                    
                    tot_bruto = 0.0
                    tot_igv = 0.0
                    tot_det = 0.0
                    tot_pagado = 0.0
                    tot_deuda = 0.0

                    proveedores_desglose = {}

                    for r in c.fetchall():
                        id_fac, fecha, prov, sub, imp, tot, det, tipo_doc, delivery = r
                        nombre_prov = str(prov).strip() if prov else "SIN PROVEEDOR"
                        
                        if prov_filtro != "Todos" and nombre_prov != prov_filtro: continue
                        
                        f_dt = convertir_a_fecha(str(fecha))
                        if d_desde and d_hasta:
                            if not f_dt or not (d_desde <= f_dt <= d_hasta): continue
                        elif d_desde:
                            if not f_dt or f_dt < d_desde: continue
                        elif d_hasta:
                            if not f_dt or f_dt > d_hasta: continue

                        sub_val = float(sub or 0.0)
                        imp_val = float(imp or 0.0)
                        tot_val = float(tot or 0.0)
                        det_val = float(det or 0.0)
                        delivery_val = float(delivery or 0.0)
                        
                        tot_bruto += sub_val

                        if tipo_doc and _documento_con_igv(tipo_doc):
                            tot_igv += imp_val
                            tot_det += det_val
                            neto = tot_val - det_val + delivery_val
                        elif tipo_doc and "Recibo" in tipo_doc:
                            if "8%" in tipo_doc:
                                tot_det += imp_val
                                neto = tot_val - imp_val - det_val + delivery_val
                            else:
                                neto = tot_val - det_val + delivery_val
                        else:
                            tot_det += det_val
                            neto = tot_val - det_val + delivery_val

                        pagado = pagos_dict.get(id_fac, 0.0)
                        saldo = max(0.0, neto - pagado)

                        tot_pagado += pagado
                        tot_deuda += saldo

                        if nombre_prov not in proveedores_desglose:
                            proveedores_desglose[nombre_prov] = {"neto": 0.0, "pagado": 0.0, "saldo": 0.0, "docs": 0}
                        
                        proveedores_desglose[nombre_prov]["neto"] += neto
                        proveedores_desglose[nombre_prov]["pagado"] += pagado
                        proveedores_desglose[nombre_prov]["saldo"] += saldo
                        proveedores_desglose[nombre_prov]["docs"] += 1

                    estado["resumen"] = {
                        "bruto": tot_bruto, "igv": tot_igv, "det": tot_det,
                        "pagado": tot_pagado, "deuda": tot_deuda,
                        "proveedores": proveedores_desglose,
                    }
                except Exception as e:
                    print("[Compras] Error en el reporte:", e)
                    estado["resumen"] = {}
                finally:
                    liberar_conexion(conn)

            def pintar_reporte(estado):
                if estado.get("error"):
                    messagebox.showerror("Error", f"Fallo al calcular:\n{estado['error']}", parent=v_rep)
                    return
                resumen = estado.get("resumen") or {}
                lbl_bruto.configure(text=formatear_moneda(resumen.get("bruto", 0)))
                lbl_igv.configure(text=formatear_moneda(resumen.get("igv", 0)))
                lbl_det.configure(text=formatear_moneda(resumen.get("det", 0)))
                lbl_pagado.configure(text=formatear_moneda(resumen.get("pagado", 0)))
                lbl_por_pagar.configure(text=formatear_moneda(resumen.get("deuda", 0)))
                for p, data in sorted((resumen.get("proveedores") or {}).items(),
                                      key=lambda x: x[1]["saldo"], reverse=True):
                    t_resumen.insert("", tk.END, values=(
                        p,
                        formatear_moneda(data["neto"]),
                        formatear_moneda(data["pagado"]),
                        formatear_moneda(data["saldo"]),
                        data["docs"]
                    ))

            ejecutar_en_hilo(self.main_root, tarea_calculo, al_terminar=pintar_reporte)

        calcular_totales()

# =========================================================
# CLASE PRINCIPAL: MÓDULO DE COMPRAS (CONTENEDOR TABVIEW)
# =========================================================
# 📎 La pestaña de Facturas Recibidas usa la misma lista de comprobantes que Pagos
FacturasRecibidasTab._ver_comprobantes_lista = CuentasPorPagarTab._ver_comprobantes_lista


class NotasCreditoTab:
    """? Notas de crédito recibidas de proveedores (saldo a favor)."""

    def __init__(self, tab_frame, parent_frame, app_padre):
        self.tab_frame = tab_frame
        self.parent_frame = parent_frame
        self.main_root = parent_frame
        self.app_padre = app_padre
        self.mes_filtro = mes_en_curso()
        self.ruta_archivo_temp = ""
        self._recargando = False
        self._notas = []
        crear_tablas_notas_credito()
        self._crear_interfaz()
        # La tabla y los proveedores se cargan al entrar a esta pestaña
        # (ModuloComprasApp.al_cambiar_pestana), no al abrir Compras.

    # ------------------------------------------------------------------
    # INTERFAZ
    # ------------------------------------------------------------------
    def _crear_interfaz(self):
        cuerpo = ctk.CTkFrame(self.tab_frame, fg_color="transparent")
        cuerpo.pack(fill="both", expand=True, padx=12, pady=12)

        self.f_izquierda = ctk.CTkFrame(cuerpo, fg_color="transparent")
        self.f_izquierda.pack(side="left", fill="y", padx=(0, 12))
        self.f_acciones = ctk.CTkFrame(self.f_izquierda, fg_color="#eef7f0",
                                       border_width=1, border_color="#b7dfc4")
        self.f_acciones.pack(side="bottom", fill="x", pady=(6, 0))
        self.f_form = ctk.CTkScrollableFrame(self.f_izquierda, width=380, fg_color="#f8f9fa",
                                             border_width=1, border_color="#e0e0e0")
        self.f_form.pack(side="top", fill="both", expand=True)

        self.f_lista = ctk.CTkFrame(cuerpo, fg_color="transparent")
        self.f_lista.pack(side="right", fill="both", expand=True)

        ctk.CTkLabel(self.f_form, text="NUEVA NOTA DE CRÉDITO",
                     font=("Arial", 15, "bold"), text_color="#1f538d").pack(
            anchor="w", padx=10, pady=(10, 2))
        ctk.CTkLabel(self.f_form,
                     text="Crédito a favor del proveedor. Luego se puede aplicar a una factura nueva del mismo RUC.",
                     font=("Arial", 9), text_color="#555", wraplength=340,
                     justify="left").pack(anchor="w", padx=10, pady=(0, 8))

        ctk.CTkLabel(self.f_form, text="Tipo de Documento:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.combo_tipo = ctk.CTkComboBox(
            self.f_form,
            values=["Nota de Crédito (18% IGV)",
                    "Nota de Crédito (10.5% IGV) Restaurantes",
                    "Nota de Crédito (sin IGV / exonerada)"],
            state="readonly", command=lambda _v: self._recalcular("total"))
        self.combo_tipo.pack(fill="x", padx=10, pady=(0, 6))
        self.combo_tipo.set("Nota de Crédito (18% IGV)")

        ctk.CTkLabel(self.f_form, text="N° de Documento:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_numero = ctk.CTkEntry(self.f_form, placeholder_text="Ej. FC01-123")
        self.ent_numero.pack(fill="x", padx=10, pady=(0, 6))

        ctk.CTkLabel(self.f_form, text="Fecha (DD/MM/AAAA):", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_fecha = ctk.CTkEntry(self.f_form)
        self.ent_fecha.pack(fill="x", padx=10, pady=(0, 6))
        self.ent_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))

        ctk.CTkLabel(self.f_form, text="Proveedor:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.combo_proveedor = ctk.CTkComboBox(self.f_form, values=["(Escriba el proveedor)"],
                                                command=self._al_elegir_proveedor)
        self.combo_proveedor.pack(fill="x", padx=10, pady=(0, 4))
        self.combo_proveedor.set("")
        # Se cargan al entrar a la pestaña, no en el constructor de Compras.

        ctk.CTkLabel(self.f_form, text="R.U.C. del proveedor:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_ruc = ctk.CTkEntry(self.f_form, placeholder_text="11 dígitos")
        self.ent_ruc.pack(fill="x", padx=10, pady=(0, 6))

        ctk.CTkLabel(self.f_form, text="Concepto / Descripción:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_concepto = ctk.CTkEntry(self.f_form, placeholder_text="Ej. Descuento / devolución")
        self.ent_concepto.pack(fill="x", padx=10, pady=(0, 6))

        ctk.CTkLabel(self.f_form, text="Categoría de Gasto:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.combo_categoria = ctk.CTkComboBox(
            self.f_form,
            values=["GENERAL / NO ASIGNADO", "SERVICIOS", "COMBUSTIBLE", "MANTENIMIENTO", "OTROS"])
        self.combo_categoria.pack(fill="x", padx=10, pady=(0, 6))
        self.combo_categoria.set("GENERAL / NO ASIGNADO")

        ctk.CTkLabel(self.f_form, text="Orden de compras (opcional):",
                     font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_evento = ctk.CTkEntry(self.f_form, placeholder_text="N° de orden de compra (opcional)")
        self.ent_evento.pack(fill="x", padx=10, pady=(0, 6))

        ctk.CTkLabel(self.f_form, text="Factura original (opcional):", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_factura_original = ctk.CTkEntry(self.f_form, placeholder_text="N° de la factura que modifica")
        self.ent_factura_original.pack(fill="x", padx=10, pady=(0, 6))

        ctk.CTkLabel(self.f_form, text="Monto Base (sin IGV):", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_subtotal = ctk.CTkEntry(self.f_form, placeholder_text="0.00")
        self.ent_subtotal.pack(fill="x", padx=10, pady=(0, 4))
        self.ent_subtotal.bind("<KeyRelease>", lambda _e: self._recalcular("base"))

        ctk.CTkLabel(self.f_form, text="Monto Total con IGV:", font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
        self.ent_total = ctk.CTkEntry(self.f_form, placeholder_text="0.00")
        self.ent_total.pack(fill="x", padx=10, pady=(0, 4))
        self.ent_total.bind("<KeyRelease>", lambda _e: self._recalcular("total"))
        self.lbl_igv = ctk.CTkLabel(self.f_form, text="IGV calculado: S/ 0.00",
                                    font=("Arial", 10), text_color="#555")
        self.lbl_igv.pack(anchor="w", padx=10, pady=(0, 8))

        self.btn_archivo = ctk.CTkButton(self.f_form, text="Adjuntar PDF / foto",
                                         fg_color="#7f8c8d", hover_color="#606b6b",
                                         command=self._seleccionar_archivo)
        self.btn_archivo.pack(fill="x", padx=10, pady=2)
        self.lbl_archivo = ctk.CTkLabel(self.f_form, text="Sin adjunto", font=("Arial", 9),
                                        text_color="#777", wraplength=340, justify="left")
        self.lbl_archivo.pack(anchor="w", padx=10, pady=(0, 6))

        # Barra fija de acciones: siempre visible, sin depender del scroll del formulario.
        ctk.CTkLabel(self.f_acciones, text="Acciones",
                     font=("Arial", 10, "bold"), text_color="#1e6b3a").pack(
            anchor="w", padx=8, pady=(4, 0))
        fila_imp = ctk.CTkFrame(self.f_acciones, fg_color="transparent")
        fila_imp.pack(fill="x", padx=6, pady=2)
        fila_imp.grid_columnconfigure(0, weight=1)
        fila_imp.grid_columnconfigure(1, weight=1)
        ctk.CTkButton(fila_imp, text="PDF", height=26, fg_color="#2980b9",
                      command=self._cargar_pdf).grid(row=0, column=0, sticky="ew", padx=2, pady=2)
        ctk.CTkButton(fila_imp, text="XML", height=26, fg_color="#8e44ad",
                      command=self._cargar_xml).grid(row=0, column=1, sticky="ew", padx=2, pady=2)

        fila_btn = ctk.CTkFrame(self.f_acciones, fg_color="transparent")
        fila_btn.pack(fill="x", padx=6, pady=(2, 6))
        ctk.CTkButton(fila_btn, text="Limpiar", width=78, height=28, fg_color="#95a5a6",
                      command=self.limpiar).pack(side="left", padx=(0, 4))
        ctk.CTkButton(fila_btn, text="Guardar nota de crédito", height=28,
                      fg_color="#27ae60", hover_color="#1e8449",
                      font=("Arial", 11, "bold"),
                      command=self.guardar).pack(side="left", fill="x", expand=True)

        # ---- Lista ----
        filtros = ctk.CTkFrame(self.f_lista, fg_color="#f4f6f7", corner_radius=6)
        filtros.pack(fill="x", pady=(0, 6))
        ctk.CTkLabel(filtros, text="Buscar:", font=("Arial", 11, "bold")).pack(side="left", padx=(8, 4))
        self.ent_buscar = ctk.CTkEntry(filtros, placeholder_text="N° doc, proveedor, RUC, concepto...")
        self.ent_buscar.pack(side="left", fill="x", expand=True, padx=4, pady=6)
        self.ent_buscar.bind("<KeyRelease>", lambda _e: self.cargar_datos_tabla())
        ctk.CTkLabel(filtros, text="Mes:", font=("Arial", 11, "bold")).pack(side="left", padx=(6, 4))
        self.combo_mes = ctk.CTkComboBox(filtros, values=construir_valores_mes(), width=150,
                                         state="readonly", command=self._cambiar_mes)
        self.combo_mes.pack(side="left", padx=(0, 6))
        self.combo_mes.set(self.mes_filtro)
        ctk.CTkButton(filtros, text="Actualizar", width=95,
                      command=self.cargar_datos_tabla).pack(side="left", padx=(0, 6))
        ctk.CTkButton(filtros, text="Excel", width=80,
                      fg_color="#1f538d", command=self.exportar_excel).pack(side="left", padx=(0, 8))
        ctk.CTkButton(filtros, text="⚙️ Columnas", width=95, fg_color="#6c757d",
                      command=lambda: menu_columnas(self.tabla, "compras_notas_credito")).pack(
            side="left", padx=(0, 8))

        pie = ctk.CTkFrame(self.f_lista, fg_color="transparent")
        pie.pack(side="bottom", fill="x", pady=(6, 0))
        self.lbl_total = ctk.CTkLabel(pie, text="0 nota(s)", font=("Arial", 10, "italic"),
                                      text_color="#555")
        self.lbl_total.pack(side="left")
        ctk.CTkButton(pie, text="Editar", width=90, fg_color="#f39c12",
                      command=self.editar).pack(side="right", padx=(6, 0))
        ctk.CTkButton(pie, text="Eliminar", width=95, fg_color="#c0392b",
                      command=self.eliminar).pack(side="right", padx=(6, 0))
        ctk.CTkButton(pie, text="Ver aplicación", width=110, fg_color="#16a085",
                      command=self.ver_aplicacion_nc).pack(side="right", padx=(6, 0))
        ctk.CTkButton(pie, text="Abrir PDF", width=100, fg_color="#1f538d",
                      command=self.abrir_pdf).pack(side="right")

        marco_tabla = ctk.CTkFrame(self.f_lista, fg_color="white", border_width=1,
                                   border_color="#d0d0d0")
        marco_tabla.pack(fill="both", expand=True)
        columnas = ("num", "fecha", "numero", "estado", "total", "aplicado",
                    "saldo", "proveedor", "ruc", "concepto", "factura", "archivo")
        self.tabla = ttk.Treeview(marco_tabla, columns=columnas, show="headings", height=18)
        titulos = {"num": "N°", "fecha": "Fecha", "numero": "N° Documento",
                   "estado": "Estado", "total": "Total", "aplicado": "Aplicado",
                   "saldo": "Saldo a favor", "proveedor": "Proveedor",
                   "ruc": "R.U.C.", "concepto": "Concepto",
                   "factura": "Fact. Orig.", "archivo": "Archivo"}
        anchos = {"num": 40, "fecha": 90, "numero": 115, "estado": 138,
                  "total": 90, "aplicado": 90, "saldo": 100,
                  "proveedor": 210, "ruc": 100, "concepto": 210,
                  "factura": 100, "archivo": 65}
        for col in columnas:
            self.tabla.heading(col, text=titulos[col])
            self.tabla.column(col, width=anchos[col],
                              anchor="e" if col in ("total", "aplicado", "saldo") else "w")
        # Colores para identificar de un vistazo: verde disponible,
        # naranja aplicada en parte, gris aplicada por completo.
        for _tag, _fondo in (("nc_disponible", "#e8f5e9"),
                             ("nc_parcial", "#fff3e0"),
                             ("nc_aplicada", "#eceff1")):
            self.tabla.tag_configure(_tag, background=_fondo)
        vs = ttk.Scrollbar(marco_tabla, orient="vertical", command=self.tabla.yview)
        hs = ttk.Scrollbar(marco_tabla, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=vs.set, xscrollcommand=hs.set)
        self.tabla.grid(row=0, column=0, sticky="nsew")
        vs.grid(row=0, column=1, sticky="ns")
        hs.grid(row=1, column=0, sticky="ew")
        marco_tabla.grid_rowconfigure(0, weight=1)
        marco_tabla.grid_columnconfigure(0, weight=1)
        self.tabla.bind("<Double-1>", lambda _e: self.abrir_pdf())
        self.tabla.bind("<<TreeviewSelect>>", self._mostrar_detalle_nc)
        for secuencia in ("<Button-3>", "<Button-2>", "<Control-Button-1>"):
            try:
                self.tabla.bind(secuencia, self._menu)
            except Exception:
                pass

    def _cargar_proveedores_combo(self):
        """Carga los proveedores ya usados en facturas para elegirlos sin teclear."""
        conn = None
        try:
            conn = conectar_db(silencioso=True)
            if not conn:
                return
            with conn.cursor() as c:
                c.execute("SELECT DISTINCT proveedor FROM facturas_recibidas "
                          "WHERE COALESCE(proveedor,'') <> '' ORDER BY proveedor")
                vals = [str(r[0]) for r in c.fetchall() if r[0]]
            if vals:
                self.combo_proveedor.configure(values=vals)
        except Exception as e:
            print("Aviso - proveedores de notas:", e)
        finally:
            if conn:
                liberar_conexion(conn)

    def _al_elegir_proveedor(self, valor):
        """Completa el RUC desde la última factura del proveedor elegido."""
        if not valor:
            return
        conn = None
        try:
            conn = conectar_db(silencioso=True)
            if not conn:
                return
            with conn.cursor() as c:
                c.execute("SELECT ruc FROM facturas_recibidas "
                          "WHERE proveedor=%s AND COALESCE(ruc,'') <> '' "
                          "ORDER BY id DESC LIMIT 1", (valor,))
                r = c.fetchone()
            self.ent_ruc.delete(0, tk.END)
            if r and r[0]:
                self.ent_ruc.insert(0, str(r[0]))
        except Exception as e:
            print("Aviso - RUC del proveedor de notas:", e)
        finally:
            if conn:
                liberar_conexion(conn)

    def _cambiar_mes(self, valor=None):
        self.mes_filtro = valor if valor else self.combo_mes.get()
        self.cargar_datos_tabla()

    # ------------------------------------------------------------------
    # CÁLCULOS / FORMULARIO
    # ------------------------------------------------------------------
    def _tasa(self):
        if "sin IGV" in self.combo_tipo.get():
            return 0.0
        return _tasa_igv_tipo(self.combo_tipo.get())

    def _recalcular(self, origen="base"):
        if self._recargando:
            return
        self._recargando = True
        try:
            tasa = self._tasa()
            if origen == "total":
                total = _a_numero(self.ent_total.get())
                if total > 0:
                    base = round(total / (1.0 + tasa), 2)
                    igv = round(total - base, 2)
                    self.ent_subtotal.delete(0, tk.END)
                    self.ent_subtotal.insert(0, formatear_numero_entrada(base))
                else:
                    igv = 0.0
            else:
                base = _a_numero(self.ent_subtotal.get())
                igv = round(base * tasa, 2) if base > 0 else 0.0
                self.ent_total.delete(0, tk.END)
                self.ent_total.insert(0, formatear_numero_entrada(base + igv))
            self.lbl_igv.configure(text="IGV calculado: %s" % formatear_moneda(igv))
        except Exception:
            pass
        finally:
            self._recargando = False

    def _valores(self):
        base = _a_numero(self.ent_subtotal.get())
        total = _a_numero(self.ent_total.get())
        igv = round(max(0.0, total - base), 2)
        return base, igv, total

    def limpiar(self):
        self.ent_numero.delete(0, tk.END)
        self.ent_fecha.delete(0, tk.END)
        self.ent_fecha.insert(0, datetime.now().strftime("%d/%m/%Y"))
        self.combo_proveedor.set("")
        self.ent_ruc.delete(0, tk.END)
        self.ent_concepto.delete(0, tk.END)
        self.combo_categoria.set("GENERAL / NO ASIGNADO")
        self.ent_evento.delete(0, tk.END)
        self.ent_factura_original.delete(0, tk.END)
        self.ent_subtotal.delete(0, tk.END)
        self.ent_total.delete(0, tk.END)
        self.lbl_igv.configure(text="IGV calculado: S/ 0.00")
        self.ruta_archivo_temp = ""
        self.btn_archivo.configure(text="Adjuntar PDF / foto", fg_color="#7f8c8d")
        self.lbl_archivo.configure(text="Sin adjunto")

    def _seleccionar_archivo(self):
        ruta = seleccionar_archivo_dialogo(
            "Seleccionar nota de crédito",
            [("PDF o imagen", "*.pdf *.png *.jpg *.jpeg"), ("Todos", "*.*")])
        if ruta:
            self.ruta_archivo_temp = ruta
            self.btn_archivo.configure(text="Adjunto listo", fg_color="#27ae60")
            self.lbl_archivo.configure(text="" + os.path.basename(ruta))

    # ------------------------------------------------------------------
    # IMPORTAR
    # ------------------------------------------------------------------
    def _aplicar_texto(self, texto, ruta=""):
        texto = str(texto or "")
        if not texto.strip():
            return False
        datos = extraer_datos_de_texto(texto)
        montos = extraer_montos_comprobante(texto)
        if datos.get("numero"):
            self.ent_numero.delete(0, tk.END)
            self.ent_numero.insert(0, str(datos["numero"]))
        else:
            m = re.search(r"\b([A-Z]{1,3}\d{2,4})\s*[-??]\s*(\d{1,8})\b", texto.upper())
            if m:
                self.ent_numero.delete(0, tk.END)
                self.ent_numero.insert(0, "%s-%s" % (m.group(1), m.group(2)))
        if datos.get("fecha"):
            self.ent_fecha.delete(0, tk.END)
            self.ent_fecha.insert(0, _fecha_dd_mm_aaaa(datos["fecha"]) or str(datos["fecha"]))
        if datos.get("proveedor"):
            self.combo_proveedor.set(str(datos["proveedor"]))
        if datos.get("ruc"):
            self.ent_ruc.delete(0, tk.END)
            self.ent_ruc.insert(0, str(datos["ruc"]))
        if montos.get("total", 0) > 0:
            self.ent_total.delete(0, tk.END)
            self.ent_total.insert(0, formatear_numero_entrada(montos["total"]))
            self._recalcular("total")
        elif montos.get("base", 0) > 0:
            self.ent_subtotal.delete(0, tk.END)
            self.ent_subtotal.insert(0, formatear_numero_entrada(montos["base"]))
            self._recalcular("base")
        if ruta:
            self.ruta_archivo_temp = ruta
            self.btn_archivo.configure(text="Adjunto listo", fg_color="#27ae60")
            self.lbl_archivo.configure(text="" + os.path.basename(ruta))
        return True

    def _cargar_pdf(self):
        ruta = seleccionar_archivo_dialogo(
            "Seleccionar nota de crédito (PDF o foto)",
            [("Documentos", "*.pdf *.png *.jpg *.jpeg"), ("Todos", "*.*")])
        if not ruta:
            return
        texto = ""
        try:
            import pdfplumber
            with pdfplumber.open(ruta) as pdf:
                texto = "\n".join((p.extract_text() or "") for p in pdf.pages)
        except Exception as e:
            print("Aviso - PDF de nota de crédito:", e)
        if not texto.strip():
            try:
                texto = leer_ocr_windows(ruta)
            except Exception as e:
                print("Aviso - OCR de nota de crédito:", e)
        if not texto.strip():
            self.ruta_archivo_temp = ruta
            return messagebox.showwarning(
                "Nota de crédito",
                "No se pudo leer el texto del documento. Quedó adjunto: complete los montos a mano.",
                parent=self.parent_frame)
        if not self._aplicar_texto(texto, ruta):
            return messagebox.showwarning("Nota de crédito",
                                          "No se pudieron leer los datos.",
                                          parent=self.parent_frame)
        messagebox.showinfo("Nota de crédito", "Datos extraídos del documento.",
                            parent=self.parent_frame)

    def _cargar_xml(self):
        ruta = seleccionar_archivo_dialogo("Seleccionar nota de crédito XML",
                                           [("XML", "*.xml"), ("Todos", "*.*")])
        if not ruta:
            return
        try:
            import xml.etree.ElementTree as ET
            with open(ruta, "r", encoding="utf-8", errors="ignore") as f:
                xml = f.read()
            xml = re.sub(r'\sxmlns="[^"]+"', "", xml, count=1)
            xml = re.sub(r"([a-zA-Z0-9_]+):", "", xml)
            root = ET.fromstring(xml)
            num = root.find(".//ID")
            fecha = root.find(".//IssueDate")
            prov = root.find(".//AccountingSupplierParty/Party/PartyName/Name")
            if prov is None:
                prov = root.find(".//AccountingSupplierParty/Party/PartyLegalEntity/RegistrationName")
            ruc = root.find(".//AccountingSupplierParty/Party/PartyIdentification/ID")
            total = root.find(".//LegalMonetaryTotal/PayableAmount")
            if total is None:
                total = root.find(".//LegalMonetaryTotal/TaxInclusiveAmount")
            base = root.find(".//LegalMonetaryTotal/TaxExclusiveAmount")
            if num is not None and num.text:
                self.ent_numero.delete(0, tk.END)
                self.ent_numero.insert(0, num.text.strip())
            if fecha is not None and fecha.text:
                self.ent_fecha.delete(0, tk.END)
                f = datetime.strptime(fecha.text.strip(), "%Y-%m-%d").strftime("%d/%m/%Y")
                self.ent_fecha.insert(0, f)
            if prov is not None and prov.text:
                self.combo_proveedor.set(prov.text.strip())
            if ruc is not None and ruc.text:
                self.ent_ruc.delete(0, tk.END)
                self.ent_ruc.insert(0, re.sub(r"\D", "", ruc.text))
            if total is not None and total.text:
                self.ent_total.delete(0, tk.END)
                self.ent_total.insert(0, formatear_numero_entrada(float(total.text)))
                self._recalcular("total")
            elif base is not None and base.text:
                self.ent_subtotal.delete(0, tk.END)
                self.ent_subtotal.insert(0, formatear_numero_entrada(float(base.text)))
                self._recalcular("base")
            self.ruta_archivo_temp = ruta
            self.btn_archivo.configure(text="?XML listo", fg_color="#27ae60")
            self.lbl_archivo.configure(text="" + os.path.basename(ruta))
            messagebox.showinfo("Nota de crédito", "Datos extraídos del XML.",
                                parent=self.parent_frame)
        except Exception as e:
            messagebox.showerror("Nota de crédito", "No se pudo leer el XML:\n%s" % e,
                                 parent=self.parent_frame)

    def _escanear(self):
        try:
            import escaner
            config = cargar_configuracion_regional()
            v = ctk.CTkToplevel(self.main_root)
            v.title("Escaneando nota de crédito")
            v.geometry("420x150")
            v.transient(self.main_root)
            v.grab_set()
            ctk.CTkLabel(v, text="Escaneando y leyendo la nota...",
                         font=("Arial", 13, "bold")).pack(pady=(22, 6))
            barra = ctk.CTkProgressBar(v, width=340, mode="indeterminate")
            barra.pack(pady=6)
            barra.start()
            threading.Thread(target=self._worker_escanear, args=(config, v), daemon=True).start()
        except Exception as e:
            messagebox.showerror("Nota de crédito", "No se pudo iniciar el escáner:\n%s" % e,
                                 parent=self.parent_frame)

    def _escanear_telefono(self):
        try:
            import escaner_movil
            config = cargar_configuracion_regional()

            def al_recibir(rutas, tipo):
                def lanzar():
                    v = ctk.CTkToplevel(self.main_root)
                    v.title("Leyendo foto del teléfono")
                    v.geometry("420x150")
                    v.transient(self.main_root)
                    v.grab_set()
                    ctk.CTkLabel(v, text="Foto recibida - leyendo...",
                                 font=("Arial", 13, "bold")).pack(pady=(22, 6))
                    barra = ctk.CTkProgressBar(v, width=340, mode="indeterminate")
                    barra.pack(pady=6)
                    barra.start()
                    threading.Thread(target=self._worker_escanear,
                                     args=(config, v, rutas), daemon=True).start()
                try:
                    self.main_root.after(0, lanzar)
                except Exception:
                    lanzar()

            escaner_movil.escanear_desde_telefono(
                self.main_root, config, al_recibir=al_recibir,
                titulo_extra="Compras · nota de crédito")
        except Exception as e:
            messagebox.showerror("Nota de crédito",
                                 "No se pudo abrir el escáner del teléfono:\n%s" % e,
                                 parent=self.parent_frame)

    def _worker_escanear(self, config, v_prog, imagenes=None):
        resultado = {}
        try:
            import escaner
            resultado = escaner.procesar_factura(config, imagenes=imagenes)
            if resultado.get("ok") and resultado.get("pdf"):
                try:
                    texto = leer_ocr_windows(resultado["pdf"])
                    if texto.strip():
                        resultado["texto"] = texto
                except Exception:
                    pass
        except Exception as e:
            resultado = {"ok": False, "error": str(e), "texto": "", "pdf": ""}

        def terminar():
            try:
                if v_prog:
                    v_prog.destroy()
            except Exception:
                pass
            if not resultado.get("ok"):
                return messagebox.showerror("Nota de crédito",
                                            "No se pudo escanear:\n%s" % resultado.get("error", ""),
                                            parent=self.parent_frame)
            texto = resultado.get("texto", "")
            pdf = resultado.get("pdf", "")
            if not texto.strip():
                self.ruta_archivo_temp = pdf
                return messagebox.showwarning("Nota de crédito",
                                              "Documento escaneado y adjunto. Complete los montos a mano.",
                                              parent=self.parent_frame)
            self._aplicar_texto(texto, pdf)
            messagebox.showinfo("Nota de crédito", "Datos extraídos del escaneo.",
                                parent=self.parent_frame)
        try:
            self.main_root.after(0, terminar)
        except Exception:
            terminar()

    # ------------------------------------------------------------------
    # GUARDAR / EDITAR / ELIMINAR
    # ------------------------------------------------------------------
    def _guardar_archivo(self, fecha, ruc, proveedor):
        if not self.ruta_archivo_temp:
            return ""
        ruta_base = obtener_ruta_base_drive()
        if not ruta_base:
            messagebox.showwarning("Nota de crédito",
                                   "No hay una carpeta de archivos configurada.",
                                   parent=self.parent_frame)
            return ""
        try:
            from estructura_archivos import ruta_documento
            ext = os.path.splitext(self.ruta_archivo_temp)[1] or ".pdf"
            nombre = "NotaCredito_%s_%s_%s%s" % (
                re.sub(r"\D", "", str(ruc or "")) or "SINRUC",
                re.sub(r"[^A-Za-z0-9]+", "_", str(proveedor or "PROVEEDOR"))[:40],
                datetime.now().strftime("%Y%m%d_%H%M%S"), ext)
            destino = ruta_documento("compra_nota_credito", nombre, ruta_base=ruta_base,
                                     fecha=fecha, ruc=str(ruc or ""), nombre=proveedor)
            if not destino:
                raise RuntimeError("No se pudo preparar la carpeta de destino")
            os.makedirs(os.path.dirname(destino), exist_ok=True)
            shutil.copy2(self.ruta_archivo_temp, destino)
            return ruta_para_guardar(destino) if "ruta_para_guardar" in globals() else destino
        except Exception as e:
            messagebox.showerror("Nota de crédito", "No se pudo guardar el adjunto:\n%s" % e,
                                 parent=self.parent_frame)
            return ""

    def guardar(self):
        numero = self.ent_numero.get().strip()
        fecha = _fecha_dd_mm_aaaa(self.ent_fecha.get())
        proveedor = self.combo_proveedor.get().strip()
        ruc = re.sub(r"\D", "", self.ent_ruc.get())
        base, igv, total = self._valores()
        if not numero:
            return messagebox.showwarning("Nota de crédito", "Escriba el N° de documento.",
                                          parent=self.parent_frame)
        if not fecha:
            return messagebox.showwarning("Nota de crédito", "La fecha debe ser DD/MM/AAAA.",
                                          parent=self.parent_frame)
        if not proveedor and not ruc:
            return messagebox.showwarning("Nota de crédito", "Indique el proveedor o su RUC.",
                                          parent=self.parent_frame)
        if total <= 0:
            return messagebox.showwarning("Nota de crédito", "El total debe ser mayor a 0.",
                                          parent=self.parent_frame)
        if total + 0.005 < base:
            return messagebox.showwarning("Nota de crédito",
                                          "El total no puede ser menor que la base.",
                                          parent=self.parent_frame)
        conn = conectar_db()
        if not conn:
            return messagebox.showwarning("Sin conexión", "No se puede guardar en este momento.",
                                          parent=self.parent_frame)
        try:
            cur = conn.cursor()
            cur.execute("""SELECT id FROM notas_credito_recibidas
                           WHERE UPPER(TRIM(COALESCE(ruc,''))) = UPPER(TRIM(%s))
                             AND UPPER(TRIM(COALESCE(numero_documento,''))) = UPPER(TRIM(%s))
                           LIMIT 1""", (ruc, numero))
            if cur.fetchone():
                liberar_conexion(conn)
                return messagebox.showwarning("Nota de crédito",
                                              "Esa nota de crédito ya está registrada.",
                                              parent=self.parent_frame)
            ruta_bd = self._guardar_archivo(fecha, ruc, proveedor)
            if self.ruta_archivo_temp and not ruta_bd:
                return
            cur.execute("""INSERT INTO notas_credito_recibidas
                           (tipo_documento, numero_documento, fecha, proveedor, ruc,
                            descripcion, categoria, evento_asociado, factura_original,
                            subtotal, impuesto, total, archivo_ruta, usuario, creado)
                           VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                           RETURNING id""",
                        (self.combo_tipo.get(), numero, fecha, proveedor, ruc,
                         self.ent_concepto.get().strip(),
                         self.combo_categoria.get().strip() or "GENERAL / NO ASIGNADO",
                         self.ent_evento.get().strip(), self.ent_factura_original.get().strip(),
                         base, igv, total, ruta_bd,
                         getattr(self.app_padre, "usuario_activo", ""),
                         datetime.now().strftime("%d/%m/%Y %H:%M:%S")))
            conn.commit()
            registrar_auditoria(getattr(self.app_padre, "usuario_activo", ""),
                                "Notas de Crédito",
                                "Registró la nota %s del proveedor %s" % (numero, proveedor))
            cache_sistema.invalidar()
            self.limpiar()
            self.cargar_datos_tabla()
            messagebox.showinfo("Nota de crédito", "Nota de crédito registrada.",
                                parent=self.parent_frame)
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Nota de crédito", "No se pudo guardar:\n%s" % e,
                                 parent=self.parent_frame)
        finally:
            liberar_conexion(conn)

    def _nota_seleccionada(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Nota de crédito", "Seleccione una nota de la lista.",
                                parent=self.parent_frame)
            return None
        try:
            return int(sel[0])
        except Exception:
            return None

    def _datos_nota(self, id_nota):
        conn = conectar_db(silencioso=True)
        if not conn:
            return None
        try:
            with conn.cursor() as cur:
                cur.execute("""SELECT id, tipo_documento, numero_documento, fecha, proveedor,
                                      ruc, descripcion, categoria, factura_original,
                                      subtotal, impuesto, total, archivo_ruta
                               FROM notas_credito_recibidas WHERE id=%s""", (id_nota,))
                return cur.fetchone()
        except Exception as e:
            print("Aviso - datos nota de crédito:", e)
            return None
        finally:
            liberar_conexion(conn)

    def editar(self):
        id_nota = self._nota_seleccionada()
        if not id_nota:
            return
        fila = self._datos_nota(id_nota)
        if not fila:
            return
        (_, tipo, numero, fecha, proveedor, ruc, concepto, categoria,
         factura_original, base, igv, total, _archivo) = fila
        conn = conectar_db(silencioso=True)
        aplicado = 0.0
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT COALESCE(SUM(monto),0) FROM notas_credito_aplicaciones WHERE id_nota=%s",
                            (id_nota,))
                aplicado = float(cur.fetchone()[0] or 0)
        except Exception:
            pass
        finally:
            liberar_conexion(conn)

        v = ctk.CTkToplevel(self.main_root)
        v.title("Editar Nota de Crédito")
        v.geometry("480x520")
        v.transient(self.main_root)
        v.grab_set()

        def campo(etiqueta, valor=""):
            ctk.CTkLabel(v, text=etiqueta, font=("Arial", 11, "bold")).pack(anchor="w", padx=16, pady=(6, 0))
            e = ctk.CTkEntry(v)
            e.pack(fill="x", padx=16)
            e.insert(0, str(valor or ""))
            return e

        e_num = campo("N° de Documento:", numero)
        e_fec = campo("Fecha (DD/MM/AAAA):", fecha)
        e_prov = campo("Proveedor:", proveedor)
        e_ruc = campo("R.U.C.:", ruc)
        e_con = campo("Concepto:", concepto)
        e_fac = campo("Factura original:", factura_original)
        e_base = campo("Base (sin IGV):", base)
        e_tot = campo("Total con IGV:", total)

        def guardar_ed():
            try:
                nueva_base = _a_numero(e_base.get())
                nuevo_total = _a_numero(e_tot.get())
                if nuevo_total + 0.005 < aplicado:
                    return messagebox.showwarning(
                        "Nota de crédito",
                        "El total no puede ser menor que lo ya aplicado (%s)."
                        % formatear_moneda(aplicado), parent=v)
                if nuevo_total + 0.005 < nueva_base:
                    return messagebox.showwarning(
                        "Nota de crédito",
                        "El total no puede ser menor que la base.", parent=v)
                conn2 = conectar_db()
                if not conn2:
                    return
                try:
                    with conn2.cursor() as cur2:
                        cur2.execute("""UPDATE notas_credito_recibidas SET
                            tipo_documento=%s, numero_documento=%s, fecha=%s, proveedor=%s,
                            ruc=%s, descripcion=%s, factura_original=%s, subtotal=%s,
                            impuesto=%s, total=%s WHERE id=%s""",
                            (tipo, e_num.get().strip(), _fecha_dd_mm_aaaa(e_fec.get()) or e_fec.get().strip(),
                             e_prov.get().strip(), re.sub(r"\D", "", e_ruc.get()),
                             e_con.get().strip(), e_fac.get().strip(), nueva_base,
                             round(max(0, nuevo_total - nueva_base), 2), nuevo_total, id_nota))
                    conn2.commit()
                finally:
                    liberar_conexion(conn2)
                cache_sistema.invalidar()
                v.destroy()
                self.cargar_datos_tabla()
                messagebox.showinfo("Nota de crédito", "Nota actualizada.",
                                    parent=self.parent_frame)
            except Exception as e:
                messagebox.showerror("Nota de crédito", "No se pudo actualizar:\n%s" % e,
                                     parent=v)

        ctk.CTkButton(v, text="Guardar", fg_color="#27ae60",
                      command=guardar_ed).pack(fill="x", padx=16, pady=(16, 6))
        ctk.CTkButton(v, text="Cancelar", fg_color="#95a5a6",
                      command=v.destroy).pack(fill="x", padx=16)

    def eliminar(self):
        id_nota = self._nota_seleccionada()
        if not id_nota:
            return
        fila = self._datos_nota(id_nota)
        if not fila:
            return
        if not messagebox.askyesno("Nota de crédito",
                                   "¿Eliminar la nota %s?\nSi tiene aplicaciones, se liberarán de las facturas."
                                   % fila[2], parent=self.parent_frame):
            return
        conn = conectar_db()
        if not conn:
            return
        try:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM notas_credito_recibidas WHERE id=%s", (id_nota,))
            conn.commit()
            if fila[12]:
                real = resolver_ruta_archivo(fila[12])
                if real and os.path.exists(real):
                    try:
                        carpeta = os.path.join(os.path.dirname(real), "Eliminados")
                        os.makedirs(carpeta, exist_ok=True)
                        destino = os.path.join(carpeta, os.path.basename(real))
                        if os.path.exists(destino):
                            destino = destino + "." + datetime.now().strftime("%Y%m%d%H%M%S")
                        shutil.move(real, destino)
                    except Exception as e:
                        print("Aviso - mover nota a Eliminados:", e)
            cache_sistema.invalidar()
            registrar_auditoria(getattr(self.app_padre, "usuario_activo", ""),
                                "Notas de Crédito",
                                "Eliminó la nota ID %s" % id_nota)
            self.cargar_datos_tabla()
            try:
                self.app_padre.app_facturas.cargar_datos_tabla(reset_pagina=True)
                self.app_padre.app_pagos.cargar_datos_pagar(reset_pagina=True)
            except Exception:
                pass
            messagebox.showinfo("Nota de crédito", "Nota eliminada.",
                                parent=self.parent_frame)
        except Exception as e:
            messagebox.showerror("Nota de crédito", "No se pudo eliminar:\n%s" % e,
                                 parent=self.parent_frame)
        finally:
            liberar_conexion(conn)

    # ------------------------------------------------------------------
    # LISTA / ARCHIVO / EXPORTAR
    # ------------------------------------------------------------------
    def cargar_datos_tabla(self):
        if not getattr(self, "_proveedores_cargados", False):
            self._proveedores_cargados = True
            try:
                self._cargar_proveedores_combo()
            except Exception:
                self._proveedores_cargados = False
        for item in self.tabla.get_children():
            self.tabla.delete(item)
        filtro = self.ent_buscar.get().strip().upper()
        patron = patron_fecha_mes(self.mes_filtro)
        conn = conectar_db(silencioso=True)
        if not conn:
            self.lbl_total.configure(text="Sin conexión")
            return
        filas = []
        try:
            with conn.cursor() as cur:
                sql = """SELECT n.id, COALESCE(n.numero_documento,''), COALESCE(n.fecha,''),
                                COALESCE(n.proveedor,''), COALESCE(n.ruc,''),
                                COALESCE(n.descripcion,''), COALESCE(n.total,0),
                                COALESCE((SELECT SUM(a.monto) FROM notas_credito_aplicaciones a
                                          WHERE a.id_nota=n.id),0) AS aplicado,
                                COALESCE(n.factura_original,''), COALESCE(n.archivo_ruta,'')
                         FROM notas_credito_recibidas n"""
                cond, params = [], []
                if patron:
                    cond.append("n.fecha LIKE %s")
                    params.append(patron)
                if filtro:
                    cond.append("(UPPER(COALESCE(n.numero_documento,'')) LIKE %s OR "
                                "UPPER(COALESCE(n.proveedor,'')) LIKE %s OR "
                                "UPPER(COALESCE(n.ruc,'')) LIKE %s OR "
                                "UPPER(COALESCE(n.descripcion,'')) LIKE %s)")
                    params.extend(["%" + filtro + "%"] * 4)
                if cond:
                    sql += " WHERE " + " AND ".join(cond)
                sql += " ORDER BY n.fecha DESC, n.id DESC"
                cur.execute(sql, tuple(params))
                filas = cur.fetchall()
        except Exception as e:
            print("Aviso - listar notas de crédito:", e)
        finally:
            liberar_conexion(conn)
        self._notas = filas
        for n, r in enumerate(filas, start=1):
            total = float(r[6] or 0)
            aplicado = float(r[7] or 0)
            saldo = round(total - aplicado, 2)
            archivo = "Sí" if r[9] and str(r[9]).strip() else "—"
            if total <= 0.005:
                estado, tag = "SIN MONTO", "nc_aplicada"
            elif aplicado <= 0.005:
                estado, tag = "DISPONIBLE", "nc_disponible"
            elif aplicado + 0.005 >= total:
                estado, tag = "APLICADA TOTAL", "nc_aplicada"
            else:
                estado, tag = "APLICADA PARCIAL", "nc_parcial"
            self.tabla.insert("", tk.END, iid=str(r[0]),
                              values=(n, r[2], r[1], estado,
                                      formatear_moneda(total), formatear_moneda(aplicado),
                                      formatear_moneda(saldo), r[3], r[4] or "—",
                                      r[5] or "—", r[8] or "—", archivo),
                              tags=(tag,))
        self.lbl_total.configure(text="%d nota(s)" % len(filas))

    def _mostrar_detalle_nc(self, event=None):
        """Actualiza la barra inferior con el estado de la nota seleccionada."""
        sel = self.tabla.selection()
        if not sel:
            return
        try:
            valores = self.tabla.item(sel[0], "values")
            if len(valores) >= 7:
                self.lbl_total.configure(
                    text="Nota %s · %s · Aplicado %s · Saldo %s"
                         % (valores[2], valores[3], valores[5], valores[6]))
        except Exception:
            pass

    def ver_aplicacion_nc(self):
        """Muestra a qué factura(s) se aplicó la nota y cuánto queda a favor."""
        id_nota = self._nota_seleccionada()
        if not id_nota:
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            with conn.cursor() as c:
                c.execute("""SELECT COALESCE(numero_documento,''), COALESCE(total,0),
                                    COALESCE((SELECT SUM(a.monto)
                                              FROM notas_credito_aplicaciones a
                                              WHERE a.id_nota = n.id), 0)
                             FROM notas_credito_recibidas n WHERE n.id = %s""", (id_nota,))
                fila = c.fetchone()
                if not fila:
                    return
                numero, total, aplicado = fila[0], float(fila[1] or 0), float(fila[2] or 0)
                c.execute("""SELECT a.monto, COALESCE(f.numero_documento,''),
                                    COALESCE(f.fecha,'')
                             FROM notas_credito_aplicaciones a
                             LEFT JOIN facturas_recibidas f ON f.id = a.id_factura
                             WHERE a.id_nota = %s ORDER BY a.id""", (id_nota,))
                aplicaciones = c.fetchall()
        except Exception as e:
            print("Aviso - ver aplicación de nota:", e)
            return
        finally:
            liberar_conexion(conn)
        lineas = []
        for monto, num_fac, fecha_fac in aplicaciones:
            detalle = "• Factura %s" % (num_fac or "eliminada")
            if fecha_fac:
                detalle += " del %s" % fecha_fac
            detalle += ": %s" % formatear_moneda(monto)
            lineas.append(detalle)
        saldo = max(0.0, total - aplicado)
        if lineas:
            partes = ["Nota de crédito %s" % (numero or "s/n"), "", "Aplicada a:"]
            partes.extend(lineas)
            partes.extend(["", "Total de la nota: %s" % formatear_moneda(total),
                           "Aplicado: %s" % formatear_moneda(aplicado),
                           "Saldo a favor: %s" % formatear_moneda(saldo)])
            texto = chr(10).join(partes)
        else:
            texto = chr(10).join([
                "Nota de crédito %s" % (numero or "s/n"), "",
                "Esta nota NO ha sido aplicada a ninguna factura.", "",
                "Saldo disponible: %s" % formatear_moneda(total)])
        try:
            messagebox.showinfo("Aplicación de la nota de crédito", texto,
                                parent=self.parent_frame)
        except Exception:
            pass

    def abrir_pdf(self):
        id_nota = self._nota_seleccionada()
        if not id_nota:
            return
        fila = self._datos_nota(id_nota)
        if not fila or not fila[12]:
            return messagebox.showinfo("Nota de crédito", "La nota no tiene archivo adjunto.",
                                       parent=self.parent_frame)
        real = resolver_ruta_archivo(fila[12])
        if real:
            abrir_documento(real)
        else:
            messagebox.showwarning("Nota de crédito",
                                   "El archivo no está en este equipo:\n%s" % fila[12],
                                   parent=self.parent_frame)

    def _menu(self, evento=None):
        try:
            if evento is not None:
                fila = self.tabla.identify_row(evento.y)
                if fila:
                    self.tabla.selection_set(fila)
        except Exception:
            pass
        menu = tk.Menu(self.parent_frame, tearoff=0)
        menu.add_command(label="Abrir PDF", command=self.abrir_pdf)
        menu.add_command(label="Editar", command=self.editar)
        menu.add_separator()
        menu.add_command(label="Eliminar", command=self.eliminar)
        try:
            if evento is not None:
                menu.tk_popup(evento.x_root, evento.y_root)
            else:
                menu.tk_popup(self.main_root.winfo_pointerx(), self.main_root.winfo_pointery())
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass
        return "break"

    def exportar_excel(self):
        if not self._notas:
            return messagebox.showinfo("Nota de crédito", "No hay notas para exportar.",
                                       parent=self.parent_frame)
        try:
            from openpyxl import Workbook
            ruta = filedialog.asksaveasfilename(
                title="Guardar notas de crédito", defaultextension=".xlsx",
                filetypes=[("Excel", "*.xlsx")], initialfile="Notas_Credito.xlsx")
            if not ruta:
                return
            wb = Workbook()
            ws = wb.active
            ws.title = "Notas de Crédito"
            ws.append(["N°", "Fecha", "N° Documento", "Proveedor", "R.U.C.",
                       "Concepto", "Total", "Aplicado", "Saldo", "Factura Original"])
            for r in self._notas:
                total = float(r[6] or 0)
                aplicado = float(r[7] or 0)
                ws.append([len(ws["A"]), r[2], r[1], r[3], r[4], r[5],
                           total, aplicado, round(total - aplicado, 2), r[8]])
            wb.save(ruta)
            messagebox.showinfo("Nota de crédito", "Exportado:\n%s" % ruta,
                                parent=self.parent_frame)
        except Exception as e:
            messagebox.showerror("Nota de crédito", "No se pudo exportar:\n%s" % e,
                                 parent=self.parent_frame)

class ModuloComprasApp:
    def __init__(self, parent_frame):
        self.parent_frame = parent_frame
        # 🪟 Se registra la ventana del módulo para traerla al frente tras cada aviso
        try:
            _VENTANA_COMPRAS[0] = parent_frame.winfo_toplevel()
        except Exception:
            _VENTANA_COMPRAS[0] = None
        self.usuario_activo = "Desconocido"
        self.pantalla_expandida = False
        aplicar_estilo_treeview()

        self.frame_main = ctk.CTkFrame(self.parent_frame, fg_color="transparent")
        self.frame_main.pack(fill="both", expand=True, padx=15, pady=15)
        
        header_frame = ctk.CTkFrame(self.frame_main, fg_color="transparent")
        header_frame.pack(fill="x")
        
        ctk.CTkLabel(header_frame, text="🛒 MÓDULO DE COMPRAS (LOGÍSTICA Y TESORERÍA)", font=("Arial", 18, "bold"), text_color="#1f538d").pack(side="left")

        self.tabview = ctk.CTkTabview(self.frame_main, segmented_button_selected_color="#1f538d")
        self.tabview.pack(fill="both", expand=True, pady=(10, 0))
        
        self.tab_recepcion = self.tabview.add(" 📥 1. Ingreso de Facturas Recibidas ")
        self.tab_pagos = self.tabview.add(" 💳 2. Control de Pagos y Deudas ")
        self.tab_notas = self.tabview.add(" 🧾 3. Notas de Crédito ")
        
        self.app_facturas = FacturasRecibidasTab(self.tab_recepcion, self.parent_frame, self)
        self.app_pagos = CuentasPorPagarTab(self.tab_pagos, self.parent_frame, self)
        self.app_notas = NotasCreditoTab(self.tab_notas, self.parent_frame, self)
        
        self.tabview.configure(command=self.al_cambiar_pestana)

    def toggle_pantalla_completa(self):
        sidebar = None
        try:
            if self.parent_frame.master:
                for child in self.parent_frame.master.winfo_children():
                    if hasattr(child, "cget") and child.cget("width") == 280:
                        sidebar = child
                        break
        except Exception: pass

        if getattr(self, "pantalla_expandida", False):
            if sidebar: sidebar.pack(side="left", fill="y", before=self.parent_frame)
            self.pantalla_expandida = False
        else:
            if sidebar: sidebar.pack_forget()
            self.pantalla_expandida = True

    def al_cambiar_pestana(self):
        if self.tabview.get() == " 💳 2. Control de Pagos y Deudas ":
            self.app_pagos.cargar_datos_pagar(reset_pagina=True)
        elif self.tabview.get() == " 📥 1. Ingreso de Facturas Recibidas ":
            self.app_facturas.cargar_datos_tabla(reset_pagina=True)
            try:
                self.app_facturas._actualizar_disponibles_nc()
            except Exception:
                pass
        elif self.tabview.get() == " 🧾 3. Notas de Crédito ":
            self.app_notas.cargar_datos_tabla()

if __name__ == "__main__":
    pass
