# -*- coding: utf-8 -*-
"""
=================================================================
CALCULO_COBRANZA.PY — CÁLCULO DE COBRANZA QUINCENAL POR CLIENTE
=================================================================
Funcionalidades:
1. Selecciona un cliente de la base de datos y muestra su plan de
   cobro (Por Hora / Por Punto o Viaje).
2. Unidades asignadas al cliente (desde la Flota Automotriz): cada
   unidad maneja sus propios precios (Día Normal, Domingo, Feriado)
   y su cantidad de horas al día (jornada).
3. Selecciona mes, año y quincena (1ª: del 1 al 15 / 2ª: del 16 al fin).
4. Clasifica cada día de la quincena en Día Normal (Lunes a Sábado),
   Domingo o FERIADO (según la lista de Perú local/internet). El feriado
   SE MUESTRA en la quincena pero NO se cobra el día: solo suman las
   «horas extras feriado» que se registren a mano.
6. Cálculo con desglose POR UNIDAD: cada unidad aporta su base
   (días × sus precios) menos sus deducciones (horas/minutos de servicio
   no prestado, o viajes según el plan). El total del cliente es la suma
   de todas sus unidades.
   - Plan Por Hora: cobro diario = precio por hora × horas del día;
     deducción = horas ausentes × precio por hora.
   - Plan Por Punto o Viaje: el precio por viaje depende de la distancia
     (tabla Distancia → Precio normal/domingo/feriado); deducción = viajes
     no realizados × precio según distancia y tipo de día.
   - Las deducciones se registran como ASIENTOS: cada asiento lleva su
     FECHA (el tipo de día se detecta solo), las horas/minutos o la
     cantidad de viajes no realizados y un motivo. Se pueden registrar
     varios asientos por unidad o por rango de distancia y se detallan
     uno por uno en el PDF.
   - Además de las deducciones, cada unidad puede registrar ASIENTOS DE
     HORAS EXTRAS con fecha: se valorizan al precio por hora de la unidad
     según el tipo de día (Normal / Domingo / Feriado) y SUMAN al cobro:
     subtotal = base − deducciones + horas extras.
7. Guarda la quincena en la base de datos (con detalle por unidad y por
   asiento de deducción) y permite editar/eliminar los registros desde
   una ventana aparte.
8. Genera un PDF con nombre del cliente, cuadro explicativo del cobro,
   detalle por unidad y el detalle de los asientos de deducción.
"""
import tkinter as tk
from tkinter import ttk, messagebox, simpledialog
import customtkinter as ctk
import calendar
import os
import re
import subprocess
import webbrowser
import urllib.parse
import urllib.request
import smtplib
from email.message import EmailMessage
from email.utils import formataddr
from formato_numeros import formatear_numero
import sys
import json
import ssl
import threading
import functools
from datetime import datetime, date, timedelta

# 🚀 HERRAMIENTAS CORPORATIVAS
from conexion import conectar_db, registrar_auditoria, liberar_conexion
from app_paths import CONFIG_FILE, ruta_para_guardar
from tareas_seguras import ejecutar_en_hilo

try:
    from reportlab.pdfgen import canvas
    from reportlab.lib.pagesizes import letter
    from reportlab.lib.utils import ImageReader
    REPORTLAB_DISPONIBLE = True
except ImportError:
    REPORTLAB_DISPONIBLE = False

ctk.set_appearance_mode("Light")
ctk.set_default_color_theme("blue")

PLANES = ["Por Hora", "Por Punto o Viaje"]
# 🚚 Cantidades sugeridas para el desplegable de traslados/deducciones.
#    El campo sigue siendo editable para escribir, por ejemplo, 1.5 (viaje y medio).
CANTIDADES_TRASLADO = ["0.5", "1", "1.5", "2", "3", "4", "5", "6", "7", "8", "9", "10"]
CATEGORIAS = [
    ("normal", "Días Normales (Lun–Sáb)"),
    ("domingo", "Domingos"),
    ("feriado", "Feriados"),
    ("festivo", "Festivos comerciales"),
]
# Etiquetas cortas para los asientos de deducción (fecha → tipo de día)
ETIQUETAS_CORTAS = {"normal": "Normal", "domingo": "Domingo",
                    "feriado": "Feriado", "festivo": "Festivo"}
ETIQUETAS_CORTAS_A_CLAVE = {v: k for k, v in ETIQUETAS_CORTAS.items()}
NOMBRES_MESES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
                 "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]
DIAS_SEMANA = ["Lunes", "Martes", "Miércoles", "Jueves", "Viernes", "Sábado", "Domingo"]
CARPETA_PDF = "cobranzas_generadas"
ARCHIVO_CACHE_FERIADOS = "feriados_peru.json"


# =========================================================
# 🚀 UTILIDADES MULTIPLATAFORMA
# =========================================================
def abrir_documento(ruta, titulo="Documento"):
    """🖼️ Muestra el documento en el VISOR INTERNO del programa.

    Antes se abría con el programa externo (Acrobat, Fotos…) y la ventana
    quedaba muchas veces detrás del sistema. Ahora se ve dentro del programa.
    """
    try:
        from visor_documentos import ver_documento_ventana
        return ver_documento_ventana(ruta, titulo)
    except Exception as e_visor:
        print("Aviso - visor interno:", e_visor)
    return abrir_documento_externo(ruta)


def abrir_documento_externo(ruta):
    try:
        # Resuelve rutas guardadas en otro equipo/SO (Mac <-> Windows)
        try:
            from app_paths import resolver_ruta_archivo
            ruta = resolver_ruta_archivo(ruta) or ruta
        except Exception:
            pass
        ruta_abs = os.path.abspath(ruta)
        if sys.platform == "win32":
            os.startfile(ruta_abs)
        elif sys.platform == "darwin":
            import subprocess
            subprocess.call(["open", ruta_abs])
        else:
            import subprocess
            subprocess.call(["xdg-open", ruta_abs])
    except Exception as e:
        messagebox.showerror(
            "No se pudo abrir el PDF",
            f"No se pudo abrir el archivo.\n\nArchivo: {os.path.abspath(ruta)}\n\n"
            f"Puedes abrirlo manualmente desde esa ubicación.\nDetalle: {e}")


def _archivo_bloqueado(ruta):
    """Devuelve True si el archivo existe y está bloqueado (abierto por otro programa)."""
    try:
        if not os.path.exists(ruta):
            return False
        with open(ruta, "r+b"):
            pass
        return False
    except PermissionError:
        return True
    except Exception:
        return False


def _cargar_config_local():
    try:
        if os.path.exists(str(CONFIG_FILE)):
            with open(str(CONFIG_FILE), "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


# =========================================================
# 📤 ENVÍO DEL CÁLCULO AL CLIENTE (correo / WhatsApp)
# =========================================================
def _copiar_archivo_portapapeles(ruta):
    """Copia un archivo (el PDF) al portapapeles en Windows y macOS.

    Permite adjuntarlo en el correo o en el chat de WhatsApp con Ctrl+V
    (Cmd+V en Mac). Devuelve True si se intentó copiar.
    """
    try:
        ruta_abs = os.path.abspath(str(ruta or ""))
        if not ruta_abs or not os.path.exists(ruta_abs):
            return False
        if sys.platform == "darwin":
            ruta_esc = ruta_abs.replace("\\", "\\\\").replace('"', '\\"')
            subprocess.run(["osascript", "-e",
                            'set the clipboard to POSIX file "%s"' % ruta_esc],
                           check=False, timeout=15)
            return True
        if sys.platform == "win32":
            ruta_ps = ruta_abs.replace("'", "''")
            subprocess.run(["powershell", "-NoProfile", "-Command",
                            "Set-Clipboard -Path '%s'" % ruta_ps],
                           check=False, timeout=20,
                           creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
            return True
        return False
    except Exception as e:
        print("[cobranza] copiar al portapapeles:", e)
        return False


def _normalizar_telefono_whatsapp(telefono):
    """Deja el teléfono listo para wa.me (agrega el código de Perú si falta)."""
    digitos = re.sub(r"\D", "", str(telefono or ""))
    if not digitos:
        return ""
    if len(digitos) == 9 and digitos.startswith("9"):
        return "51" + digitos
    return digitos


def _contacto_cliente(id_cliente, ruc=""):
    """Correo, teléfono y contacto del cliente (para enviarle el cálculo)."""
    datos = {"correo": "", "telefono": "", "contacto": ""}
    conn = conectar_db(silencioso=True)
    if not conn:
        return datos
    try:
        with conn.cursor() as cursor:
            fila = None
            if id_cliente:
                cursor.execute("""
                    SELECT COALESCE(correo, ''), COALESCE(telefono, ''),
                           COALESCE(persona_contacto, '')
                    FROM clientes WHERE id=%s
                """, (id_cliente,))
                fila = cursor.fetchone()
            if not fila and ruc:
                cursor.execute("""
                    SELECT COALESCE(correo, ''), COALESCE(telefono, ''),
                           COALESCE(persona_contacto, '')
                    FROM clientes WHERE TRIM(ruc)=TRIM(%s)
                """, (str(ruc),))
                fila = cursor.fetchone()
            if fila:
                datos = {"correo": str(fila[0] or "").strip(),
                         "telefono": str(fila[1] or "").strip(),
                         "contacto": str(fila[2] or "").strip()}
    except Exception as e:
        print("[cobranza] contacto del cliente:", e)
    finally:
        liberar_conexion(conn)
    return datos


def obtener_ruta_logo():
    return str(_cargar_config_local().get("ruta_logo_cotizacion", "") or "")


def _obtener_logo_pdf():
    """Devuelve la ruta del logo para el PDF:
    primero el configurado, luego Logo.png / logo.png de la carpeta del programa."""
    ruta = obtener_ruta_logo()
    if ruta and os.path.exists(ruta):
        return ruta
    base = os.path.dirname(os.path.abspath(__file__))
    for nombre in ("Logo.png", "logo.png", "Logo_Collie_Software.png"):
        for carpeta in (base, os.getcwd()):
            ruta = os.path.join(carpeta, nombre)
            if os.path.exists(ruta):
                return ruta
    return ""


def _carpeta_pdf():
    """Carpeta donde se guardan los PDFs de cobranza.

    Usa la ruta configurada en 'Configuración del Sistema' (ruta_drive) y crea
    dentro la subcarpeta 'cobranzas_generadas'. Compatible con Windows y macOS:
    en sistemas que no sean Windows se ignoran rutas con prefijo de unidad (C:)
    y se normalizan los separadores (igual que normalizar_ruta_local de
    control_general.py). Si la ruta configurada no existe o no es válida, usa
    la carpeta local 'cobranzas_generadas' como respaldo.
    """
    try:
        from politica_almacenamiento import estado_almacenamiento
        if not estado_almacenamiento().get("autorizado"):
            # Equipo NO autorizado: no se guarda nada (ni local ni nube)
            return ""
    except Exception:
        pass
    try:
        config = _cargar_config_local()
        ruta_drive = str(config.get("ruta_drive", "") or "").strip()
        if ruta_drive:
            ruta = ruta_drive
            if sys.platform != "win32":
                if len(ruta) >= 2 and ruta[1] == ":" and ruta[0].isalpha():
                    ruta = ""  # ruta de Windows en Mac/Linux: se ignora
                else:
                    ruta = ruta.replace("\\", "/")
            ruta = os.path.expanduser(ruta)
            if ruta and os.path.isdir(ruta):
                # 1) Subcarpeta organizada
                destino = os.path.join(ruta, "cobranzas_generadas")
                try:
                    os.makedirs(destino, exist_ok=True)
                    return destino
                except Exception:
                    pass
                # 2) Directamente en la carpeta configurada (si no se pudo crear la subcarpeta)
                try:
                    prueba = os.path.join(ruta, ".cobranza_prueba_escritura")
                    with open(prueba, "w", encoding="utf-8") as f:
                        f.write("x")
                    os.remove(prueba)
                    return ruta
                except Exception:
                    pass
    except Exception:
        pass
    # Respaldo local: ruta ABSOLUTA junto al programa (no depende del directorio de trabajo).
    # En macOS (apps .app) el directorio de trabajo puede ser "/" o no escribible, por eso
    # una ruta relativa como "cobranzas_generadas" causaría Errno 2 al guardar el PDF.
    # Respaldo junto al programa: SOLO en modo monousuario (local).
    try:
        from politica_almacenamiento import permitir_respaldo_local
        if not permitir_respaldo_local():
            return ""
    except Exception:
        pass
    carpeta_local = os.path.join(os.path.dirname(os.path.abspath(__file__)), "cobranzas_generadas")
    try:
        os.makedirs(carpeta_local, exist_ok=True)
    except Exception:
        pass
    return carpeta_local


def formatear_moneda(valor):
    config = _cargar_config_local()
    simbolo = config.get("simbolo_moneda", "S/.")
    formato = config.get("formato_numero", "1,000.00")
    try:
        valor = float(valor)
    except Exception:
        valor = 0.0
    if formato == "1.000,00":
        str_val = f"{formatear_numero(valor)}".replace(",", "X").replace(".", ",").replace("X", ".")
    else:
        str_val = f"{formatear_numero(valor)}"
    return f"{simbolo} {str_val}"


def _recortar_texto(c, texto, ancho_max, fuente="Helvetica", tam=10):
    """Recorta el texto con '...' para que NUNCA se salga del ancho indicado."""
    t = str(texto if texto is not None else "")
    if c.stringWidth(t, fuente, tam) <= ancho_max:
        return t
    while t and c.stringWidth(t + "...", fuente, tam) > ancho_max:
        t = t[:-1]
    return (t + "...") if t else ""


def _fuente_ajustada(c, texto, ancho_max, fuente="Helvetica", tam_max=9.0, tam_min=6.0):
    """Devuelve (texto, tamaño) reduciendo la fuente hasta que quepa en 'ancho_max'.

    Se usa en las columnas angostas (unidad, motivo): primero se achica la
    letra (hasta 'tam_min') y solo si aún no cabe se recorta con '...'.
    """
    t = str(texto if texto is not None else "")
    tam = float(tam_max)
    while tam > tam_min and c.stringWidth(t, fuente, tam) > ancho_max:
        tam = round(tam - 0.5, 1)
    return _recortar_texto(c, t, ancho_max, fuente, tam), tam


def _envolver_texto(c, texto, ancho_max, max_lineas=2, fuente="Helvetica", tam=10):
    """Parte el texto en líneas que quepan en 'ancho_max' (máximo 'max_lineas').

    Cada línea devuelta cumple el ancho máximo, así el contenido nunca se sale
    de la hoja; si sobra texto, la última línea termina en '...'.
    """
    lineas, actual = [], ""
    for palabra in str(texto if texto is not None else "").split():
        prueba = f"{actual} {palabra}".strip()
        if actual and c.stringWidth(prueba, fuente, tam) > ancho_max:
            lineas.append(actual)
            actual = palabra
        else:
            actual = prueba
    if actual:
        lineas.append(actual)
    if len(lineas) > max_lineas:
        lineas = lineas[:max_lineas]
        cola = lineas[-1]
        while cola and c.stringWidth(cola + "...", fuente, tam) > ancho_max:
            cola = cola[:-1]
        lineas[-1] = cola + "..."
    return [_recortar_texto(c, linea, ancho_max, fuente, tam) for linea in lineas]


# =========================================================
# 🚀 NOMBRE DE LA UNIDAD: PLACA — MARCA — CHOFER
# =========================================================
def choferes_por_placa_detalle():
    """{PLACA: {"nombres", "estado", "id"}} según la asignación del módulo de Choferes.

    En Choferes el móvil se guarda como "PLACA | MARCA MODELO"; aquí solo se
    necesita la placa para saber quién maneja cada unidad.

    Si una misma placa figura en varios choferes (el anterior quedó con el móvil
    y al nuevo se le asignó la misma unidad), gana el chofer ACTIVO más reciente:
    así el cálculo de cobranza muestra al conductor vigente y no al que fue dado
    de baja.
    """
    prioridad = {"activo": 0, "suspendido": 1, "inactivo": 2}
    mapa = {}
    conn = conectar_db(silencioso=True)
    if not conn:
        return mapa
    try:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT COALESCE(id, 0), COALESCE(movil_asignado, ''),
                   COALESCE(nombres, ''), COALESCE(estado, 'Activo')
            FROM choferes
            WHERE COALESCE(movil_asignado, '') <> ''
        """)
        for id_chofer, asignado, nombres, estado in cursor.fetchall():
            asignado = str(asignado or "").strip()
            if not asignado or asignado.lower().startswith("ninguno"):
                continue          # "Ninguno / Sin Asignar"
            placa = asignado.split("|")[0].strip().upper()
            nombres = str(nombres or "").strip()
            if not placa or not nombres:
                continue
            estado = str(estado or "").strip() or "Activo"
            peso = prioridad.get(estado.lower(), 1)
            previo = mapa.get(placa)
            if (previo is None or peso < previo["peso"]
                    or (peso == previo["peso"] and int(id_chofer or 0) >= previo["id"])):
                mapa[placa] = {"nombres": nombres, "estado": estado,
                               "id": int(id_chofer or 0), "peso": peso}
        cursor.close()
    except Exception as e:
        print("[Choferes por placa]", e)
    finally:
        liberar_conexion(conn)
    return mapa


def choferes_por_placa():
    """{PLACA: NOMBRE DEL CHOFER} vigente (prefiere al chofer ACTIVO de la placa)."""
    return {placa: datos["nombres"]
            for placa, datos in choferes_por_placa_detalle().items()}


def etiqueta_unidad(placa, marca, chofer=""):
    """Nombre de la unidad: PLACA — MARCA — CHOFER (sin modelo, año ni color)."""
    partes = [str(placa or "").strip().upper(), str(marca or "").strip()]
    partes = [p for p in partes if p]
    base = " — ".join(partes) if partes else "Unidad"
    chofer = str(chofer or "").strip()
    return f"{base} — {chofer}" if chofer else f"{base} — (sin chofer)"


def refrescar_etiquetas_unidades(unidades):
    """Reescribe el nombre de las unidades con el chofer vigente de cada placa.

    Usa ``id_vehiculo`` cuando existe. Para registros antiguos, donde
    ``clientes_unidades.id_vehiculo`` quedó NULL, deduce la placa del texto
    «PLACA — MARCA — CHOFER» y busca el vehículo por placa. Así un chofer
    recién asignado en el módulo de Choferes aparece aunque la unidad se haya
    guardado antes con el chofer anterior.
    """
    unidades = list(unidades or [])
    if not unidades:
        return

    ids = []
    placas = set()
    for u in unidades:
        try:
            idv = u.get("id_vehiculo")
            if idv:
                ids.append(int(idv))
            else:
                m = re.match(r"^\s*([A-Z0-9][A-Z0-9\-]{2,11})\s*[—–-]",
                             str(u.get("unidad") or ""), re.IGNORECASE)
                if m:
                    placas.add(m.group(1).strip().upper())
        except Exception:
            continue

    if not ids and not placas:
        return

    conn = conectar_db(silencioso=True)
    if not conn:
        return
    datos_por_id = {}
    datos_por_placa = {}
    try:
        cursor = conn.cursor()
        cursor.execute("""
            SELECT id, COALESCE(placa, ''), COALESCE(marca, '')
            FROM flota_vehiculos
            WHERE id = ANY(%s) OR UPPER(placa) = ANY(%s)
        """, (ids or [0], list(placas) or [""]))
        for idv, placa, marca in cursor.fetchall():
            datos_por_id[int(idv)] = (int(idv), str(placa or ""), str(marca or ""))
            if placa:
                datos_por_placa[str(placa).strip().upper()] = (
                    int(idv), str(placa or ""), str(marca or ""))
        cursor.close()
    except Exception as e:
        print("[Etiquetas de unidades]", e)
    finally:
        liberar_conexion(conn)
    if not datos_por_id and not datos_por_placa:
        return

    choferes = choferes_por_placa_detalle()
    for u in unidades:
        info = None
        try:
            if u.get("id_vehiculo"):
                info = datos_por_id.get(int(u.get("id_vehiculo")))
            if info is None:
                m = re.match(r"^\s*([A-Z0-9][A-Z0-9\-]{2,11})\s*[—–-]",
                             str(u.get("unidad") or ""), re.IGNORECASE)
                if m:
                    info = datos_por_placa.get(m.group(1).strip().upper())
        except Exception:
            info = None
        if not info:
            continue
        idv, placa, marca = info
        datos_chofer = choferes.get(placa.strip().upper()) or {}
        u["id_vehiculo"] = idv
        u["_placa"] = placa
        u["_chofer"] = str(datos_chofer.get("nombres") or "")
        u["_chofer_estado"] = str(datos_chofer.get("estado") or "")
        u["unidad"] = etiqueta_unidad(placa, marca, u["_chofer"])


def unidades_sin_chofer_activo(unidades):
    """Unidades cuyo conductor NO está activo (sin chofer, de baja o suspendido).

    Devuelve [{"unidad", "placa", "chofer", "estado"}] usando los datos que dejó
    refrescar_etiquetas_unidades(). Las unidades sin vehículo de la flota se
    omiten porque no se puede saber a qué placa pertenecen.
    """
    avisos = []
    for u in (unidades or []):
        if not u.get("id_vehiculo") or not u.get("_placa"):
            continue
        estado = str(u.get("_chofer_estado") or "").strip()
        chofer = str(u.get("_chofer") or "").strip()
        if chofer and estado.lower() == "activo":
            continue
        avisos.append({"unidad": str(u.get("unidad") or "").strip(),
                       "placa": str(u.get("_placa") or "").strip(),
                       "chofer": chofer,
                       "estado": estado or "sin chofer"})
    return avisos


def texto_aviso_choferes(unidades):
    """Mensaje corto con las unidades que no tienen chofer activo (o '')."""
    avisos = unidades_sin_chofer_activo(unidades)
    if not avisos:
        return ""
    partes = []
    for a in avisos:
        placa = a["placa"] or a["unidad"].split(" — ")[0]
        if a["chofer"]:
            partes.append("%s (%s — %s)" % (placa, a["chofer"], a["estado"]))
        else:
            partes.append("%s (sin chofer)" % placa)
    return ("⚠ %d unidad(es) sin chofer activo: %s. Asígnales un chofer activo en el "
            "módulo de Choferes; el nombre se actualizará solo aquí."
            % (len(avisos), "; ".join(partes)))


def _ruta_cache_feriados():
    return os.path.join(os.path.dirname(os.path.abspath(__file__)), ARCHIVO_CACHE_FERIADOS)


def _leer_cache_feriados():
    try:
        with open(_ruta_cache_feriados(), "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


def _guardar_cache_feriados(anio, feriados):
    try:
        data = _leer_cache_feriados()
        data[str(anio)] = {d.isoformat(): n for d, n in feriados.items()}
        with open(_ruta_cache_feriados(), "w", encoding="utf-8") as f:
            json.dump(data, f, ensure_ascii=False, indent=1)
    except Exception:
        pass


# =========================================================
# 🚀 MOTOR DE FERIADOS DE PERÚ (Internet + Lista Local + Caché)
# =========================================================
def _easter(year):
    """Algoritmo de Computus (Meeus) para calcular el Domingo de Pascua."""
    a = year % 19
    b = year // 100
    c = year % 100
    d = b // 4
    e = b % 4
    f = (b + 8) // 25
    g = (b - f + 1) // 3
    h = (19 * a + b - d - g + 15) % 30
    i = c // 4
    k = c % 4
    l = (32 + 2 * e + 2 * i - h - k) % 7
    m = (a + 11 * h + 22 * l) // 451
    month = (h + l - 7 * m + 114) // 31
    day = ((h + l - 7 * m + 114) % 31) + 1
    return date(year, month, day)


def feriados_fijos_peru(anio):
    """Feriados oficiales de Perú (Ley 31822) + Semana Santa móvil."""
    e = _easter(anio)
    return {
        date(anio, 1, 1): "Año Nuevo",
        e - timedelta(days=3): "Jueves Santo",
        e - timedelta(days=2): "Viernes Santo",
        date(anio, 5, 1): "Día del Trabajo",
        date(anio, 6, 29): "San Pedro y San Pablo",
        date(anio, 7, 28): "Fiestas Patrias",
        date(anio, 7, 29): "Fiestas Patrias",
        date(anio, 8, 30): "Santa Rosa de Lima",
        date(anio, 10, 8): "Combate de Angamos",
        date(anio, 11, 1): "Todos los Santos",
        date(anio, 12, 8): "Inmaculada Concepción",
        date(anio, 12, 25): "Navidad",
    }


def _parsear_fecha_feriado(valor):
    for fmt in ("%Y-%m-%d", "%d/%m/%Y", "%Y%m%d"):
        try:
            return datetime.strptime(str(valor).strip(), fmt).date()
        except Exception:
            continue
    return None


def _descargar_feriados_internet(anio):
    """Intenta descargar los feriados de Perú desde internet (sin API key)."""
    resultados = {}

    # 1) Nager.Date API (v3 con respaldo v2) — datos públicos sin clave
    for url in (
        f"https://date.nager.at/api/v3/PublicHolidays/{anio}/PE",
        f"https://date.nager.at/api/v2/PublicHolidays/{anio}/PE",
    ):
        try:
            ctx = ssl.create_default_context()
            ctx.check_hostname = False
            ctx.verify_mode = ssl.CERT_NONE
            req = urllib.request.Request(url, headers={"User-Agent": "Mozilla/5.0 (ControlFlota)"})
            with urllib.request.urlopen(req, context=ctx, timeout=12) as resp:
                datos = json.loads(resp.read().decode("utf-8", "replace"))
            for h in datos:
                dt = _parsear_fecha_feriado(h.get("date") or h.get("fecha"))
                if dt and dt.year == anio:
                    resultados[dt] = str(h.get("localName") or h.get("name") or "Feriado")
            if resultados:
                return resultados
        except Exception:
            continue

    # 2) Google Calendar ICS de feriados de Perú (respaldo)
    try:
        url_ics = ("https://calendar.google.com/calendar/ical/"
                   "en.peruvian%23holiday%40group.v.calendar.google.com/public/basic.ics")
        ctx = ssl.create_default_context()
        ctx.check_hostname = False
        ctx.verify_mode = ssl.CERT_NONE
        req = urllib.request.Request(url_ics, headers={"User-Agent": "Mozilla/5.0 (ControlFlota)"})
        with urllib.request.urlopen(req, context=ctx, timeout=12) as resp:
            texto = resp.read().decode("utf-8", "replace")

        lineas = texto.splitlines()
        bloque = None
        for linea in lineas:
            if linea.startswith("BEGIN:VEVENT"):
                bloque = []
            elif linea.startswith("END:VEVENT"):
                if bloque:
                    _procesar_vevent(bloque, resultados, anio)
                bloque = None
            elif bloque is not None:
                bloque.append(linea)
    except Exception:
        pass

    return resultados


def _procesar_vevent(bloque, resultados, anio):
    campos = {}
    prev = ""
    for lin in bloque:
        if lin.startswith(" ") and prev:
            campos[prev] += lin.strip()
            continue
        if ":" in lin:
            clave, _, valor = lin.partition(":")
            campos[clave] = valor
            prev = clave
    fecha_raw = (campos.get("DTSTART") or "").replace("DTSTART", "").strip()
    fecha_raw = fecha_raw.replace("VALUE=DATE:", "").replace(":", "").strip()
    dt = _parsear_fecha_feriado(fecha_raw)
    if dt and dt.year == anio:
        resultados[dt] = str(campos.get("SUMMARY") or "Feriado")


def feriados_locales(anio):
    """Feriados locales (caché local si existe; si no, lista fija de Perú)."""
    cache = _leer_cache_feriados().get(str(anio))
    if cache:
        try:
            return {datetime.strptime(k, "%Y-%m-%d").date(): v for k, v in cache.items()}
        except Exception:
            pass
    return feriados_fijos_peru(anio)


# =========================================================
# 🚀 CLASIFICACIÓN DE DÍAS DE LA QUINCENA
# =========================================================
def _n_esimo_domingo(anio, mes, n):
    """Fecha del n-ésimo domingo del mes (n=1 primero, n=2 segundo...)."""
    primero = date(anio, mes, 1)
    adelanto = (6 - primero.weekday()) % 7
    return primero + timedelta(days=adelanto + 7 * (n - 1))


def festivos_comerciales(anio):
    """Festivos comerciales de Perú que se cobran con la tarifa «P. Festivo».

    Se pueden marcar/desmarcar a mano en la tabla de días. Por defecto:
      · Día de la Madre (segundo domingo de mayo)
      · Día del Padre (tercer domingo de junio)
      · 24 de diciembre (Nochebuena)
      · 31 de diciembre (Fin de Año)
    """
    return {
        _n_esimo_domingo(anio, 5, 2): "Día de la Madre",
        _n_esimo_domingo(anio, 6, 3): "Día del Padre",
        date(anio, 12, 24): "Nochebuena",
        date(anio, 12, 31): "Fin de Año",
    }


def clasificar_dia(fecha, feriados=None, festivos=None):
    """Clasifica el día: festivo comercial, domingo, feriado o normal.

    El feriado oficial SE MUESTRA pero NO se cobra el día: solo suman las
    «horas extras feriado». El festivo comercial sí se cobra y usa P. Festivo.
    """
    if festivos and fecha in festivos:
        return "festivo"
    if fecha.weekday() == 6:  # Domingo
        return "domingo"
    if feriados and fecha in feriados:
        return "feriado"
    return "normal"  # Lunes a sábado


def dias_de_quincena(anio, mes, quincena, feriados, festivos=None):
    """Devuelve la lista de días [fecha, categoria, nombre] de la quincena."""
    dias = []
    ultimo = calendar.monthrange(anio, mes)[1]
    inicio, fin = (1, 15) if quincena == 1 else (16, ultimo)
    for d in range(inicio, fin + 1):
        f = date(anio, mes, d)
        cat = clasificar_dia(f, feriados, festivos)
        if cat == "festivo":
            nombre = festivos.get(f, "") if festivos else ""
        elif cat == "feriado":
            nombre = feriados.get(f, "") if feriados else ""
        else:
            nombre = ""
        dias.append({"fecha": f, "categoria": cat, "feriado_nombre": nombre})
    return dias


def _num_o_vacio(valor, decimales=True):
    """Devuelve el número formateado, o vacío si es cero (para el PDF)."""
    try:
        numero = float(valor or 0)
    except Exception:
        return ""
    if abs(numero) < 0.005:
        return ""
    if decimales:
        from formato_numeros import formatear_numero as _formato_config
        return _formato_config(numero)
    return "%g" % numero


def _es_nombre_de_zona(texto):
    """True si el texto es el nombre de una ZONA (no una etiqueta «0 - 5 km»)."""
    t = str(texto or "").strip()
    if not t or t == "—":
        return False
    return not re.match(r"^\d+(?:[.,]\d+)?\s*-\s*\d+(?:[.,]\d+)?\s*km$", t, re.I)


def _etiqueta_rango(rg):
    """Nombre visible de una ZONA o de un rango de distancia.

    Nunca devuelve «0 - 0 km»: si no hay nombre ni distancias, devuelve «—».
    Acepta claves nombre/distancia_desde/distancia_hasta o desde/hasta.
    """
    if isinstance(rg, dict):
        nombre = str(rg.get("nombre") or "").strip()
        if nombre:
            return nombre
        desde = rg.get("distancia_desde", rg.get("desde", 0))
        hasta = rg.get("distancia_hasta", rg.get("hasta", 0))
    else:
        desde, hasta = rg, 0
    try:
        d, h = float(desde or 0), float(hasta or 0)
    except Exception:
        return "—"
    if d == 0 and h == 0:
        return "—"
    return "%g - %g km" % (d, h)


def dias_de_mes(anio, mes, feriados, festivos=None):
    """Todos los días del MES (plan Por Punto o Viaje), con festivos comerciales."""
    dias = []
    ultimo = calendar.monthrange(anio, mes)[1]
    for d in range(1, ultimo + 1):
        f = date(anio, mes, d)
        cat = clasificar_dia(f, feriados, festivos)
        if cat == "festivo":
            nombre = festivos.get(f, "") if festivos else ""
        elif cat == "feriado":
            nombre = feriados.get(f, "") if feriados else ""
        else:
            nombre = ""
        dias.append({"fecha": f, "categoria": cat, "feriado_nombre": nombre})
    return dias


def conteos_quincena(dias):
    c = {"normal": 0, "domingo": 0, "feriado": 0, "festivo": 0}
    for d in dias:
        c[d["categoria"]] = c.get(d["categoria"], 0) + 1
    return c


# =========================================================
# 🚀 ASIENTOS DE DEDUCCIÓN (una línea con fecha y motivo)
# =========================================================
def nuevo_asiento_deduccion(fecha=None, categoria="normal", horas=0.0, minutos=0.0,
                            cantidad=0.0, motivo="", desde=None, hasta=None, precio=0.0,
                            zona=""):
    """Crea un asiento de deducción: una línea con fecha, concepto y valor.

    - Plan Por Hora: 'horas' + 'minutos' de servicio no prestado.
    - Plan Por Punto o Viaje: 'cantidad' de viajes/puntos no realizados.
    """
    cat = categoria if categoria in dict(CATEGORIAS) else "normal"
    return {
        "fecha": fecha if isinstance(fecha, date) else None,
        "categoria": cat,
        "horas": float(horas or 0.0),
        "minutos": float(minutos or 0.0),
        "cantidad": float(cantidad or 0.0),
        "motivo": str(motivo or ""),
        "desde": desde,
        "hasta": hasta,
        "precio": float(precio or 0.0),
        "zona": str(zona or ""),
    }


def horas_de_asiento(asiento):
    """Horas totales de un asiento de deducción (horas + minutos ÷ 60)."""
    try:
        return float(asiento.get("horas") or 0.0) + float(asiento.get("minutos") or 0.0) / 60.0
    except Exception:
        return 0.0


def redondear_moneda(valor):
    """Redondea un importe a 2 decimales (medio hacia arriba).

    Se usa en TODO el cálculo de cobranza para que las líneas del PDF, los
    totales mostrados en el sistema y los importes guardados en la base sean
    exactamente los mismos (sin diferencias de céntimos por redondeo).
    """
    try:
        from decimal import Decimal, ROUND_HALF_UP
        return float(Decimal(str(float(valor or 0))).quantize(
            Decimal("0.01"), rounding=ROUND_HALF_UP))
    except Exception:
        try:
            return round(float(valor or 0), 2)
        except Exception:
            return 0.0


def monto_asiento_por_hora(horas, minutos, precio):
    """(horas + minutos/60) × precio, redondeado a céntimos UNA sola vez.

    El cálculo con Decimal evita que 27 min × S/ 25,50 salga 11,47 en una
    pantalla y 11,48 en el PDF (mismo importe, mismo redondeo).
    """
    try:
        from decimal import Decimal, ROUND_HALF_UP
        h = Decimal(str(float(horas or 0))) + Decimal(str(float(minutos or 0))) / Decimal(60)
        m = h * Decimal(str(float(precio or 0)))
        return float(m.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    except Exception:
        return redondear_moneda((float(horas or 0) + float(minutos or 0) / 60.0)
                                * float(precio or 0))


def monto_base_por_hora(cantidad, precio, horas_dia):
    """Base de una categoría en el plan Por Hora: días × precio × horas/día."""
    try:
        from decimal import Decimal, ROUND_HALF_UP
        v = (Decimal(str(float(cantidad or 0)))
             * Decimal(str(float(precio or 0)))
             * Decimal(str(float(horas_dia or 0))))
        return float(v.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))
    except Exception:
        return redondear_moneda(float(cantidad or 0) * float(precio or 0) * float(horas_dia or 0))


def asiento_es_feriado(app, asiento):
    """True si el asiento es de feriado (su importe ya está dentro de la base).

    Mismo criterio que usa el cálculo: «Tipo de día = Feriado» o una fecha
    marcada como feriado en la quincena. Esas horas NO se suman como extras.
    """
    try:
        if str((asiento or {}).get("categoria") or "normal") == "feriado":
            return True
        fecha = (asiento or {}).get("fecha")
        if fecha is None or app is None:
            return False
        if hasattr(app, "categoria_de_fecha"):
            return app.categoria_de_fecha(fecha) == "feriado"
        if hasattr(app, "_categoria_para_fecha"):
            return app._categoria_para_fecha(fecha) == "feriado"
    except Exception:
        return False
    return False


def formato_horas_minutos(horas, etiqueta_cero="0 min"):
    """Horas decimales → texto legible en horas y minutos.

    En el PDF no se muestran horas con decimales largos (0.166667): se
    redondea al minuto y se escribe '10 min', '1 h 30 min' o '12 h'.
    """
    try:
        total = float(horas or 0.0)
    except Exception:
        total = 0.0
    negativo = total < 0
    total = abs(total)
    horas_enteras = int(total)
    minutos = int(round((total - horas_enteras) * 60))
    if not horas_enteras and not minutos:
        return etiqueta_cero
    if minutos >= 60:
        horas_enteras += 1
        minutos -= 60
    partes = []
    if horas_enteras:
        partes.append(f"{horas_enteras} h")
    if minutos or not horas_enteras:
        partes.append(f"{minutos} min")
    texto = " ".join(partes) or etiqueta_cero
    return f"-{texto}" if negativo else texto


def _nombre_zona_pdf(zona, desde, hasta):
    """Nombre que se imprime en el PDF: la ZONA; si no hay, la distancia; si no, un guion."""
    nombre = str(zona or "").strip()
    if nombre:
        return nombre
    try:
        d, h = float(desde or 0), float(hasta or 0)
    except Exception:
        return "—"
    if d == 0 and h == 0:
        return "—"
    return "%s - %s km" % (numero_2_decimales(d), numero_2_decimales(h))


def numero_2_decimales(valor):
    """Número redondeado a 2 decimales, sin ceros sobrantes ('2', '1.5', '1.25')."""
    try:
        v = round(float(valor or 0.0), 2)
    except Exception:
        v = 0.0
    texto = f"{v:.2f}".rstrip("0").rstrip(".")
    return texto or "0"


def clave_orden_fecha(valor):
    """Clave para ordenar asientos por FECHA de menor a mayor.

    Los asientos sin fecha (o con una fecha inválida) se van al final.
    Se usa tanto en el PDF como en las tablas del módulo.
    """
    if isinstance(valor, datetime):
        valor = valor.date()
    if not isinstance(valor, date):
        return (1, date.max)
    return (0, valor)


def fecha_para_pdf(valor):
    """Fecha del asiento como 'dd/mm/aaaa' (acepta date/datetime o texto)."""
    try:
        return valor.strftime("%d/%m/%Y")
    except Exception:
        pass
    texto = str(valor if valor is not None else "").strip()
    return texto or "—"


def ded_agrupada_desde_asientos(asientos):
    """Agrupa los asientos por categoría → {categoría: [horas, minutos]}.

    Es el formato que usa el motor de cálculo (y las columnas ded_*_h de la
    base de datos), así los asientos con fecha siguen alimentando el mismo
    cálculo de siempre.
    """
    res = {clave: [0.0, 0.0] for clave, _ in CATEGORIAS}
    for a in asientos or []:
        cat = a.get("categoria") if a.get("categoria") in res else "normal"
        res[cat][0] += float(a.get("horas") or 0.0)
        res[cat][1] += float(a.get("minutos") or 0.0)
    # Los minutos que completan una hora pasan al contador de horas
    for cat, (h, m) in list(res.items()):
        if m >= 60:
            res[cat] = [h + float(int(m // 60)), m % 60]
    return res


def etiqueta_fecha_hora(fecha):
    """'dd/mm/aaaa' del asiento ('—' si el asiento no tiene fecha)."""
    try:
        return fecha.strftime("%d/%m/%Y")
    except Exception:
        return "—"


# =========================================================
# 🚀 LETRERO CENTRADO: "CALCULANDO / LEYENDO BASE DE DATOS"
# =========================================================
_LETRERO_PROFUNDIDAD = 0


class LetreroCarga:
    """Aviso centrado en la pantalla mientras el sistema trabaja.

    Uso:
        let = LetreroCarga(self.parent, "Leyendo base de datos…")
        try:
            ...trabajo pesado...
        finally:
            let.cerrar()

    También se puede usar el decorador @con_letrero("mensaje") sobre un método.
    """

    def __init__(self, widget, mensaje="Procesando…", detalle=""):
        global _LETRERO_PROFUNDIDAD
        self._raiz = None
        self._frame = None
        self._barra = None
        self._lbl = None
        self._activo = False
        # Si ya hay un letrero visible (llamada anidada) no se duplica
        self._contado = True
        self._anidado = _LETRERO_PROFUNDIDAD > 0
        _LETRERO_PROFUNDIDAD += 1
        if self._anidado:
            return
        try:
            self._raiz = widget.winfo_toplevel()
        except Exception:
            try:
                self._raiz = widget
            except Exception:
                self._raiz = None
        if self._raiz is None:
            return
        try:
            fam = "Helvetica" if sys.platform == "darwin" else "Arial"
            self._frame = ctk.CTkFrame(self._raiz, corner_radius=14, border_width=2,
                                       border_color="#1f538d", fg_color="#ffffff")
            ctk.CTkLabel(self._frame, text="⏳", font=(fam, 26)).pack(pady=(16, 0))
            self._lbl = ctk.CTkLabel(self._frame, text=mensaje, font=(fam, 14, "bold"),
                                     text_color="#1f538d", wraplength=320, justify="center")
            self._lbl.pack(padx=34, pady=(4, 2))
            if detalle:
                ctk.CTkLabel(self._frame, text=detalle, font=(fam, 10),
                             text_color="#7f8c8d", wraplength=320,
                             justify="center").pack(padx=34, pady=(0, 4))
            self._barra = ctk.CTkProgressBar(self._frame, mode="indeterminate", width=250,
                                             height=8, progress_color="#1f538d")
            self._barra.pack(padx=34, pady=(6, 16))
            self._barra.start()
            self._frame.place(relx=0.5, rely=0.5, anchor="center")
            self._frame.lift()
            self._activo = True
            self._pintar()
        except Exception:
            self._activo = False

    def _pintar(self):
        """Fuerza el dibujado inmediato (para que se vea antes del trabajo pesado)."""
        try:
            self._raiz.update_idletasks()
        except Exception:
            pass

    def cambiar(self, mensaje, detalle=None):
        """Cambia el texto del letrero mientras sigue visible."""
        try:
            self._lbl.configure(text=mensaje)
            self._pintar()
        except Exception:
            pass

    def cerrar(self):
        """Quita el letrero de la pantalla."""
        global _LETRERO_PROFUNDIDAD
        if getattr(self, "_contado", False):
            self._contado = False
            if _LETRERO_PROFUNDIDAD > 0:
                _LETRERO_PROFUNDIDAD -= 1
        if not self._activo:
            return
        try:
            if self._barra is not None:
                self._barra.stop()
        except Exception:
            pass
        try:
            if self._frame is not None:
                self._frame.destroy()
        except Exception:
            pass
        self._activo = False
        try:
            self._raiz.update_idletasks()
        except Exception:
            pass


def _padre_para_letrero(objeto):
    """Ventana donde colocar el letrero: la propia si es una ventana/diálogo,
    o la ventana principal del módulo si el objeto es la clase de la app."""
    try:
        if hasattr(objeto, "winfo_toplevel") and objeto.winfo_exists():
            return objeto
    except Exception:
        pass
    try:
        padre = getattr(objeto, "parent", None)
        if padre is not None:
            return padre
    except Exception:
        pass
    try:
        app = getattr(objeto, "app", None)
        if app is not None:
            return getattr(app, "parent", None)
    except Exception:
        pass
    return None


def con_letrero(mensaje, detalle=""):
    """Decorador: muestra el letrero centrado mientras el método trabaja."""
    def decorador(func):
        @functools.wraps(func)
        def envoltura(self, *args, **kwargs):
            let = None
            try:
                padre = _padre_para_letrero(self)
                if padre is not None:
                    let = LetreroCarga(padre, mensaje, detalle)
            except Exception:
                let = None
            try:
                return func(self, *args, **kwargs)
            finally:
                if let is not None:
                    try:
                        let.cerrar()
                    except Exception:
                        pass
        return envoltura
    return decorador


# =========================================================
# 🚀 CLASE PRINCIPAL: CÁLCULO DE COBRANZA
# =========================================================
class CalculoCobranzaApp:
    def __init__(self, parent):
        self.parent = parent
        self.usuario_activo = "Desconocido"

        self.cliente_id = None
        self.cliente_nombre = ""
        self.cliente_ruc = ""
        self.cliente_comercial = ""
        self.cliente_contacto = ""
        self.cliente_telefono = ""
        self.cliente_direccion = ""
        self.plan_cobro = "Por Hora"

        self.dias = []          # lista de dicts de la quincena cargada
        # ⏱️ Horas trabajadas en cada feriado, POR VEHÍCULO:
        #   {"2026-10-08": {"ABC-123": 6, "XYZ-789": 4}}
        # También se acepta el formato simple {"2026-10-08": 6} (aplica a todos).
        # Si un feriado (o un vehículo) no está aquí, se usan las "Horas/Día".
        self.horas_feriado = {}
        self.feriados = {}      # {date: nombre}
        self.festivos = {}      # {date: nombre} festivos comerciales
        self.unidades = []      # unidades asignadas del cliente
        self.viajes_registrados = []  # viajes agregados con el registro rápido
        self.deducciones_registradas = []  # asientos de deducción (fecha + motivo) del plan por viajes
        self.registro_editando = None   # id de cobranza_quincenas en edición
        self._buscando_feriados = False

        # 🚀 ESQUEMA EN SEGUNDO PLANO (DAEMON)
        threading.Thread(target=self._inicializar_db, daemon=True).start()

        self.crear_interfaz()
        self.cargar_clientes()

    # ---------- BASE DE DATOS ----------
    def _inicializar_db(self):
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            cursor = conn.cursor()
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS cobranza_quincenas (
                    id SERIAL PRIMARY KEY,
                    id_cliente INTEGER NOT NULL,
                    cliente_nombre VARCHAR(255),
                    cliente_ruc VARCHAR(11),
                    anio INTEGER NOT NULL,
                    mes INTEGER NOT NULL,
                    quincena INTEGER NOT NULL,
                    plan_cobro VARCHAR(30) DEFAULT 'Por Hora',
                    precio_normal NUMERIC(12,2) DEFAULT 0,
                    precio_domingo NUMERIC(12,2) DEFAULT 0,
                    precio_feriado NUMERIC(12,2) DEFAULT 0,
                    cant_lunvie INTEGER DEFAULT 0,
                    cant_sabado INTEGER DEFAULT 0,
                    cant_domingo INTEGER DEFAULT 0,
                    cant_feriado INTEGER DEFAULT 0,
                    ded_normal_h NUMERIC(12,3) DEFAULT 0,
                    ded_sabado_h NUMERIC(12,3) DEFAULT 0,
                    ded_domingo_h NUMERIC(12,3) DEFAULT 0,
                    ded_feriado_h NUMERIC(12,3) DEFAULT 0,
                    monto_lunvie NUMERIC(12,2) DEFAULT 0,
                    monto_sabado NUMERIC(12,2) DEFAULT 0,
                    monto_domingo NUMERIC(12,2) DEFAULT 0,
                    monto_feriado NUMERIC(12,2) DEFAULT 0,
                    monto_base NUMERIC(12,2) DEFAULT 0,
                    monto_deducciones NUMERIC(12,2) DEFAULT 0,
                    total NUMERIC(12,2) DEFAULT 0,
                    notas TEXT,
                    pdf_ruta TEXT,
                    fecha_registro VARCHAR(30),
                    facturado BOOLEAN DEFAULT FALSE,
                    factura_referencia VARCHAR(100) DEFAULT ''
                )
            ''')
            cursor.execute("ALTER TABLE cobranza_quincenas ADD COLUMN IF NOT EXISTS facturado BOOLEAN DEFAULT FALSE")
            cursor.execute("ALTER TABLE cobranza_quincenas ADD COLUMN IF NOT EXISTS factura_referencia VARCHAR(100) DEFAULT ''")
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS cobranza_detalle_dias (
                    id SERIAL PRIMARY KEY,
                    id_cobranza INTEGER NOT NULL,
                    fecha VARCHAR(10),
                    categoria VARCHAR(20),
                    feriado_nombre VARCHAR(120) DEFAULT ''
                )
            ''')
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS clientes_unidades (
                    id SERIAL PRIMARY KEY,
                    id_cliente INTEGER NOT NULL,
                    id_vehiculo INTEGER,
                    unidad VARCHAR(120),
                    precio_normal NUMERIC(12,2) DEFAULT 0,
                    precio_domingo NUMERIC(12,2) DEFAULT 0,
                    precio_feriado NUMERIC(12,2) DEFAULT 0,
                    horas_dia NUMERIC(10,2) DEFAULT 8.00,
                    activo BOOLEAN DEFAULT TRUE
                )
            ''')
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS cobranza_quincena_unidades (
                    id SERIAL PRIMARY KEY,
                    id_cobranza INTEGER NOT NULL,
                    unidad VARCHAR(120),
                    precio_normal NUMERIC(12,2) DEFAULT 0,
                    precio_domingo NUMERIC(12,2) DEFAULT 0,
                    precio_feriado NUMERIC(12,2) DEFAULT 0,
                    horas_dia NUMERIC(10,2) DEFAULT 0,
                    cant_normal INTEGER DEFAULT 0,
                    cant_domingo INTEGER DEFAULT 0,
                    cant_feriado INTEGER DEFAULT 0,
                    ded_normal_h NUMERIC(12,3) DEFAULT 0,
                    ded_domingo_h NUMERIC(12,3) DEFAULT 0,
                    ded_feriado_h NUMERIC(12,3) DEFAULT 0,
                    monto_normal NUMERIC(12,2) DEFAULT 0,
                    monto_domingo NUMERIC(12,2) DEFAULT 0,
                    monto_feriado NUMERIC(12,2) DEFAULT 0,
                    monto_deducciones NUMERIC(12,2) DEFAULT 0,
                    subtotal NUMERIC(12,2) DEFAULT 0
                )
            ''')
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS precios_viaje_distancia (
                    id SERIAL PRIMARY KEY,
                    id_cliente INTEGER NOT NULL,
                    distancia_desde NUMERIC(10,2) NOT NULL,
                    distancia_hasta NUMERIC(10,2) NOT NULL,
                    precio_normal NUMERIC(12,2) DEFAULT 0,
                    precio_domingo NUMERIC(12,2) DEFAULT 0,
                    precio_feriado NUMERIC(12,2) DEFAULT 0
                )
            ''')
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS precios_viaje_zona (
                    id SERIAL PRIMARY KEY,
                    id_cliente INTEGER NOT NULL,
                    nombre VARCHAR(80) NOT NULL,
                    precio_normal NUMERIC(12,2) DEFAULT 0,
                    precio_domingo NUMERIC(12,2) DEFAULT 0,
                    precio_feriado NUMERIC(12,2) DEFAULT 0
                )
            ''')
            # 🎉 Precio y contadores para los festivos comerciales (Día de la Madre,
            #    Día del Padre, 24 y 31 de diciembre). Se agregan sin borrar datos.
            for _tabla, _col, _tipo in (
                ("cobranza_quincenas", "precio_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("cobranza_quincenas", "cant_festivo", "INTEGER DEFAULT 0"),
                ("cobranza_quincenas", "ded_festivo_h", "NUMERIC(12,3) DEFAULT 0"),
                ("cobranza_quincenas", "monto_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("clientes_unidades", "precio_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("cobranza_quincena_unidades", "precio_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("cobranza_quincena_unidades", "cant_festivo", "INTEGER DEFAULT 0"),
                ("cobranza_quincena_unidades", "ded_festivo_h", "NUMERIC(12,3) DEFAULT 0"),
                ("cobranza_quincena_unidades", "monto_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("precios_viaje_distancia", "precio_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("precios_viaje_zona", "precio_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("cobranza_quincena_viajes", "precio_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("cobranza_quincena_viajes", "viajes_festivo", "NUMERIC(12,2) DEFAULT 0"),
                ("cobranza_quincena_viajes", "ded_festivo", "NUMERIC(12,2) DEFAULT 0"),
            ):
                try:
                    cursor.execute("ALTER TABLE %s ADD COLUMN IF NOT EXISTS %s %s"
                                   % (_tabla, _col, _tipo))
                except Exception as e_col:
                    print("[Schema Festivo]", _tabla, _col, e_col)
                    try:
                        conn.rollback()
                    except Exception:
                        pass

            cursor.execute('''
                CREATE TABLE IF NOT EXISTS cobranza_quincena_viajes (
                    id SERIAL PRIMARY KEY,
                    id_cobranza INTEGER NOT NULL,
                    distancia_desde NUMERIC(10,2) DEFAULT 0,
                    distancia_hasta NUMERIC(10,2) DEFAULT 0,
                    precio_normal NUMERIC(12,2) DEFAULT 0,
                    precio_domingo NUMERIC(12,2) DEFAULT 0,
                    precio_feriado NUMERIC(12,2) DEFAULT 0,
                    viajes_normal INTEGER DEFAULT 0,
                    viajes_domingo INTEGER DEFAULT 0,
                    viajes_feriado INTEGER DEFAULT 0,
                    ded_normal INTEGER DEFAULT 0,
                    ded_domingo INTEGER DEFAULT 0,
                    ded_feriado INTEGER DEFAULT 0,
                    monto_base NUMERIC(12,2) DEFAULT 0,
                    monto_deducciones NUMERIC(12,2) DEFAULT 0,
                    subtotal NUMERIC(12,2) DEFAULT 0
                )
            ''')
            try:
                cursor.execute("ALTER TABLE cobranza_quincena_viajes "
                               "ADD COLUMN IF NOT EXISTS zona VARCHAR(80)")
                cursor.execute("ALTER TABLE cobranza_viajes_detalle "
                               "ADD COLUMN IF NOT EXISTS zona VARCHAR(80)")
                # 🔹 Cantidad del traslado (permite medios viajes: 0.5)
                cursor.execute("ALTER TABLE cobranza_viajes_detalle "
                               "ADD COLUMN IF NOT EXISTS cantidad NUMERIC(12,2) DEFAULT 1")
                # ⏱️ Sobrecargo por tiempo de espera superado (porcentaje variable)
                cursor.execute("ALTER TABLE cobranza_viajes_detalle "
                               "ADD COLUMN IF NOT EXISTS espera_pct NUMERIC(6,2) DEFAULT 0")
                cursor.execute("ALTER TABLE cobranza_viajes_detalle "
                               "ADD COLUMN IF NOT EXISTS espera_monto NUMERIC(12,2) DEFAULT 0")
                # 🔹 Medios viajes: las cantidades deben aceptar decimales (0.5, 1.5…)
                for _col in ("viajes_normal", "viajes_domingo", "viajes_feriado",
                             "ded_normal", "ded_domingo", "ded_feriado"):
                    cursor.execute("ALTER TABLE cobranza_quincena_viajes "
                                   "ALTER COLUMN %s TYPE NUMERIC(12,2)" % _col)
                conn.commit()
            except Exception:
                try:
                    conn.rollback()
                except Exception:
                    pass
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS cobranza_viajes_detalle (
                    id SERIAL PRIMARY KEY,
                    id_cobranza INTEGER NOT NULL,
                    fecha VARCHAR(10),
                    vehiculo VARCHAR(120),
                    zona VARCHAR(80),
                    categoria VARCHAR(20),
                    cantidad NUMERIC(12,2) DEFAULT 1,
                    distancia_desde NUMERIC(10,2) DEFAULT 0,
                    distancia_hasta NUMERIC(10,2) DEFAULT 0,
                    precio NUMERIC(12,2) DEFAULT 0,
                    monto NUMERIC(12,2) DEFAULT 0,
                    espera_pct NUMERIC(6,2) DEFAULT 0,
                    espera_monto NUMERIC(12,2) DEFAULT 0
                )
            ''')
            # Asientos con fecha: deducciones (tipo DEDUCCION) y horas extras
            # (tipo EXTRA), uno por línea (unidad o rango de distancia)
            cursor.execute('''
                CREATE TABLE IF NOT EXISTS cobranza_deducciones_detalle (
                    id SERIAL PRIMARY KEY,
                    id_cobranza INTEGER NOT NULL,
                    plan VARCHAR(30) DEFAULT 'Por Hora',
                    unidad VARCHAR(150) DEFAULT '',
                    fecha VARCHAR(10),
                    categoria VARCHAR(20) DEFAULT 'normal',
                    horas NUMERIC(12,3) DEFAULT 0,
                    minutos NUMERIC(12,3) DEFAULT 0,
                    cantidad NUMERIC(12,2) DEFAULT 0,
                    distancia_desde NUMERIC(10,2) DEFAULT 0,
                    distancia_hasta NUMERIC(10,2) DEFAULT 0,
                    precio NUMERIC(12,2) DEFAULT 0,
                    motivo VARCHAR(200) DEFAULT '',
                    monto NUMERIC(12,2) DEFAULT 0,
                    tipo VARCHAR(20) DEFAULT 'DEDUCCION'
                )
            ''')
            cursor.execute("ALTER TABLE cobranza_deducciones_detalle "
                           "ADD COLUMN IF NOT EXISTS tipo VARCHAR(20) DEFAULT 'DEDUCCION'")
            cursor.execute("ALTER TABLE clientes ADD COLUMN IF NOT EXISTS plan_cobro VARCHAR(30) DEFAULT 'Por Hora'")
            # Evita duplicar el mismo vehículo en las unidades de un cliente (sin romper la transacción)
            cursor.execute("""
                DO $$
                BEGIN
                    IF NOT EXISTS (SELECT 1 FROM pg_constraint WHERE conname = 'uq_clientes_unidades_vehiculo') THEN
                        ALTER TABLE clientes_unidades ADD CONSTRAINT uq_clientes_unidades_vehiculo UNIQUE (id_cliente, id_vehiculo);
                    END IF;
                END $$;
            """)
            conn.commit()
            cursor.close()
        except Exception as e:
            print(f"[Schema Warning Cobranza] {e}")
        finally:
            liberar_conexion(conn)

    # ---------- INTERFAZ ----------
    def crear_interfaz(self):
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"

        self.scroll = ctk.CTkScrollableFrame(self.parent, fg_color="transparent")
        self.scroll.pack(fill="both", expand=True, padx=12, pady=12)
        # 🚫 Se oculta mientras se construye el formulario manual: así NO se ve
        #    ningún "pantallazo" de las secciones que luego se esconden.
        try:
            self.scroll.pack_forget()
        except Exception:
            pass

        # Mensaje flash (aparece abajo al guardar)
        self.frame_flash = ctk.CTkFrame(self.scroll, fg_color="#27ae60", corner_radius=8)
        self.lbl_flash = ctk.CTkLabel(self.frame_flash, text="✅ Quincena guardada correctamente",
                                      font=(familia_fuente, 14, "bold"), text_color="white")
        self.lbl_flash.pack(padx=25, pady=10)
        self.frame_flash.pack_forget()

        # ---- Encabezado ----
        f_header = ctk.CTkFrame(self.scroll, fg_color="transparent")
        f_header.pack(fill="x", pady=(0, 10))
        ctk.CTkLabel(f_header, text="💰 CÁLCULO DE COBRANZA",
                     font=(familia_fuente, 18, "bold"), text_color="#1f538d").pack(side="left")
        btn_registros = ctk.CTkButton(f_header, text="📋 Ver Registros", width=170,
                                      fg_color="#34495e", hover_color="#2c3e50",
                                      font=(familia_fuente, 12, "bold"), command=self.abrir_registros)
        btn_registros.pack(side="right")
        btn_asistente = ctk.CTkButton(f_header, text="🧭 Asistente paso a paso", width=200,
                                      fg_color="#27ae60", hover_color="#1e8449",
                                      font=(familia_fuente, 12, "bold"), command=self.abrir_asistente)
        btn_asistente.pack(side="right", padx=(0, 8))
        self.f_header = f_header
        self.f_secciones_manuales = []   # [(widget, pack_info)] al pasar a modo asistente

        # ---- 1. Cliente ----
        f_cli = ctk.CTkFrame(self.scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f_cli.pack(fill="x", padx=5, pady=5, ipady=6)
        f_cli.columnconfigure(1, weight=1)

        ctk.CTkLabel(f_cli, text="👤 Cliente:", font=(familia_fuente, 12, "bold")).grid(
            row=0, column=0, sticky="w", padx=(15, 5), pady=8)
        self.combo_cliente = ctk.CTkComboBox(f_cli, values=["— Seleccione un cliente —"],
                                             font=(familia_fuente, 12), state="readonly",
                                             command=self.on_cliente_seleccionado)
        self.combo_cliente.grid(row=0, column=1, sticky="ew", padx=5, pady=8)
        btn_recargar = ctk.CTkButton(f_cli, text="🔄 Recargar", width=95,
                                     font=(familia_fuente, 11, "bold"), fg_color="#7f8c8d",
                                     hover_color="#606b6b", command=self.cargar_clientes)
        btn_recargar.grid(row=0, column=2, sticky="e", padx=(5, 5), pady=8)
        self.btn_unidades = ctk.CTkButton(f_cli, text="🚗 Unidades del Cliente", width=190,
                                        font=(familia_fuente, 11, "bold"), fg_color="#e67e22",
                                        hover_color="#d35400", command=self.abrir_ventana_unidades)
        self.btn_unidades.grid(row=0, column=3, sticky="e", padx=(5, 5), pady=8)
        self.btn_precios_dist = ctk.CTkButton(f_cli, text="📏 Precios por Distancia", width=190,
                                              font=(familia_fuente, 11, "bold"), fg_color="#8e44ad",
                                              hover_color="#6c3483", command=self.abrir_ventana_precios_distancia)
        self.btn_precios_dist.grid(row=0, column=4, sticky="e", padx=(5, 5), pady=8)
        self.btn_zonas = ctk.CTkButton(f_cli, text="🏷️ Zonas (precios)", width=170,
                                       font=(familia_fuente, 11, "bold"), fg_color="#16a085",
                                       hover_color="#11806a", command=self.abrir_ventana_zonas)
        self.btn_zonas.grid(row=0, column=5, sticky="e", padx=(5, 15), pady=8)

        ctk.CTkLabel(f_cli, text="🧾 Plan de Cobro:", font=(familia_fuente, 12, "bold")).grid(
            row=1, column=0, sticky="w", padx=(15, 5), pady=8)
        self.lbl_plan = ctk.CTkLabel(f_cli, text="Por Hora", font=(familia_fuente, 13, "bold"),
                                     text_color="#d35400")
        self.lbl_plan.grid(row=1, column=1, sticky="w", padx=5, pady=8)
        self.lbl_cliente_info = ctk.CTkLabel(f_cli, text="", font=(familia_fuente, 10),
                                             text_color="gray")
        self.lbl_cliente_info.grid(row=1, column=2, columnspan=3, sticky="e", padx=(5, 15), pady=8)

        # ---- 2. Periodo ----
        f_per = ctk.CTkFrame(self.scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f_per.pack(fill="x", padx=5, pady=5, ipady=6)
        f_per.columnconfigure(1, weight=1)

        ctk.CTkLabel(f_per, text="📅 Mes:", font=(familia_fuente, 12, "bold")).grid(
            row=0, column=0, sticky="w", padx=(15, 5), pady=8)
        self.combo_mes = ctk.CTkOptionMenu(f_per, values=[f"{i:02d} - {NOMBRES_MESES[i-1]}" for i in range(1, 13)],
                                           font=(familia_fuente, 12))
        hoy = datetime.now()
        self.combo_mes.set(f"{hoy.month:02d} - {NOMBRES_MESES[hoy.month-1]}")
        self.combo_mes.grid(row=0, column=1, sticky="ew", padx=5, pady=8)

        ctk.CTkLabel(f_per, text="Año:", font=(familia_fuente, 12, "bold")).grid(
            row=0, column=2, sticky="w", padx=(15, 5), pady=8)
        anios = [str(a) for a in range(hoy.year - 1, hoy.year + 3)]
        self.combo_anio = ctk.CTkOptionMenu(f_per, values=anios, font=(familia_fuente, 12))
        self.combo_anio.set(str(hoy.year))
        self.combo_anio.grid(row=0, column=3, sticky="ew", padx=5, pady=8)

        ctk.CTkLabel(f_per, text="Quincena:", font=(familia_fuente, 12, "bold")).grid(
            row=0, column=4, sticky="w", padx=(15, 5), pady=8)
        self.combo_quincena = ctk.CTkOptionMenu(f_per, values=["Primera (1 al 15)", "Segunda (16 al fin)"],
                                                font=(familia_fuente, 12))
        self.combo_quincena.grid(row=0, column=5, sticky="ew", padx=5, pady=8)

        btn_buscar = ctk.CTkButton(f_per, text="🔎 Buscar días de la quincena (internet)", width=260,
                                   font=(familia_fuente, 12, "bold"), fg_color="#1f538d",
                                   hover_color="#163b65", command=self.buscar_dias_quincena)
        btn_buscar.grid(row=0, column=6, sticky="e", padx=(10, 15), pady=8)

        # ---- 3. Días de la quincena ----
        f_dias = ctk.CTkFrame(self.scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f_dias.pack(fill="x", padx=5, pady=5, ipady=6)

        f_dias_tool = ctk.CTkFrame(f_dias, fg_color="transparent")
        f_dias_tool.pack(fill="x", padx=10, pady=(8, 2))
        ctk.CTkLabel(f_dias_tool, text="📆 Días de la quincena (seleccione una fila para marcar/desmarcar feriado):",
                     font=(familia_fuente, 12, "bold")).pack(side="left")
        btn_fer = ctk.CTkButton(f_dias_tool, text="🎌 Marcar/Desmarcar Feriado", width=180,
                                font=(familia_fuente, 11, "bold"), fg_color="#e67e22",
                                hover_color="#d35400", command=self.toggle_feriado)
        btn_fer.pack(side="right", padx=(5, 0))
        btn_fest = ctk.CTkButton(f_dias_tool, text="🎉 Marcar/Desmarcar Festivo", width=180,
                                 font=(familia_fuente, 11, "bold"), fg_color="#8e44ad",
                                 hover_color="#6c3483", command=self.toggle_festivo)
        btn_fest.pack(side="right", padx=(5, 0))
        # ⏱️ Las horas de feriado se cargan en «Horas Extras» con la fecha del feriado
        ctk.CTkLabel(f_dias_tool, text="(el feriado se cobra solo con las Horas Extras marcadas como Feriado)",
                     font=(familia_fuente, 10, "italic"), text_color="#7f8c8d").pack(
            side="right", padx=(5, 5))
        btn_rest = ctk.CTkButton(f_dias_tool, text="♻️ Restablecer (internet)", width=170,
                                 font=(familia_fuente, 11, "bold"), fg_color="#8e44ad",
                                 hover_color="#6c3483", command=self.restablecer_feriados)
        btn_rest.pack(side="right", padx=(5, 5))

        columnas = ("fecha", "dia", "categoria", "feriado")
        style = ttk.Style()
        if sys.platform == "darwin":
            style.theme_use("clam")
        bg_blanco, fg_negro, bg_seleccion = "#ffffff", "#000000", "#1f538d"
        style.configure("Treeview", background=bg_blanco, foreground=fg_negro,
                        fieldbackground=bg_blanco, rowheight=26, font=(familia_fuente, 10),
                        bordercolor="#e0e0e0", borderwidth=1)
        style.map("Treeview", background=[("selected", bg_seleccion)],
                  foreground=[("selected", "#ffffff")])
        style.configure("Treeview.Heading", background="#f0f0f0", foreground=fg_negro,
                        font=(familia_fuente, 10, "bold"), bordercolor="#e0e0e0", borderwidth=1, relief="flat")

        self.tabla_dias = ttk.Treeview(f_dias, columns=columnas, show="headings",
                                       selectmode="browse", style="Treeview")
        self.tabla_dias.heading("fecha", text="Fecha", anchor="center")
        self.tabla_dias.heading("dia", text="Día", anchor="center")
        self.tabla_dias.heading("categoria", text="Categoría", anchor="center")
        self.tabla_dias.heading("feriado", text="Feriado", anchor="center")
        self.tabla_dias.column("fecha", width=90, anchor="center")
        self.tabla_dias.column("dia", width=120, anchor="center")
        self.tabla_dias.column("categoria", width=120, anchor="center")
        self.tabla_dias.column("feriado", width=220, anchor="w")
        self.tabla_dias.pack(fill="x", padx=10, pady=(2, 5))

        self.lbl_conteo = ctk.CTkLabel(f_dias, text="", font=(familia_fuente, 11, "bold"),
                                       text_color="#1f538d")
        self.lbl_conteo.pack(anchor="w", padx=15, pady=(0, 6))
        self.lbl_origen_feriados = ctk.CTkLabel(f_dias, text="", font=(familia_fuente, 10),
                                                text_color="gray")
        self.lbl_origen_feriados.pack(anchor="w", padx=15, pady=(0, 6))

        # ---- 4. Unidades asignadas ----

        # ---- 4b. VIAJES DE LA QUINCENA (plan Por Punto o Viaje) ----
        self.f_via = ctk.CTkFrame(self.scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        self.f_via.pack(fill="x", padx=5, pady=5, ipady=6)
        self.f_via.pack_forget()  # se muestra solo en plan Por Punto o Viaje

        f_via_tool = ctk.CTkFrame(self.f_via, fg_color="transparent")
        f_via_tool.pack(fill="x", padx=10, pady=(8, 2))
        ctk.CTkLabel(f_via_tool, text="🛣️ VIAJES DE LA QUINCENA (precio según distancia)",
                     font=(familia_fuente, 13, "bold"), text_color="#1f538d").pack(side="left")
        btn_ref_via = ctk.CTkButton(f_via_tool, text="↻ Refrescar", width=110,
                                    font=(familia_fuente, 11, "bold"), fg_color="#7f8c8d",
                                    hover_color="#606b6b", command=self.cargar_rangos_viaje)
        btn_ref_via.pack(side="right", padx=(5, 5))
        self.lbl_sin_viajes = ctk.CTkLabel(self.f_via, text="", font=(familia_fuente, 11, "bold"),
                                           text_color="#c0392b")
        self.lbl_sin_viajes.pack(anchor="w", padx=15, pady=(2, 2))
        self.frame_viajes_grid = ctk.CTkFrame(self.f_via, fg_color="transparent")
        self.frame_viajes_grid.pack(fill="x", padx=10, pady=(2, 4))

        self.lbl_total_viajes = ctk.CTkLabel(self.f_via, text="TOTAL VIAJES: S/ 0,00",
                                             font=(familia_fuente, 14, "bold"), text_color="#27ae60")
        self.lbl_total_viajes.pack(anchor="w", padx=15, pady=(0, 6))

        # ---- Vehículo que realizó el viaje ----
        f_veh = ctk.CTkFrame(self.f_via, corner_radius=8, border_width=1, border_color="#e0e0e0")
        f_veh.pack(fill="x", padx=10, pady=(0, 8))
        ctk.CTkLabel(f_veh, text="🚗 VEHÍCULO QUE REALIZÓ EL VIAJE",
                     font=(familia_fuente, 11, "bold"), text_color="#1f538d").pack(side="left", padx=10, pady=8)
        self.combo_vehiculo_viaje = ctk.CTkOptionMenu(f_veh, values=["— Seleccione vehículo —"], width=300,
                                                      font=(familia_fuente, 11))
        self.combo_vehiculo_viaje.pack(side="left", padx=5, pady=8)

        # ---- Registro rápido de viajes (se suma automáticamente a la tabla de arriba) ----
        f_reg = ctk.CTkFrame(self.f_via, corner_radius=8, border_width=1, border_color="#e0e0e0")
        f_reg.pack(fill="x", padx=10, pady=(0, 8))
        ctk.CTkLabel(f_reg, text="➕ REGISTRO RÁPIDO DE VIAJES (se suma y calcula automáticamente)",
                     font=(familia_fuente, 11, "bold"), text_color="#1f538d").grid(
            row=0, column=0, columnspan=6, sticky="w", padx=10, pady=(8, 4))

        ctk.CTkLabel(f_reg, text="Fecha:", font=(familia_fuente, 11, "bold")).grid(
            row=1, column=0, sticky="w", padx=(10, 5), pady=6)
        self.ent_fecha_viaje = ctk.CTkEntry(f_reg, width=110, placeholder_text="dd/mm/aaaa")
        self.ent_fecha_viaje.grid(row=1, column=1, sticky="w", padx=5, pady=6)
        btn_cal = ctk.CTkButton(f_reg, text="📅", width=42, font=(familia_fuente, 12),
                                command=self.abrir_calendario_viaje)
        btn_cal.grid(row=1, column=2, sticky="w", padx=2, pady=6)
        self.ent_fecha_viaje.bind("<KeyRelease>", lambda e: self._al_seleccionar_fecha_viaje())

        ctk.CTkLabel(f_reg, text="Tipo de viaje:", font=(familia_fuente, 11, "bold")).grid(
            row=1, column=3, sticky="w", padx=(15, 5), pady=6)
        self.combo_tipo_viaje = ctk.CTkOptionMenu(f_reg, values=["— Seleccione distancia —"], width=160,
                                                  font=(familia_fuente, 11))
        self.combo_tipo_viaje.grid(row=1, column=4, sticky="w", padx=5, pady=6)

        btn_add_viaje = ctk.CTkButton(f_reg, text="➕ Agregar viaje", width=140, font=(familia_fuente, 11, "bold"),
                                      fg_color="#27ae60", hover_color="#1e8449", command=self.agregar_viaje_registrado)
        btn_add_viaje.grid(row=1, column=5, sticky="e", padx=10, pady=6)

        self.lbl_dia_detectado = ctk.CTkLabel(f_reg, text="", font=(familia_fuente, 10, "bold"),
                                              text_color="#1f538d")
        self.lbl_dia_detectado.grid(row=2, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 4))

        # ⏱️ Sobrecargo por tiempo de espera superado (porcentaje variable por viaje)
        f_esp = ctk.CTkFrame(f_reg, fg_color="transparent")
        f_esp.grid(row=3, column=0, columnspan=6, sticky="w", padx=10, pady=(0, 4))
        self.chk_espera_viaje = ctk.CTkCheckBox(
            f_esp, text="⏱ Tiempo de espera superado", font=(familia_fuente, 11, "bold"),
            checkbox_width=18, checkbox_height=18)
        self.chk_espera_viaje.pack(side="left")
        ctk.CTkLabel(f_esp, text="Sobrecargo:", font=(familia_fuente, 11, "bold")).pack(
            side="left", padx=(15, 4))
        self.ent_espera_pct_viaje = ctk.CTkEntry(f_esp, width=60, justify="center")
        self.ent_espera_pct_viaje.insert(0, "10")
        self.ent_espera_pct_viaje.pack(side="left")
        ctk.CTkLabel(f_esp, text="% del monto del viaje", font=(familia_fuente, 10),
                     text_color="#555").pack(side="left", padx=(4, 0))

        f_tab_reg = ctk.CTkFrame(f_reg, fg_color="transparent")
        f_tab_reg.grid(row=4, column=0, columnspan=6, sticky="ew", padx=10, pady=(4, 4))
        f_tab_reg.columnconfigure(0, weight=1)

        self.tabla_viajes_reg = ttk.Treeview(f_tab_reg, columns=("fecha", "dia", "tipo", "vehiculo", "espera"), show="headings",
                                             selectmode="browse", style="Treeview", height=3)
        self.tabla_viajes_reg.heading("fecha", text="Fecha", anchor="center")
        self.tabla_viajes_reg.heading("dia", text="Día", anchor="center")
        self.tabla_viajes_reg.heading("tipo", text="Tipo (distancia)", anchor="center")
        self.tabla_viajes_reg.heading("vehiculo", text="Vehículo", anchor="center")
        self.tabla_viajes_reg.heading("espera", text="Tiempo de espera", anchor="center")
        self.tabla_viajes_reg.column("fecha", width=95, anchor="center")
        self.tabla_viajes_reg.column("dia", width=130, anchor="center")
        self.tabla_viajes_reg.column("tipo", width=160, anchor="center")
        self.tabla_viajes_reg.column("vehiculo", width=220, anchor="w")
        self.tabla_viajes_reg.column("espera", width=150, anchor="center")
        self.tabla_viajes_reg.grid(row=0, column=0, sticky="nsew")
        scr_reg = ttk.Scrollbar(f_tab_reg, orient="vertical", command=self.tabla_viajes_reg.yview)
        self.tabla_viajes_reg.configure(yscrollcommand=scr_reg.set)
        scr_reg.grid(row=0, column=1, sticky="ns")
        # La rueda del mouse sobre esta lista solo desplaza la lista (no la ventana)
        self.tabla_viajes_reg.bind("<MouseWheel>", self._scroll_solo_tabla_viajes)
        self.tabla_viajes_reg.bind("<Button-4>", self._scroll_solo_tabla_viajes)
        self.tabla_viajes_reg.bind("<Button-5>", self._scroll_solo_tabla_viajes)

        btn_quitar_viaje = ctk.CTkButton(f_reg, text="➖ Quitar seleccionado", width=190,
                                         font=(familia_fuente, 11, "bold"), fg_color="#e74c3c",
                                         hover_color="#c0392b", command=self.quitar_viaje_registrado)
        btn_quitar_viaje.grid(row=5, column=0, columnspan=6, sticky="w", padx=10, pady=(0, 8))

        # ---- Registro de DEDUCCIONES con fecha (viajes / puntos no realizados) ----
        f_ded_reg = ctk.CTkFrame(self.f_via, corner_radius=8, border_width=1, border_color="#e0e0e0")
        f_ded_reg.pack(fill="x", padx=10, pady=(0, 8))
        f_ded_reg.columnconfigure(1, weight=1)
        ctk.CTkLabel(f_ded_reg, text="➖ DEDUCCIONES CON FECHA (viajes / puntos no realizados)",
                     font=(familia_fuente, 11, "bold"), text_color="#c0392b").grid(
            row=0, column=0, columnspan=8, sticky="w", padx=10, pady=(8, 4))

        ctk.CTkLabel(f_ded_reg, text="Fecha:", font=(familia_fuente, 11, "bold")).grid(
            row=1, column=0, sticky="w", padx=(10, 5), pady=6)
        self.ent_fecha_ded = ctk.CTkEntry(f_ded_reg, width=110, placeholder_text="dd/mm/aaaa")
        self.ent_fecha_ded.grid(row=1, column=1, sticky="w", padx=5, pady=6)
        btn_cal_ded = ctk.CTkButton(f_ded_reg, text="📅", width=42, font=(familia_fuente, 12),
                                    command=self.abrir_calendario_ded)
        btn_cal_ded.grid(row=1, column=2, sticky="w", padx=2, pady=6)
        self.ent_fecha_ded.bind("<KeyRelease>", lambda e: self._al_seleccionar_fecha_ded())

        ctk.CTkLabel(f_ded_reg, text="Tipo de viaje:", font=(familia_fuente, 11, "bold")).grid(
            row=1, column=3, sticky="w", padx=(15, 5), pady=6)
        self.combo_tipo_ded = ctk.CTkOptionMenu(f_ded_reg, values=["— Seleccione distancia —"], width=160,
                                                font=(familia_fuente, 11))
        self.combo_tipo_ded.grid(row=1, column=4, sticky="w", padx=5, pady=6)

        ctk.CTkLabel(f_ded_reg, text="Cantidad:", font=(familia_fuente, 11, "bold")).grid(
            row=1, column=5, sticky="w", padx=(15, 5), pady=6)
        self.ent_cant_ded = ctk.CTkEntry(f_ded_reg, width=70, justify="center", placeholder_text="1")
        self.ent_cant_ded.grid(row=1, column=6, sticky="w", padx=5, pady=6)

        ctk.CTkLabel(f_ded_reg, text="Motivo:", font=(familia_fuente, 11, "bold")).grid(
            row=2, column=0, sticky="w", padx=(10, 5), pady=6)
        self.ent_motivo_ded = ctk.CTkEntry(f_ded_reg, placeholder_text="Ej.: unidad en mantenimiento / servicio no prestado")
        self.ent_motivo_ded.grid(row=2, column=1, columnspan=5, sticky="ew", padx=5, pady=6)
        btn_add_ded = ctk.CTkButton(f_ded_reg, text="➕ Agregar deducción", width=180,
                                    font=(familia_fuente, 11, "bold"), fg_color="#e67e22",
                                    hover_color="#d35400", command=self.agregar_deduccion_registrada)
        btn_add_ded.grid(row=2, column=6, sticky="e", padx=10, pady=6)

        self.lbl_dia_detectado_ded = ctk.CTkLabel(f_ded_reg, text="", font=(familia_fuente, 10, "bold"),
                                                  text_color="#1f538d")
        self.lbl_dia_detectado_ded.grid(row=3, column=0, columnspan=4, sticky="w", padx=10, pady=(0, 4))

        f_tab_ded = ctk.CTkFrame(f_ded_reg, fg_color="transparent")
        f_tab_ded.grid(row=4, column=0, columnspan=8, sticky="ew", padx=10, pady=(4, 4))
        f_tab_ded.columnconfigure(0, weight=1)

        self.tabla_ded_reg = ttk.Treeview(f_tab_ded, columns=("fecha", "dia", "tipo", "cant", "motivo"),
                                          show="headings", selectmode="browse", style="Treeview", height=3)
        self.tabla_ded_reg.heading("fecha", text="Fecha", anchor="center")
        self.tabla_ded_reg.heading("dia", text="Día", anchor="center")
        self.tabla_ded_reg.heading("tipo", text="Tipo (distancia)", anchor="center")
        self.tabla_ded_reg.heading("cant", text="Cant.", anchor="center")
        self.tabla_ded_reg.heading("motivo", text="Motivo", anchor="center")
        self.tabla_ded_reg.column("fecha", width=95, anchor="center")
        self.tabla_ded_reg.column("dia", width=120, anchor="center")
        self.tabla_ded_reg.column("tipo", width=150, anchor="center")
        self.tabla_ded_reg.column("cant", width=55, anchor="center")
        self.tabla_ded_reg.column("motivo", width=330, anchor="w")
        self.tabla_ded_reg.grid(row=0, column=0, sticky="nsew")
        scr_ded = ttk.Scrollbar(f_tab_ded, orient="vertical", command=self.tabla_ded_reg.yview)
        self.tabla_ded_reg.configure(yscrollcommand=scr_ded.set)
        scr_ded.grid(row=0, column=1, sticky="ns")
        self.tabla_ded_reg.bind("<MouseWheel>", self._scroll_solo_tabla_ded)
        self.tabla_ded_reg.bind("<Button-4>", self._scroll_solo_tabla_ded)
        self.tabla_ded_reg.bind("<Button-5>", self._scroll_solo_tabla_ded)

        btn_quitar_ded = ctk.CTkButton(f_ded_reg, text="➖ Quitar seleccionada", width=190,
                                       font=(familia_fuente, 11, "bold"), fg_color="#e74c3c",
                                       hover_color="#c0392b", command=self.quitar_deduccion_registrada)
        btn_quitar_ded.grid(row=5, column=0, columnspan=3, sticky="w", padx=10, pady=(0, 8))
        self.lbl_total_ded = ctk.CTkLabel(f_ded_reg, text="TOTAL DEDUCCIONES REGISTRADAS: S/ 0,00",
                                          font=(familia_fuente, 12, "bold"), text_color="#c0392b")
        self.lbl_total_ded.grid(row=5, column=4, columnspan=3, sticky="e", padx=10, pady=(0, 8))

        self.f_uni = ctk.CTkFrame(self.scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        self.f_uni.pack(fill="x", padx=5, pady=5, ipady=6)

        f_uni_tool = ctk.CTkFrame(self.f_uni, fg_color="transparent")
        f_uni_tool.pack(fill="x", padx=10, pady=(8, 2))
        ctk.CTkLabel(f_uni_tool, text="🚗 UNIDADES ASIGNADAS (cada una con sus precios y horas/día)",
                     font=(familia_fuente, 13, "bold"), text_color="#1f538d").pack(side="left")
        btn_edit_uni = ctk.CTkButton(f_uni_tool, text="✏️ Editar Precios, Deducciones y Extras", width=280,
                                     font=(familia_fuente, 11, "bold"), fg_color="#34495e",
                                     hover_color="#2c3e50", command=self.editar_unidad_seleccionada)
        btn_edit_uni.pack(side="right", padx=(5, 0))
        btn_add_uni = ctk.CTkButton(f_uni_tool, text="➕ Agregar de la Flota", width=170,
                                    font=(familia_fuente, 11, "bold"), fg_color="#27ae60",
                                    hover_color="#1e8449", command=self.agregar_unidad_flota)
        btn_add_uni.pack(side="right", padx=(5, 5))

        columnas_u = ("unidad", "horas", "pnormal", "pdom", "pfer", "subtotal")
        self.tabla_unidades = ttk.Treeview(self.f_uni, columns=columnas_u, show="headings",
                                           selectmode="browse", style="Treeview")
        self.tabla_unidades.heading("unidad", text="Unidad", anchor="center")
        self.tabla_unidades.heading("horas", text="Horas/Día", anchor="center")
        self.tabla_unidades.heading("pnormal", text="P. Normal", anchor="center")
        self.tabla_unidades.heading("pdom", text="P. Domingo", anchor="center")
        self.tabla_unidades.heading("pfer", text="P. Feriado", anchor="center")
        self.tabla_unidades.heading("subtotal", text="Subtotal", anchor="center")
        self.tabla_unidades.column("unidad", width=280, anchor="w")
        self.tabla_unidades.column("horas", width=80, anchor="center")
        self.tabla_unidades.column("pnormal", width=90, anchor="center")
        self.tabla_unidades.column("pdom", width=90, anchor="center")
        self.tabla_unidades.column("pfer", width=90, anchor="center")
        self.tabla_unidades.column("subtotal", width=110, anchor="center")
        self.tabla_unidades.pack(fill="x", padx=10, pady=(2, 5))
        self.tabla_unidades.bind("<Double-1>", lambda e: self.editar_unidad_seleccionada())

        self.lbl_sin_unidades = ctk.CTkLabel(self.f_uni, text="", font=(familia_fuente, 11, "bold"),
                                             text_color="#c0392b")
        self.lbl_sin_unidades.pack(anchor="w", padx=15, pady=(0, 6))

        # ---- 5. Resumen ----
        f_res = ctk.CTkFrame(self.scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f_res.pack(fill="x", padx=5, pady=5, ipady=6)

        self.lbl_resumen = ctk.CTkLabel(f_res, text="", font=(familia_fuente, 12), justify="left")
        self.lbl_resumen.pack(anchor="w", padx=15, pady=8)

        self.lbl_total = ctk.CTkLabel(f_res, text="TOTAL A COBRAR: S/ 0.00",
                                      font=(familia_fuente, 17, "bold"), text_color="#27ae60")
        self.lbl_total.pack(anchor="w", padx=15, pady=(0, 10))

        # ---- 6. Notas y acciones ----
        f_act = ctk.CTkFrame(self.scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f_act.pack(fill="x", padx=5, pady=5, ipady=8)
        f_act.columnconfigure(1, weight=1)

        ctk.CTkLabel(f_act, text="📝 Notas:", font=(familia_fuente, 12, "bold")).grid(
            row=0, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_notas = ctk.CTkEntry(f_act, placeholder_text="Comentarios adicionales del cobro...")
        self.ent_notas.grid(row=0, column=1, sticky="ew", padx=5, pady=8)

        f_btns = ctk.CTkFrame(f_act, fg_color="transparent")
        f_btns.grid(row=1, column=0, columnspan=2, sticky="ew", padx=15, pady=6)
        btn_guardar = ctk.CTkButton(f_btns, text="💾 Guardar Quincena", width=200, height=40,
                                    font=(familia_fuente, 13, "bold"), fg_color="#27ae60",
                                    hover_color="#1e8449", command=self.guardar_quincena)
        btn_guardar.pack(side="left", padx=5)
        btn_pdf = ctk.CTkButton(f_btns, text="📄 Generar PDF", width=180, height=40,
                                font=(familia_fuente, 13, "bold"), fg_color="#c0392b",
                                hover_color="#922b21", command=self.generar_pdf)
        btn_pdf.pack(side="left", padx=5)
        btn_limp = ctk.CTkButton(f_btns, text="🧹 Limpiar Formulario", width=180, height=40,
                                 font=(familia_fuente, 13, "bold"), fg_color="#7f8c8d",
                                 hover_color="#606b6b", command=self.limpiar_formulario)
        btn_limp.pack(side="left", padx=5)

        self.aplicar_plan(self.plan_cobro)

        # 🧭 El módulo trabaja SOLO con el asistente paso a paso:
        #    el formulario manual se mantiene construido (el asistente reutiliza
        #    sus campos y cálculos) pero queda oculto.
        self._modo_solo_asistente()

    def _modo_solo_asistente(self):
        """Oculta el proceso manual y deja el asistente + Ver Registros."""
        try:
            for hijo in list(self.scroll.winfo_children()):
                if hijo is self.f_header or hijo is self.frame_flash:
                    continue
                try:
                    info = hijo.pack_info()
                except Exception:
                    info = None     # sección oculta por el plan (f_uni / f_via)
                self.f_secciones_manuales.append((hijo, info))
                try:
                    hijo.pack_forget()
                except Exception:
                    pass
            self.f_header.pack(fill="x", pady=(0, 6))
        except Exception as e:
            print("[Cobranza] modo solo asistente:", e)
        # Ahora sí se muestra el módulo: solo el encabezado con los dos botones
        try:
            self.scroll.pack(fill="both", expand=True, padx=12, pady=12)
        except Exception as e:
            print("[Cobranza] no se pudo mostrar el módulo:", e)
        # El módulo se queda en esta pantalla (asistente + Ver Registros):
        # el asistente se abre solo cuando el usuario pulsa el botón.

    # ---------- CLIENTES ----------
    @con_letrero("Leyendo clientes de la base de datos…")
    def cargar_clientes(self):
        self.clientes_lista = []
        valores = ["— Seleccione un cliente —"]
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showwarning("Modo Lectura", "Sin conexión a la base de datos.\nNo se pueden cargar los clientes.")
            try:
                self.combo_cliente.configure(values=valores)
            except Exception:
                pass
            return
        try:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT id, ruc, nombre_empresa, COALESCE(razon_comercial, ''),
                       COALESCE(plan_cobro, 'Por Hora'), COALESCE(persona_contacto, ''),
                       COALESCE(telefono, ''), COALESCE(direccion_fiscal, '')
                FROM clientes ORDER BY nombre_empresa ASC
            ''')
            for row in cursor.fetchall():
                self.clientes_lista.append({
                    "id": row[0], "ruc": str(row[1]), "nombre": str(row[2]),
                    "comercial": str(row[3]), "plan": str(row[4]) if row[4] in PLANES else "Por Hora",
                    "contacto": str(row[5]), "telefono": str(row[6]), "direccion": str(row[7]),
                })
                valores.append(f"{row[1]} | {row[2]}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron cargar los clientes:\n{e}")
        finally:
            liberar_conexion(conn)
        try:
            self.combo_cliente.configure(values=valores)
        except Exception:
            pass

    def _subir_pantalla_inicio(self):
        """Sube el desplazamiento de la pantalla principal al inicio."""
        try:
            self.scroll._parent_canvas.yview_moveto(0.0)
        except Exception:
            try:
                self.scroll.yview_moveto(0.0)
            except Exception:
                pass

    def _subir_pantalla(self):
        """Vuelve al inicio del formulario (se repite por si el alto cambia después)."""
        try:
            self.scroll.update_idletasks()
        except Exception:
            pass
        self._subir_pantalla_inicio()
        for ms in (60, 200, 400):
            try:
                self.parent.after(ms, self._subir_pantalla_inicio)
            except Exception:
                pass

    def on_cliente_seleccionado(self, seleccion):
        if not seleccion or seleccion.startswith("—"):
            self.cliente_id = None
            self.lbl_plan.configure(text="Por Hora")
            self.aplicar_plan("Por Hora")
            self.unidades = []
            self.pintar_unidades()
            self.rangos_viaje = []
            self.deducciones_registradas = []
            self.pintar_viajes()
            self.recalcular()
            return
        for c in self.clientes_lista:
            if f"{c['ruc']} | {c['nombre']}" == seleccion:
                self.cliente_id = c["id"]
                self.cliente_nombre = c["nombre"]
                self.cliente_ruc = c["ruc"]
                self.cliente_comercial = c["comercial"]
                self.cliente_contacto = c["contacto"]
                self.cliente_telefono = c["telefono"]
                self.cliente_direccion = c["direccion"]
                self.plan_cobro = c["plan"]
                self.lbl_plan.configure(text=self.plan_cobro)
                self.lbl_cliente_info.configure(text=f"{self.cliente_ruc} | {self.cliente_nombre}")
                self.aplicar_plan(self.plan_cobro)
                # Carga unidades y tabla de distancias del cliente según su plan
                self.cargar_rangos_viaje()
                self.cargar_unidades_cliente()
                self._subir_pantalla()   # el formulario se muestra desde el inicio
                return

    def aplicar_plan(self, plan):
        """Muestra la sección y botones según el plan de cobro:
        Por Hora → unidades; Por Punto o Viaje → tabla de distancias."""
        # 🗓️ Plan por punto: se cobra por MES, la quincena no se usa
        try:
            if plan == "Por Punto o Viaje":
                self.combo_quincena.configure(state="disabled")
            else:
                self.combo_quincena.configure(state="normal")
        except Exception:
            pass
        try:
            f_dias = self.tabla_dias.master
            if plan == "Por Punto o Viaje":
                try:
                    self.f_uni.pack_forget()
                    self.btn_unidades.grid_remove()
                except Exception:
                    pass
                try:
                    self.btn_precios_dist.grid()
                except Exception:
                    pass
                self.f_via.pack(fill="x", padx=5, pady=5, ipady=6, after=f_dias)
            else:
                try:
                    self.f_via.pack_forget()
                    self.btn_precios_dist.grid_remove()
                except Exception:
                    pass
                try:
                    self.btn_unidades.grid()
                except Exception:
                    pass
                self.f_uni.pack(fill="x", padx=5, pady=5, ipady=6, after=f_dias)
        except Exception:
            pass

    # ---------- UNIDADES DEL CLIENTE ----------
    @con_letrero("Leyendo las unidades del cliente…")
    def cargar_unidades_cliente(self):
        """Carga las unidades asignadas del cliente desde clientes_unidades."""
        self.unidades = []
        if not self.cliente_id:
            self.pintar_unidades()
            self.recalcular()
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            self.pintar_unidades()
            self.recalcular()
            return
        try:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT id, id_vehiculo, unidad, precio_normal, precio_domingo, precio_feriado, horas_dia
                FROM clientes_unidades
                WHERE id_cliente = %s ORDER BY id ASC
            ''', (self.cliente_id,))
            for r in cursor.fetchall():
                self.unidades.append({
                    "id": r[0], "id_vehiculo": r[1], "unidad": str(r[2] or ""),
                    "precio_normal": float(r[3] or 0), "precio_domingo": float(r[4] or 0),
                    "precio_feriado": float(r[5] or 0), "horas_dia": float(r[6] or 0),
                    "ded": {"normal": [0.0, 0.0], "domingo": [0.0, 0.0], "feriado": [0.0, 0.0]},
                    "ded_asientos": [],
                    "extras_asientos": [],
                })
            cursor.close()
        except Exception as e:
            print("[Unidades Error]", e)
        finally:
            liberar_conexion(conn)
        # Nombre de las unidades: PLACA — MARCA — CHOFER (se actualiza solo)
        refrescar_etiquetas_unidades(self.unidades)
        self.pintar_unidades()
        self.recalcular()

    def _persistir_unidades_cliente(self):
        """Guarda las unidades actuales (vehículos, horas y precios) en la configuración
        del cliente para que el próximo cálculo las recuerde."""
        if not self.cliente_id or self.registro_editando is not None:
            return  # no sobrescribir la configuración al editar un registro histórico
        refrescar_etiquetas_unidades(self.unidades)   # nombre del chofer vigente
        conn = conectar_db()
        if not conn:
            return
        try:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM clientes_unidades WHERE id_cliente=%s", (self.cliente_id,))
            for u in self.unidades:
                cursor.execute('''
                    INSERT INTO clientes_unidades
                    (id_cliente, id_vehiculo, unidad, precio_normal, precio_domingo, precio_feriado, horas_dia)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)
                ''', (self.cliente_id, u.get("id_vehiculo"), u["unidad"],
                      u["precio_normal"], u["precio_domingo"], u["precio_feriado"], u["horas_dia"]))
            conn.commit()
        except Exception as e:
            print("[Persistir Unidades Error]", e)
        finally:
            liberar_conexion(conn)

    def pintar_unidades(self):
        for item in self.tabla_unidades.get_children():
            self.tabla_unidades.delete(item)
        if not self.unidades:
            self.lbl_sin_unidades.configure(
                text="⚠️ Este cliente no tiene unidades asignadas. Usa '🚗 Unidades del Cliente' para asignarlas.")
        else:
            self.lbl_sin_unidades.configure(text="")
        for u in self.unidades:
            subt = u.get("_subtotal", 0)
            self.tabla_unidades.insert("", tk.END, values=(
                u["unidad"],
                f"{float(u['horas_dia'] or 0):g}",
                f"{float(u['precio_normal'] or 0):g}",
                f"{float(u['precio_domingo'] or 0):g}",
                f"{float(u['precio_feriado'] or 0):g}",
                formatear_moneda(subt),
            ))

    def abrir_ventana_unidades(self):
        if not self.cliente_id:
            messagebox.showwarning("Falta Cliente", "Primero seleccione un cliente de la base de datos.")
            return
        VentanaUnidadesCliente(self.parent, self, self.cliente_id, self.cliente_nombre)

    def agregar_unidad_flota(self):
        if not self.cliente_id:
            messagebox.showwarning("Falta Cliente", "Primero seleccione un cliente.")
            return
        excluir = [u.get("id_vehiculo") for u in self.unidades if u.get("id_vehiculo")]
        dlg = DialogoSeleccionVehiculo(self.parent, self.cliente_id, excluir_ids=excluir)
        if dlg.result:
            agregados = 0
            for v in dlg.result:
                if any(u.get("id_vehiculo") == v["id_vehiculo"] for u in self.unidades):
                    continue  # ya está asignado
                self.unidades.append({
                    "id": None, "id_vehiculo": v["id_vehiculo"], "unidad": v["unidad"],
                    "precio_normal": 0.0, "precio_domingo": 0.0, "precio_feriado": 0.0,
                    "horas_dia": 8.0,
                    "ded": {"normal": [0.0, 0.0], "domingo": [0.0, 0.0], "feriado": [0.0, 0.0]},
                    "ded_asientos": [],
                    "extras_asientos": [],
                })
                agregados += 1
            self.pintar_unidades()
            self.recalcular()
            self._persistir_unidades_cliente()  # guarda los vehículos para el próximo cálculo
            if agregados > 1:
                messagebox.showinfo("Unidades agregadas", f"{agregados} vehículos agregados al cálculo.")

    def editar_unidad_seleccionada(self):
        sel = self.tabla_unidades.selection()
        if not sel:
            messagebox.showinfo("Seleccione una unidad", "Seleccione una unidad de la tabla para editar sus precios, horas/día y deducciones.")
            return
        idx = self.tabla_unidades.index(sel[0])
        u = self.unidades[idx]
        dlg = DialogoUnidad(self.parent, u, self.plan_cobro, con_deducciones=True, app=self)
        if dlg.result is not None:
            self.unidades[idx] = dlg.result
            self.pintar_unidades()
            self.recalcular()
            self._persistir_unidades_cliente()  # guarda horas y precios para el próximo cálculo

    # ---------- VIAJES POR DISTANCIA (plan Por Punto o Viaje) ----------
    def abrir_ventana_precios_distancia(self):
        if not self.cliente_id:
            messagebox.showwarning("Falta Cliente", "Primero seleccione un cliente de la base de datos.")
            return
        VentanaPreciosDistancia(self.parent, self, self.cliente_id, self.cliente_nombre)

    def abrir_ventana_zonas(self):
        """🏷️ Zonas del cliente con su precio normal, domingo y feriado."""
        if not self.cliente_id:
            messagebox.showwarning("Sin cliente", "Seleccione un cliente primero.")
            return
        VentanaZonasPrecio(self.parent, self, self.cliente_id, self.cliente_nombre)

    @con_letrero("Leyendo los precios por distancia…")
    def cargar_rangos_viaje(self):
        """Carga la tabla de precios por distancia del cliente."""
        self.rangos_viaje = []
        self.viajes_registrados = []
        self.deducciones_registradas = []
        self._cargar_vehiculos_combo()
        if not self.cliente_id:
            self.pintar_viajes()
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            self.pintar_viajes()
            return
        try:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT id, distancia_desde, distancia_hasta, precio_normal, precio_domingo,
                       precio_feriado, precio_festivo
                FROM precios_viaje_distancia
                WHERE id_cliente = %s ORDER BY distancia_desde ASC
            ''', (self.cliente_id,))
            for r in cursor.fetchall():
                self.rangos_viaje.append({
                    "id": r[0], "distancia_desde": float(r[1]), "distancia_hasta": float(r[2]),
                    "precio_normal": float(r[3] or 0), "precio_domingo": float(r[4] or 0),
                    "precio_feriado": float(r[5] or 0),
                    "precio_festivo": float(r[6] or 0) if len(r) > 6 else 0.0,
                    "viajes": {"normal": 0, "domingo": 0, "feriado": 0, "festivo": 0},
                    "ded": {"normal": 0, "domingo": 0, "feriado": 0, "festivo": 0},
                })
            # 🏷️ ZONAS con precio: si el cliente las tiene, se cobra por zona (no por km)
            zonas = []
            try:
                cursor.execute("""
                    SELECT id, nombre, precio_normal, precio_domingo, precio_feriado,
                           precio_festivo
                    FROM precios_viaje_zona WHERE id_cliente = %s ORDER BY nombre ASC
                """, (self.cliente_id,))
                zonas = cursor.fetchall()
            except Exception as e_zona:
                print("[Zonas Error]", e_zona)
            if zonas:
                self.rangos_viaje = []
                for z in zonas:
                    self.rangos_viaje.append({
                        "id": z[0], "nombre": str(z[1] or ""), "es_zona": True,
                        "distancia_desde": 0.0, "distancia_hasta": 0.0,
                        "precio_normal": float(z[2] or 0), "precio_domingo": float(z[3] or 0),
                        "precio_feriado": float(z[4] or 0),
                        "precio_festivo": float(z[5] or 0) if len(z) > 5 else 0.0,
                        "viajes": {"normal": 0, "domingo": 0, "feriado": 0, "festivo": 0},
                        "ded": {"normal": 0, "domingo": 0, "feriado": 0, "festivo": 0},
                    })
                print("[Zonas] cliente %s: %d zona(s)" % (self.cliente_id, len(zonas)))
            cursor.close()
        except Exception as e:
            print("[Rangos Viaje Error]", e)
        finally:
            liberar_conexion(conn)
        self._pintar_deducciones_registradas()
        self.pintar_viajes()
        self.recalcular()

    def pintar_viajes(self):
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"
        for w in self.frame_viajes_grid.winfo_children():
            w.destroy()
        self.ent_viajes = []
        try:
            if hasattr(self, "combo_tipo_viaje"):
                valores = [(_etiqueta_rango(rg))
                           for rg in self.rangos_viaje]
                self.combo_tipo_viaje.configure(values=valores or ["— Seleccione distancia —"])
                self.combo_tipo_viaje.set("— Seleccione distancia —")
                if hasattr(self, "combo_tipo_ded"):
                    self.combo_tipo_ded.configure(values=valores or ["— Seleccione distancia —"])
                    self.combo_tipo_ded.set("— Seleccione distancia —")
        except Exception:
            pass
        if not self.rangos_viaje:
            self.lbl_sin_viajes.configure(
                text="⚠️ Este cliente no tiene tabla de precios por distancia. Usa '📏 Precios por Distancia'.")
            return
        self.lbl_sin_viajes.configure(text="")
        cabeceras = ["Distancia", "P. Normal", "P. Domingo", "P. Feriado", "P. Festivo",
                     "Viajes\nNormales", "Viajes\nDomingos", "Viajes\nFeriados",
                     "Viajes\nFestivos", "No Real.\nNormales", "No Real.\nDomingos",
                     "No Real.\nFeriados", "No Real.\nFestivos", "Monto"]
        for j, txt in enumerate(cabeceras):
            ctk.CTkLabel(self.frame_viajes_grid, text=txt, font=(familia_fuente, 9, "bold"),
                         text_color="#7f8c8d").grid(row=0, column=j, padx=3, pady=2)
        self.lbl_monto_viaje = []
        for i, rg in enumerate(self.rangos_viaje):
            row = i + 1
            ctk.CTkLabel(self.frame_viajes_grid,
                         text=(_etiqueta_rango(rg)),
                         font=(familia_fuente, 10, "bold")).grid(row=row, column=0, sticky="w", padx=3, pady=3)
            ctk.CTkLabel(self.frame_viajes_grid, text=formatear_moneda(rg['precio_normal']),
                         font=(familia_fuente, 10)).grid(row=row, column=1, padx=3)
            ctk.CTkLabel(self.frame_viajes_grid, text=formatear_moneda(rg['precio_domingo']),
                         font=(familia_fuente, 10)).grid(row=row, column=2, padx=3)
            ctk.CTkLabel(self.frame_viajes_grid, text=formatear_moneda(rg['precio_feriado']),
                         font=(familia_fuente, 10)).grid(row=row, column=3, padx=3)
            ctk.CTkLabel(self.frame_viajes_grid, text=formatear_moneda(rg.get('precio_festivo', 0)),
                         font=(familia_fuente, 10)).grid(row=row, column=4, padx=3)
            entradas = {"viajes": {}, "ded": {}}
            for col, clave in zip((5, 6, 7, 8), ("normal", "domingo", "feriado", "festivo")):
                e = ctk.CTkEntry(self.frame_viajes_grid, width=62, justify="center")
                e.grid(row=row, column=col, padx=2, pady=2)
                e.insert(0, ("%g" % float(rg["viajes"][clave] or 0)))
                entradas["viajes"][clave] = e
            for col, clave in zip((9, 10, 11, 12), ("normal", "domingo", "feriado", "festivo")):
                e = ctk.CTkEntry(self.frame_viajes_grid, width=62, justify="center")
                e.grid(row=row, column=col, padx=2, pady=2)
                e.insert(0, ("%g" % float(rg["ded"][clave] or 0)))
                entradas["ded"][clave] = e
            lbl_m = ctk.CTkLabel(self.frame_viajes_grid, text=formatear_moneda(0),
                                 font=(familia_fuente, 10, "bold"), text_color="#1f538d")
            lbl_m.grid(row=row, column=13, padx=3, pady=2)
            self.lbl_monto_viaje.append(lbl_m)
            self.ent_viajes.append(entradas)

    def _leer_cantidad_viaje(self, entry, nombre):
        """Cantidad de viajes/puntos: admite MEDIOS viajes (0.5, 1.5, …)."""
        try:
            v = float(str(entry.get()).strip().replace(",", ".") or 0)
            if v < 0:
                raise ValueError
            return v
        except ValueError:
            raise ValueError("'%s' debe ser un número mayor o igual a 0 (puede ser 0.5)." % nombre)

    def _leer_int_entry(self, entry, nombre):
        try:
            v = int(float(str(entry.get()).strip().replace(",", "") or 0))
            if v < 0:
                raise ValueError
            return v
        except ValueError:
            raise ValueError(f"'{nombre}' debe ser un número entero mayor o igual a 0.")

    def _leer_viajes_desde_entradas(self):
        """Lee las cantidades de viajes de los campos y las aplica a self.rangos_viaje."""
        for i, rg in enumerate(self.rangos_viaje):
            if i < len(self.ent_viajes):
                for cat in ("normal", "domingo", "feriado", "festivo"):
                    rg["viajes"][cat] = self._leer_cantidad_viaje(self.ent_viajes[i]["viajes"][cat], f"Viajes {cat}")
                    rg["ded"][cat] = self._leer_cantidad_viaje(self.ent_viajes[i]["ded"][cat], f"No realizados {cat}")

    # ---------- REGISTRO RÁPIDO DE VIAJES (plan Por Punto o Viaje) ----------
    def _cargar_vehiculos_combo(self):
        """Carga los vehículos de la flota en el selector de vehículo del viaje."""
        try:
            valores = ["— Seleccione vehículo —"]
            conn = conectar_db(silencioso=True)
            if conn:
                try:
                    cursor = conn.cursor()
                    cursor.execute("SELECT placa, marca, modelo, anio, color FROM flota_vehiculos ORDER BY placa")
                    for r in cursor.fetchall():
                        desc = " ".join(str(x) for x in (r[1], r[2], r[3], r[4]) if x and str(x).strip())
                        valores.append(f"{r[0]} — {desc}".strip())
                    cursor.close()
                finally:
                    liberar_conexion(conn)
            if hasattr(self, "combo_vehiculo_viaje"):
                self.combo_vehiculo_viaje.configure(values=valores)
                self.combo_vehiculo_viaje.set("— Seleccione vehículo —")
        except Exception as e:
            print("[Vehiculos Combo Error]", e)

    def abrir_calendario_viaje(self):
        # Abre el calendario en el mes/año seleccionado y resalta la quincena
        anio, mes, _ = self.periodo_actual()
        dias_q = {}
        for d in self.dias:
            if d["fecha"].year == anio and d["fecha"].month == mes:
                dias_q[d["fecha"].day] = d["categoria"]
        CalendarioPopup(self.parent, self.ent_fecha_viaje, self._al_seleccionar_fecha_viaje,
                        anio=anio, mes=mes, dias_resaltados=dias_q)

    def _fecha_desde_entry(self):
        try:
            return datetime.strptime(self.ent_fecha_viaje.get().strip(), "%d/%m/%Y").date()
        except Exception:
            return None

    def _categoria_para_fecha(self, fecha):
        # Usa la clasificación de la quincena (respeta feriados marcados manualmente)
        for d in self.dias:
            if d["fecha"] == fecha:
                return d["categoria"]
        return clasificar_dia(fecha, self.feriados, self.festivos)

    def _al_seleccionar_fecha_viaje(self):
        fecha = self._fecha_desde_entry()
        if fecha:
            cat = self._categoria_para_fecha(fecha)
            self.lbl_dia_detectado.configure(text=f"Día detectado: {dict(CATEGORIAS).get(cat, '')}")
        else:
            self.lbl_dia_detectado.configure(text="")

    def _pintar_viajes_registrados(self):
        for item in self.tabla_viajes_reg.get_children():
            self.tabla_viajes_reg.delete(item)
        for t in self.viajes_registrados:
            etiqueta = dict(CATEGORIAS)[t["categoria"]]
            rango = self.rangos_viaje[t["rango_idx"]]
            espera_pct = float(t.get("espera_pct") or 0)
            espera_monto = float(t.get("espera_monto") or 0)
            espera_txt = (f"{espera_pct:g}% · {formatear_moneda(espera_monto)}"
                          if espera_monto > 0.005 else "—")
            self.tabla_viajes_reg.insert("", tk.END, values=(
                t["fecha"].strftime("%d/%m/%Y"),
                etiqueta,
                _etiqueta_rango(rango),
                t.get("vehiculo", ""),
                espera_txt,
            ))

    def _scroll_solo_tabla_viajes(self, event):
        """Desplaza solo la lista de viajes registrados (la rueda no mueve la ventana)."""
        try:
            if event.num == 4:
                self.tabla_viajes_reg.yview_scroll(-3, "units")
            elif event.num == 5:
                self.tabla_viajes_reg.yview_scroll(3, "units")
            else:
                delta = int(-1 * (event.delta / 120))
                self.tabla_viajes_reg.yview_scroll(delta, "units")
        except Exception:
            pass
        return "break"

    def _leer_sobrecargo_espera(self, chk, entrada, monto_base):
        """(porcentaje, monto) del sobrecargo por tiempo de espera; None si el % no es válido."""
        try:
            marcado = bool(chk.get())
        except Exception:
            marcado = False
        if not marcado:
            return 0.0, 0.0
        try:
            pct = float(str(entrada.get()).replace(",", ".").strip() or 0)
        except ValueError:
            pct = 0.0
        if not (0.0 < pct <= 100.0):
            messagebox.showwarning(
                "Tiempo de espera",
                "Escriba el porcentaje del sobrecargo (mayor a 0 y hasta 100).",
                parent=self)
            return None
        return pct, round(float(monto_base) * pct / 100.0, 2)

    def agregar_viaje_registrado(self):
        if not self.dias:
            messagebox.showwarning("Sin quincena", "Primero busque los días de la quincena.")
            return
        if not self.rangos_viaje:
            messagebox.showwarning("Sin tabla de distancias",
                                   "Este cliente no tiene precios por distancia. Usa '📏 Precios por Distancia'.")
            return
        fecha = self._fecha_desde_entry()
        if not fecha:
            messagebox.showwarning("Fecha inválida", "Ingrese una fecha válida (dd/mm/aaaa) o use el botón 📅.")
            return
        if not any(d["fecha"] == fecha for d in self.dias):
            messagebox.showwarning("Fuera de la quincena",
                                   f"La fecha {fecha.strftime('%d/%m/%Y')} no pertenece a la quincena seleccionada.")
            return
        tipo = self.combo_tipo_viaje.get()
        if tipo.startswith("—"):
            messagebox.showwarning("Falta tipo de viaje", "Seleccione el tipo de viaje (rango de distancia).")
            return
        vehiculo = self.combo_vehiculo_viaje.get()
        if not vehiculo or vehiculo.startswith("—"):
            messagebox.showwarning("Falta vehículo", "Seleccione el vehículo que realizó el viaje.")
            return
        valores = list(self.combo_tipo_viaje.cget("values"))
        if tipo not in valores:
            return
        idx = valores.index(tipo)
        if idx >= len(self.rangos_viaje):
            return
        cat = self._categoria_para_fecha(fecha)
        rg = self.rangos_viaje[idx]
        precio = float(rg.get(f"precio_{cat}", 0) or 0)
        espera = self._leer_sobrecargo_espera(
            self.chk_espera_viaje, self.ent_espera_pct_viaje, precio)
        if espera is None:
            return
        espera_pct, espera_monto = espera
        self.rangos_viaje[idx]["viajes"][cat] += 1
        self.viajes_registrados.append({
            "fecha": fecha, "categoria": cat, "rango_idx": idx,
            "vehiculo": vehiculo, "precio": precio,
            "monto": precio, "espera_pct": espera_pct, "espera_monto": espera_monto,
            "desde": rg["distancia_desde"], "hasta": rg["distancia_hasta"],
            "zona": rg.get("nombre", ""),
        })
        self._pintar_viajes_registrados()
        self.pintar_viajes()   # actualiza la tabla de viajes
        self.recalcular()      # calcula en caliente los montos y el total
        self.ent_fecha_viaje.delete(0, tk.END)
        self.lbl_dia_detectado.configure(text="")

    def quitar_viaje_registrado(self):
        sel = self.tabla_viajes_reg.selection()
        if not sel:
            messagebox.showinfo("Seleccione un viaje", "Seleccione un viaje de la lista para quitarlo.")
            return
        idx = self.tabla_viajes_reg.index(sel[0])
        t = self.viajes_registrados[idx]
        self.rangos_viaje[t["rango_idx"]]["viajes"][t["categoria"]] = max(
            0, self.rangos_viaje[t["rango_idx"]]["viajes"][t["categoria"]] - 1)
        self.viajes_registrados.pop(idx)
        self._pintar_viajes_registrados()
        self.pintar_viajes()   # actualiza la tabla de viajes
        self.recalcular()      # recalcula en caliente los montos y el total

    # ---------- DEDUCCIONES CON FECHA (plan Por Punto o Viaje) ----------
    def abrir_calendario_ded(self):
        """Abre el calendario de la quincena para elegir la fecha de la deducción."""
        anio, mes, _ = self.periodo_actual()
        dias_q = {}
        for d in self.dias:
            if d["fecha"].year == anio and d["fecha"].month == mes:
                dias_q[d["fecha"].day] = d["categoria"]
        CalendarioPopup(self.parent, self.ent_fecha_ded, self._al_seleccionar_fecha_ded,
                        anio=anio, mes=mes, dias_resaltados=dias_q)

    def _fecha_desde_entry_ded(self):
        try:
            return datetime.strptime(self.ent_fecha_ded.get().strip(), "%d/%m/%Y").date()
        except Exception:
            return None

    def _al_seleccionar_fecha_ded(self):
        fecha = self._fecha_desde_entry_ded()
        if fecha:
            cat = self._categoria_para_fecha(fecha)
            self.lbl_dia_detectado_ded.configure(text=f"Día detectado: {dict(CATEGORIAS).get(cat, '')}")
        else:
            self.lbl_dia_detectado_ded.configure(text="")

    def _pintar_deducciones_registradas(self):
        for item in self.tabla_ded_reg.get_children():
            self.tabla_ded_reg.delete(item)
        total = 0.0
        for t in self.deducciones_registradas:
            total += float(t.get("monto") or 0)
            self.tabla_ded_reg.insert("", tk.END, values=(
                etiqueta_fecha_hora(t.get("fecha")),
                dict(CATEGORIAS).get(t.get("categoria"), ""),
                _etiqueta_rango({"nombre": t.get("zona"),
                                 "desde": t.get('desde'), "hasta": t.get("hasta")}),
                f"{float(t.get('cantidad') or 0):g}",
                str(t.get("motivo") or ""),
            ))
        try:
            self.lbl_total_ded.configure(
                text=f"TOTAL DEDUCCIONES REGISTRADAS: {formatear_moneda(total)}")
        except Exception:
            pass

    def _scroll_solo_tabla_ded(self, event):
        """Desplaza solo la lista de deducciones registradas (la rueda no mueve la ventana)."""
        try:
            if event.num == 4:
                self.tabla_ded_reg.yview_scroll(-3, "units")
            elif event.num == 5:
                self.tabla_ded_reg.yview_scroll(3, "units")
            else:
                delta = int(-1 * (event.delta / 120))
                self.tabla_ded_reg.yview_scroll(delta, "units")
        except Exception:
            pass
        return "break"

    def agregar_deduccion_registrada(self):
        """Registra un asiento de deducción con fecha (viajes/puntos no realizados)."""
        if not self.dias:
            messagebox.showwarning("Sin quincena", "Primero busque los días de la quincena.")
            return
        if not self.rangos_viaje:
            messagebox.showwarning("Sin tabla de distancias",
                                   "Este cliente no tiene precios por distancia. Usa '📏 Precios por Distancia'.")
            return
        fecha = self._fecha_desde_entry_ded()
        if not fecha:
            messagebox.showwarning("Fecha inválida", "Ingrese una fecha válida (dd/mm/aaaa) o use el botón 📅.")
            return
        if not any(d["fecha"] == fecha for d in self.dias):
            messagebox.showwarning("Fuera de la quincena",
                                   f"La fecha {fecha.strftime('%d/%m/%Y')} no pertenece a la quincena seleccionada.")
            return
        tipo = self.combo_tipo_ded.get()
        if not tipo or tipo.startswith("—"):
            messagebox.showwarning("Falta tipo de viaje", "Seleccione el rango de distancia de la deducción.")
            return
        valores = list(self.combo_tipo_ded.cget("values"))
        if tipo not in valores:
            return
        idx = valores.index(tipo)
        if idx >= len(self.rangos_viaje):
            return
        try:
            cant = self._leer_int_entry(self.ent_cant_ded, "Cantidad no realizada")
        except ValueError as e:
            messagebox.showwarning("Dato inválido", str(e))
            return
        if cant <= 0:
            messagebox.showwarning("Dato inválido",
                                   "La cantidad de viajes/puntos no realizados debe ser mayor a 0.")
            return
        cat = self._categoria_para_fecha(fecha)
        rg = self.rangos_viaje[idx]
        precio = float(rg.get(f"precio_{cat}", 0) or 0)
        self.deducciones_registradas.append({
            "fecha": fecha, "categoria": cat, "rango_idx": idx,
            "cantidad": cant, "motivo": self.ent_motivo_ded.get().strip(),
            "precio": precio, "monto": precio * cant,
            "desde": rg["distancia_desde"], "hasta": rg["distancia_hasta"],
            "zona": rg.get("nombre", ""),
        })
        self._pintar_deducciones_registradas()
        self.recalcular()   # recalcula en caliente los montos y el total
        self.ent_fecha_ded.delete(0, tk.END)
        self.ent_cant_ded.delete(0, tk.END)
        self.ent_motivo_ded.delete(0, tk.END)
        self.lbl_dia_detectado_ded.configure(text="")

    def quitar_deduccion_registrada(self):
        sel = self.tabla_ded_reg.selection()
        if not sel:
            messagebox.showinfo("Seleccione una deducción", "Seleccione una deducción de la lista para quitarla.")
            return
        idx = self.tabla_ded_reg.index(sel[0])
        if 0 <= idx < len(self.deducciones_registradas):
            self.deducciones_registradas.pop(idx)
        self._pintar_deducciones_registradas()
        self.recalcular()

    # ---------- DÍAS DE LA QUINCENA ----------
    def periodo_actual(self):
        mes = int(self.combo_mes.get().split(" - ")[0])
        anio = int(self.combo_anio.get())
        quincena = 1 if self.combo_quincena.get().startswith("Primera") else 2
        return anio, mes, quincena

    @con_letrero("Buscando los días de la quincena…")
    def buscar_dias_quincena(self):
        if not self.cliente_id:
            messagebox.showwarning("Falta Cliente", "Primero seleccione un cliente de la base de datos.")
            return
        anio, mes, quincena = self.periodo_actual()
        self.registro_editando = None
        self.feriados = feriados_locales(anio)
        self.festivos = festivos_comerciales(anio)
        if _leer_cache_feriados().get(str(anio)):
            self.lbl_origen_feriados.configure(text="Feriados: caché local de Perú (consultando internet…).")
        else:
            self.lbl_origen_feriados.configure(text="Feriados: lista local de Perú (consultando internet…).")
        self.construir_dias()
        if not self._buscando_feriados:
            self._buscando_feriados = True
            ejecutar_en_hilo(self.parent, lambda estado: self._hilo_feriados(estado, anio),
                             al_terminar=lambda estado: self._aplicar_feriados_remotos(anio, estado.get("feriados") or {}))

    def _hilo_feriados(self, estado, anio):
        try:
            fer = _descargar_feriados_internet(anio)
            if fer:
                _guardar_cache_feriados(anio, fer)
        except Exception:
            fer = {}
        finally:
            self._buscando_feriados = False
        estado["feriados"] = fer

    def _aplicar_feriados_remotos(self, anio, fer):
        if not fer:
            self.lbl_origen_feriados.configure(text="Feriados: lista local de Perú (sin internet o sin respuesta).")
            return
        anio_act, _, _ = self.periodo_actual()
        if anio_act != anio:
            return
        self.feriados = fer
        self.lbl_origen_feriados.configure(text="Feriados: descargados de internet (actualizados).")
        self.construir_dias()

    def construir_dias(self):
        """Reconstruye la lista de días desde la lista de feriados y la pinta."""
        anio, mes, quincena = self.periodo_actual()
        if self.plan_cobro == "Por Punto o Viaje":
            # 🗓️ Cobro por punto: se toman TODOS los días del mes (no hay quincena)
            self.dias = dias_de_mes(anio, mes, self.feriados, self.festivos)
        else:
            self.dias = dias_de_quincena(anio, mes, quincena, self.feriados)
        self.pintar_dias()

    def pintar_dias(self):
        """Pinta la tabla de días tal como está en self.dias (sin reconstruirla)."""
        for item in self.tabla_dias.get_children():
            self.tabla_dias.delete(item)
        for d in self.dias:
            etiqueta_cat = dict(CATEGORIAS)[d["categoria"]]
            nombre = (d["feriado_nombre"] if d["categoria"] in ("feriado", "festivo")
                      else "")
            self.tabla_dias.insert("", tk.END, values=(
                d["fecha"].strftime("%d/%m/%Y"),
                DIAS_SEMANA[d["fecha"].weekday()],
                etiqueta_cat,
                nombre,
            ))
        self.recalcular()

    def toggle_feriado(self):
        sel = self.tabla_dias.selection()
        if not sel:
            messagebox.showinfo("Seleccione una fila", "Seleccione un día de la quincena en la tabla para marcar/desmarcar feriado.")
            return
        idx = self.tabla_dias.index(sel[0])
        d = self.dias[idx]
        if d["categoria"] == "feriado":
            nueva = clasificar_dia(d["fecha"], self.feriados, self.festivos)
            d["categoria"] = nueva
            d["feriado_nombre"] = ""
        else:
            d["categoria"] = "feriado"
            d["feriado_nombre"] = "Marcado manualmente"
        self.pintar_dias()  # conserva la marca manual (no reconstruye desde feriados)

    def toggle_festivo(self):
        """Marca/desmarca manualmente un día como festivo comercial."""
        sel = self.tabla_dias.selection()
        if not sel:
            messagebox.showinfo("Seleccione una fila", "Seleccione un día de la tabla.")
            return
        idx = self.tabla_dias.index(sel[0])
        d = self.dias[idx]
        if d["categoria"] == "festivo":
            d["categoria"] = clasificar_dia(d["fecha"], self.feriados, {})
            d["feriado_nombre"] = ""
        else:
            d["categoria"] = "festivo"
            d["feriado_nombre"] = "Marcado manualmente"
        self.pintar_dias()

    def restablecer_feriados(self):
        if not self.dias:
            messagebox.showinfo("Sin quincena", "Primero busque los días de la quincena.")
            return
        anio, _, _ = self.periodo_actual()
        self.feriados = feriados_locales(anio)
        self.festivos = festivos_comerciales(anio)
        if _leer_cache_feriados().get(str(anio)):
            self.lbl_origen_feriados.configure(text="Feriados: caché local de Perú (consultando internet…).")
        else:
            self.lbl_origen_feriados.configure(text="Feriados: lista local de Perú (consultando internet…).")
        self.construir_dias()
        if not self._buscando_feriados:
            self._buscando_feriados = True
            ejecutar_en_hilo(self.parent, lambda estado: self._hilo_feriados(estado, anio),
                             al_terminar=lambda estado: self._aplicar_feriados_remotos(anio, estado.get("feriados") or {}))

    # ---------- CÁLCULO ----------
    def _leer_float(self, valor, nombre):
        try:
            v = float(str(valor).strip().replace(",", "") or 0)
            if v < 0:
                raise ValueError
            return v
        except ValueError:
            raise ValueError(f"'{nombre}' debe ser un número válido (mayor o igual a 0).")

    def recopilar_calculo(self):
        """Calcula el desglose (por unidad o por viajes) y devuelve montos y total."""
        if not self.dias:
            raise ValueError("Primero busque los días de la quincena.")
        c = conteos_quincena(self.dias)
        if self.plan_cobro == "Por Punto o Viaje":
            return self._recopilar_viajes(c)
        # Por Hora: desglose por unidad
        if not self.unidades:
            raise ValueError("Este cliente no tiene unidades asignadas. Usa '🚗 Unidades del Cliente'.")

        unidades_calc = []
        monto_base_total = 0.0
        monto_ded_total = 0.0
        monto_extras_total = 0.0
        horas_extras_total = 0.0
        total_general = 0.0
        ded_global = {"normal": 0.0, "domingo": 0.0, "feriado": 0.0, "festivo": 0.0}
        monto_cat_global = {"normal": 0.0, "domingo": 0.0, "feriado": 0.0, "festivo": 0.0}
        # Asientos con fecha (deducciones y horas extras) para el detalle del PDF
        deducciones_detalle = []

        for u in self.unidades:
            pn = self._leer_float(u["precio_normal"], "Precio Día Normal")
            pd = self._leer_float(u["precio_domingo"], "Precio Domingo")
            pf = self._leer_float(u["precio_feriado"], "Precio Feriado")
            horas_dia = self._leer_float(u["horas_dia"], "Horas al día")
            # Si la unidad tiene 0 horas/día, NO se le inventa una jornada de 24 h:
            # su base debe ser cero. Solo se cobran sus horas extras registradas.
            if horas_dia < 0:
                horas_dia = 0.0
            precio_cat = {"normal": pn, "domingo": pd, "feriado": pf, "festivo": pf}

            base_u = 0.0
            ded_u = 0.0
            ded_horas_u = {"normal": 0.0, "domingo": 0.0, "feriado": 0.0, "festivo": 0.0}
            monto_cat_u = {"normal": 0.0, "domingo": 0.0, "feriado": 0.0, "festivo": 0.0}

            # ⏱️ Las horas de FERIADO se toman SOLO de las Horas Extras registradas
            #    con fecha de feriado (si no hay ninguna, el feriado no suma horas).
            hora_unidad = str(u.get("unidad") or u.get("placa") or "")
            extras_del_u = list(u.get("extras_asientos") or [])
            if not extras_del_u:
                # Registros antiguos: los asientos mixtos viven en ded_asientos
                extras_del_u = [a for a in (u.get("ded_asientos") or [])
                                if str(a.get("tipo") or "").upper() in ("EXTRA", "FERIADO")]

            # 🎌 Base de feriado = suma de los asientos de feriado, cada uno
            #    valorizado y redondeado a céntimos (igual que el PDF).
            feriado_base_u = 0.0
            for a in extras_del_u:
                horas_a = horas_de_asiento(a)
                if horas_a <= 0:
                    continue
                if asiento_es_feriado(self, a):
                    feriado_base_u += monto_asiento_por_hora(
                        a.get("horas"), a.get("minutos"), precio_cat["feriado"])
            feriado_base_u = redondear_moneda(feriado_base_u)

            for clave, _ in CATEGORIAS:
                cant = c[clave]
                precio = precio_cat[clave]
                if clave == "feriado":
                    # 📅 El feriado aparece en la quincena pero NO se cobra el día:
                    #    solo suman las horas de feriado registradas (ya valorizadas).
                    base_cat = feriado_base_u
                else:
                    base_cat = monto_base_por_hora(cant, precio, horas_dia)
                monto_cat_u[clave] = redondear_moneda(base_cat)
                monto_cat_global[clave] += monto_cat_u[clave]
                base_u += monto_cat_u[clave]

                h_ded, m_ded = u["ded"].get(clave, [0.0, 0.0])
                horas = self._leer_float(h_ded, f"Deducción horas {clave}") + self._leer_float(m_ded, f"Deducción minutos {clave}") / 60.0
                ded_horas_u[clave] = horas
                ded_global[clave] += horas

            # La base de la unidad es la suma de sus categorías ya redondeadas
            # (así el cuadro del PDF y el total coinciden exactamente).
            base_u = redondear_moneda(base_u)

            # Asientos de deducción con fecha de esta unidad (detalle para el PDF).
            # Cada asiento se redondea a céntimos y la deducción de la unidad es
            # la suma de esos importes.
            ded_asientos_u = list(u.get("ded_asientos") or [])
            ded_u = 0.0
            if ded_asientos_u:
                for a in ded_asientos_u:
                    horas_a = horas_de_asiento(a)
                    if horas_a <= 0:
                        continue
                    cat_a = a.get("categoria") if a.get("categoria") in precio_cat else "normal"
                    monto_a = monto_asiento_por_hora(
                        a.get("horas"), a.get("minutos"), precio_cat[cat_a])
                    ded_u += monto_a
                    deducciones_detalle.append({
                        "tipo": "DEDUCCION",
                        "plan": "Por Hora", "unidad": u["unidad"],
                        "fecha": a.get("fecha"), "categoria": cat_a,
                        "horas": float(a.get("horas") or 0), "minutos": float(a.get("minutos") or 0),
                        "cantidad": 0.0, "desde": None, "hasta": None,
                        "precio": precio_cat[cat_a], "motivo": str(a.get("motivo") or ""),
                        "monto": monto_a,
                    })
            else:
                # Registros antiguos sin asientos con fecha: se usa el cuadro de horas.
                for clave, _ in CATEGORIAS:
                    horas = ded_horas_u.get(clave, 0.0)
                    if horas:
                        ded_u += redondear_moneda(horas * precio_cat[clave])
            ded_u = redondear_moneda(ded_u)

            # Asientos de HORAS EXTRAS con fecha: SUMAN al cobro, valorizadas al
            # precio por hora de la unidad según el tipo de día del asiento.
            extras_u = 0.0
            horas_extras_u = 0.0
            for a in (u.get("extras_asientos") or []):
                horas_a = horas_de_asiento(a)
                if horas_a <= 0:
                    continue
                cat_a = a.get("categoria") if a.get("categoria") in precio_cat else "normal"
                # Si la fecha es feriado, esas horas YA se facturan en el cobro del
                # feriado: no se cuentan otra vez como extra (evita duplicarlas).
                es_feriado_a = asiento_es_feriado(self, a)
                precio_a = precio_cat["feriado"] if es_feriado_a else precio_cat[cat_a]
                monto_a = monto_asiento_por_hora(a.get("horas"), a.get("minutos"), precio_a)
                if not es_feriado_a:
                    horas_extras_u += horas_a
                    extras_u += monto_a
                deducciones_detalle.append({
                    "tipo": ("FERIADO" if es_feriado_a else "EXTRA"),
                    "plan": "Por Hora", "unidad": u["unidad"],
                    "fecha": a.get("fecha"), "categoria": cat_a,
                    "horas": float(a.get("horas") or 0), "minutos": float(a.get("minutos") or 0),
                    "cantidad": 0.0, "desde": None, "hasta": None,
                    "precio": precio_a, "motivo": str(a.get("motivo") or ""),
                    "monto": monto_a,
                })
            extras_u = redondear_moneda(extras_u)

            subtotal_u = redondear_moneda(base_u - ded_u + extras_u)
            if subtotal_u < 0:
                subtotal_u = 0.0
            monto_ded_total += ded_u
            monto_extras_total += extras_u
            horas_extras_total += horas_extras_u
            monto_base_total += base_u
            total_general += subtotal_u

            unidades_calc.append({
                "unidad": u["unidad"],
                "horas_dia": horas_dia if horas_dia != 24.0 or float(u["horas_dia"] or 0) > 0 else 0.0,
                "precio_normal": pn, "precio_domingo": pd, "precio_feriado": pf,
                "monto_normal": monto_cat_u["normal"],
                "monto_domingo": monto_cat_u["domingo"],
                "monto_feriado": monto_cat_u["feriado"],
                "ded_normal_h": ded_horas_u["normal"],
                "ded_domingo_h": ded_horas_u["domingo"],
                "ded_feriado_h": ded_horas_u["feriado"],
                "monto_deducciones": ded_u,
                "horas_extras": horas_extras_u,
                "monto_extras": extras_u,
                "subtotal": subtotal_u,
            })

        if total_general < 0:
            total_general = 0.0

        return {
            "conteos": c,
            "unidades": unidades_calc,
            "monto_base": redondear_moneda(monto_base_total),
            "monto_deducciones": redondear_moneda(monto_ded_total),
            "horas_extras": horas_extras_total,
            "monto_extras": redondear_moneda(monto_extras_total),
            "monto_normal": redondear_moneda(monto_cat_global["normal"]),
            "monto_domingo": redondear_moneda(monto_cat_global["domingo"]),
            "monto_feriado": redondear_moneda(monto_cat_global["feriado"]),
            "ded_normal_h": ded_global["normal"],
            "ded_domingo_h": ded_global["domingo"],
            "ded_feriado_h": ded_global["feriado"],
            "deducciones_detalle": deducciones_detalle,
            "total": redondear_moneda(total_general),
        }

    def _recopilar_viajes(self, c):
        """Calcula el cobro por viajes según la distancia y el tipo de día."""
        if not self.rangos_viaje:
            raise ValueError("Este cliente no tiene tabla de precios por distancia. Usa '📏 Precios por Distancia'.")
        self._leer_viajes_desde_entradas()
        # Asientos de deducción registrados con FECHA: se suman a los "no realizados"
        # escritos en el cuadro, guardando su detalle aparte para el PDF.
        ded_reg = {}
        for t in self.deducciones_registradas:
            idx = t.get("rango_idx")
            if idx is None or not (0 <= idx < len(self.rangos_viaje)):
                continue
            cat = t.get("categoria") if t.get("categoria") in ("normal", "domingo", "feriado", "festivo") else "normal"
            ded_reg.setdefault(idx, {"normal": 0, "domingo": 0, "feriado": 0, "festivo": 0})
            ded_reg[idx][cat] += float(t.get("cantidad") or 0)

        monto_base = 0.0
        monto_ded = 0.0
        total = 0.0
        monto_cat = {"normal": 0.0, "domingo": 0.0, "feriado": 0.0, "festivo": 0.0}
        detalle = []
        deducciones_detalle = []
        for i, rg in enumerate(self.rangos_viaje):
            pn = self._leer_float(rg["precio_normal"], "Precio Normal")
            pd = self._leer_float(rg["precio_domingo"], "Precio Domingo")
            pf = self._leer_float(rg["precio_feriado"], "Precio Feriado")
            pfe = self._leer_float(rg.get("precio_festivo", 0) or 0, "Precio Festivo")
            extra = ded_reg.get(i, {})
            nr_normal = float(rg["ded"]["normal"] or 0) + float(extra.get("normal", 0))
            nr_domingo = float(rg["ded"]["domingo"] or 0) + float(extra.get("domingo", 0))
            nr_feriado = float(rg["ded"]["feriado"] or 0) + float(extra.get("feriado", 0))
            nr_festivo = float(rg["ded"].get("festivo", 0) or 0) + float(extra.get("festivo", 0))
            base_r = (rg["viajes"]["normal"] * pn + rg["viajes"]["domingo"] * pd
                      + rg["viajes"]["feriado"] * pf
                      + float(rg["viajes"].get("festivo", 0) or 0) * pfe)
            ded_r = (nr_normal * pn + nr_domingo * pd + nr_feriado * pf
                     + nr_festivo * pfe)
            monto_cat["normal"] += (rg["viajes"]["normal"] - nr_normal) * pn
            monto_cat["domingo"] += (rg["viajes"]["domingo"] - nr_domingo) * pd
            monto_cat["feriado"] += (rg["viajes"]["feriado"] - nr_feriado) * pf
            monto_cat["festivo"] += (float(rg["viajes"].get("festivo", 0) or 0) - nr_festivo) * pfe
            sub = max(0.0, base_r - ded_r)
            monto_base += base_r
            monto_ded += ded_r
            total += sub
            # OJO: rg["ded"] conserva solo lo escrito en el cuadro; los asientos con
            # fecha se suman aquí (no se escriben de vuelta para no duplicarlos al
            # repintar el cuadro). En el registro guardado sí van ya sumados.
            detalle.append({
                "desde": rg["distancia_desde"], "hasta": rg["distancia_hasta"],
                "distancia": _etiqueta_rango(rg),
                "precio_normal": pn, "precio_domingo": pd, "precio_feriado": pf,
                "precio_festivo": pfe,
                "viajes_normal": rg["viajes"]["normal"], "viajes_domingo": rg["viajes"]["domingo"],
                "viajes_feriado": rg["viajes"]["feriado"],
                "viajes_festivo": float(rg["viajes"].get("festivo", 0) or 0),
                "ded_normal": nr_normal, "ded_domingo": nr_domingo, "ded_feriado": nr_feriado,
                "ded_festivo": nr_festivo,
                "monto_base": base_r, "monto_deducciones": ded_r, "subtotal": sub,
            })

        # Detalle de los asientos de deducción con fecha (para el PDF)
        for t in self.deducciones_registradas:
            cant = float(t.get("cantidad") or 0)
            if cant <= 0:
                continue
            cat = t.get("categoria") if t.get("categoria") in ("normal", "domingo", "feriado", "festivo") else "normal"
            precio_cat = {"normal": 0.0, "domingo": 0.0, "feriado": 0.0, "festivo": 0.0}
            idx = t.get("rango_idx")
            if idx is not None and 0 <= idx < len(detalle):
                precio_cat = {"normal": detalle[idx]["precio_normal"],
                              "domingo": detalle[idx]["precio_domingo"],
                              "feriado": detalle[idx]["precio_feriado"],
                              "festivo": detalle[idx].get("precio_festivo", 0)}
            deducciones_detalle.append({
                "tipo": "DEDUCCION",
                "plan": "Por Punto o Viaje",
                # 🏷️ Se guarda el NOMBRE de la zona (así se reconoce al editar)
                "unidad": _etiqueta_rango({"nombre": t.get("zona"),
                                           "desde": t.get("desde"),
                                           "hasta": t.get("hasta")}),
                "fecha": t.get("fecha"), "categoria": cat,
                "horas": 0.0, "minutos": 0.0, "cantidad": cant,
                "desde": t.get("desde"), "hasta": t.get("hasta"),
                "precio": precio_cat[cat], "motivo": str(t.get("motivo") or ""),
                "monto": precio_cat[cat] * cant,
            })

        # ⏱️ Sobrecargo por tiempo de espera superado (porcentaje variable por traslado)
        sobrecargo = 0.0
        for t in self.viajes_registrados:
            try:
                sobrecargo += float(t.get("espera_monto") or 0)
            except (TypeError, ValueError):
                pass
        sobrecargo = round(sobrecargo, 2)
        total = max(0.0, total + sobrecargo)

        return {
            "conteos": c,
            "viajes": detalle,
            "monto_base": monto_base,
            "monto_deducciones": monto_ded,
            "monto_sobrecargos": sobrecargo,
            "horas_extras": 0.0,
            "monto_extras": 0.0,
            "monto_normal": monto_cat["normal"],
            "monto_domingo": monto_cat["domingo"],
            "monto_feriado": monto_cat["feriado"],
            "monto_festivo": monto_cat["festivo"],
            "precio_festivo": sum(float(rg.get("precio_festivo", 0) or 0) for rg in self.rangos_viaje),
            "ded_normal_h": 0.0, "ded_domingo_h": 0.0, "ded_feriado_h": 0.0,
            "ded_festivo_h": 0.0,
            "deducciones_detalle": deducciones_detalle,
            "total": total,
        }

    def recalcular(self):
        if not self.dias:
            self.lbl_resumen.configure(text="Busque los días de la quincena para ver el resumen.")
            self.lbl_total.configure(text="TOTAL A COBRAR: S/ 0.00")
            self.lbl_conteo.configure(text="")
            return
        try:
            r = self.recopilar_calculo()
        except ValueError as e:
            self.lbl_resumen.configure(text=f"⚠️ {e}")
            self.lbl_total.configure(text="TOTAL A COBRAR: S/ 0.00")
            # El conteo de días sigue siendo válido aunque falten unidades/precios
            c = conteos_quincena(self.dias)
            self.lbl_conteo.configure(
                text=(f"Días Normales (Lun–Sáb): {c['normal']}  |  Domingos: {c['domingo']}  |  "
                      f"Feriados: {c['feriado']}  |  Festivos: {c.get('festivo', 0)}  |  "
                      f"Total días: {len(self.dias)}"))
            return
        c = r["conteos"]
        self.lbl_conteo.configure(
            text=(f"Días Normales (Lun–Sáb): {c['normal']}  |  Domingos: {c['domingo']}  |  "
                  f"Feriados: {c['feriado']}  |  Festivos: {c.get('festivo', 0)}  |  "
                  f"Total días: {len(self.dias)}"))

        lineas = []
        if "viajes" in r:
            # Plan Por Punto o Viaje: resumen por rango de distancia
            # 🛣️ Solo se listan los traslados/zonas que realmente se calcularon
            for i, vj in enumerate(r["viajes"]):
                tiene_viajes = any(float(vj.get(k) or 0) for k in
                                   ("viajes_normal", "viajes_domingo", "viajes_feriado", "viajes_festivo"))
                tiene_ded = any(float(vj.get(k) or 0) for k in
                                ("ded_normal", "ded_domingo", "ded_feriado", "ded_festivo"))
                if tiene_viajes or tiene_ded or float(vj.get("monto_base") or 0):
                    detalle_cant = []
                    for clave, etiqueta in (("normal", "normal"), ("domingo", "domingo"),
                                            ("feriado", "feriado"), ("festivo", "festivo")):
                        cuantos = float(vj.get("viajes_%s" % clave) or 0)
                        if cuantos:
                            detalle_cant.append("%g %s" % (cuantos, etiqueta))
                    texto_cant = ("  (" + ", ".join(detalle_cant) + ")") if detalle_cant else ""
                    lineas.append(
                        f"🛣️ {vj['distancia']}{texto_cant}: base {formatear_moneda(vj['monto_base'])}"
                        f" − no realizados {formatear_moneda(vj['monto_deducciones'])}"
                        f" = {formatear_moneda(vj['subtotal'])}")
                # El monto de cada fila de la tabla se actualiza siempre
                if hasattr(self, "lbl_monto_viaje") and i < len(self.lbl_monto_viaje):
                    self.lbl_monto_viaje[i].configure(text=formatear_moneda(vj["subtotal"]))
            if not lineas:
                lineas.append("(Todavía no hay traslados registrados para este periodo.)")
            try:
                self.lbl_total_viajes.configure(text=f"TOTAL VIAJES: {formatear_moneda(r['total'])}")
            except Exception:
                pass
        else:
            # Por Hora: resumen por unidad
            for i, uc in enumerate(r["unidades"]):
                if i < len(self.unidades):
                    self.unidades[i]["_subtotal"] = uc["subtotal"]
                texto_extra = ""
                if uc.get("monto_extras"):
                    texto_extra = f" + horas extras {formatear_moneda(uc['monto_extras'])}"
                lineas.append(
                    f"🚗 {uc['unidad']}: base {formatear_moneda(uc['monto_normal'] + uc['monto_domingo'] + uc['monto_feriado'])}"
                    f" − deducciones {formatear_moneda(uc['monto_deducciones'])}{texto_extra}"
                    f" = {formatear_moneda(uc['subtotal'])}")
            self.pintar_unidades()  # refresca la tabla con los subtotales
        lineas.append(f"{formatear_moneda(r['monto_base'])}")
        if r.get("monto_extras"):
            lineas.append(f"HORAS EXTRAS: + {formatear_moneda(r['monto_extras'])}"
                          f"  ({r.get('horas_extras', 0):g} h)")
        if r["monto_deducciones"] > 0:
            lineas.append(f"DEDUCCIONES: - {formatear_moneda(r['monto_deducciones'])}")
            if r["monto_deducciones"] >= r["monto_base"]:
                lineas.append("⚠️ Las deducciones superan el subtotal: el total se muestra en 0.")
        if r.get("monto_sobrecargos"):
            lineas.append(f"⏱ TIEMPO DE ESPERA SUP.: + {formatear_moneda(r['monto_sobrecargos'])}")
        self.lbl_resumen.configure(text="\n".join(lineas))
        self.lbl_total.configure(text=f"TOTAL A COBRAR: {formatear_moneda(r['total'])}")

    # ---------- GUARDAR ----------
    @con_letrero("Guardando en la base de datos…")
    def guardar_quincena(self):
        if not self.cliente_id:
            messagebox.showwarning("Falta Cliente", "Primero seleccione un cliente.")
            return False
        if not self.dias:
            messagebox.showwarning("Sin Quincena", "Primero presione 'Buscar días de la quincena'.")
            return False
        try:
            refrescar_etiquetas_unidades(self.unidades)   # chofer vigente de cada placa
            r = self.recopilar_calculo()
        except ValueError as e:
            messagebox.showerror("Datos Inválidos", str(e))
            return False

        es_nuevo = self.registro_editando is None
        es_viaje = self.plan_cobro == "Por Punto o Viaje"

        conn = conectar_db()
        if not conn:
            messagebox.showwarning("Modo Lectura", "Estás sin conexión a internet.\nNo se puede guardar la quincena.")
            return False

        anio, mes, quincena = self.periodo_actual()
        notas = self.ent_notas.get().strip()
        fecha_reg = datetime.now().strftime("%d/%m/%Y %H:%M:%S")

        try:
            cursor = conn.cursor()
            id_cob = self.registro_editando

            # 🛣️ En el plan Por Punto o Viaje se permiten VARIOS cálculos en el mismo
            #    mes/periodo: cada guardado crea un registro nuevo (no pregunta nada).
            if id_cob is None and not es_viaje:
                cursor.execute(
                    "SELECT id FROM cobranza_quincenas WHERE id_cliente=%s AND anio=%s AND mes=%s AND quincena=%s",
                    (self.cliente_id, anio, mes, quincena))
                existe = cursor.fetchone()
                if existe:
                    if not messagebox.askyesno(
                            "Registro Existente",
                            f"Ya existe un cálculo de cobranza para este cliente y periodo.\n\n¿Desea actualizar el registro existente?"):
                        return False
                    id_cob = existe[0]

            if id_cob is None:
                cursor.execute('''
                    INSERT INTO cobranza_quincenas
                    (id_cliente, cliente_nombre, cliente_ruc, anio, mes, quincena, plan_cobro,
                     precio_normal, precio_domingo, precio_feriado, precio_festivo,
                     cant_lunvie, cant_sabado, cant_domingo, cant_feriado, cant_festivo,
                     ded_normal_h, ded_sabado_h, ded_domingo_h, ded_feriado_h, ded_festivo_h,
                     monto_lunvie, monto_sabado, monto_domingo, monto_feriado, monto_festivo,
                     monto_base, monto_deducciones, total, notas, pdf_ruta, fecha_registro)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,NULL,%s)
                    RETURNING id
                ''', (self.cliente_id, self.cliente_nombre, self.cliente_ruc, anio, mes, quincena, self.plan_cobro,
                      0, 0, 0, 0,
                      r["conteos"]["normal"], 0, r["conteos"]["domingo"], r["conteos"]["feriado"],
                      r["conteos"].get("festivo", 0),
                      r["ded_normal_h"], 0, r["ded_domingo_h"], r["ded_feriado_h"],
                      r.get("ded_festivo_h", 0),
                      r["monto_normal"], 0, r["monto_domingo"], r["monto_feriado"],
                      r.get("monto_festivo", 0),
                      r["monto_base"], r["monto_deducciones"], r["total"], notas, fecha_reg))
                id_cob = cursor.fetchone()[0]
            else:
                cursor.execute('''
                    UPDATE cobranza_quincenas SET
                     id_cliente=%s, cliente_nombre=%s, cliente_ruc=%s, anio=%s, mes=%s, quincena=%s, plan_cobro=%s,
                     precio_normal=%s, precio_domingo=%s, precio_feriado=%s, precio_festivo=%s,
                     cant_lunvie=%s, cant_sabado=%s, cant_domingo=%s, cant_feriado=%s, cant_festivo=%s,
                     ded_normal_h=%s, ded_sabado_h=%s, ded_domingo_h=%s, ded_feriado_h=%s, ded_festivo_h=%s,
                     monto_lunvie=%s, monto_sabado=%s, monto_domingo=%s, monto_feriado=%s, monto_festivo=%s,
                     monto_base=%s, monto_deducciones=%s, total=%s, notas=%s, fecha_registro=%s
                    WHERE id=%s
                ''', (self.cliente_id, self.cliente_nombre, self.cliente_ruc, anio, mes, quincena, self.plan_cobro,
                      0, 0, 0, 0,
                      r["conteos"]["normal"], 0, r["conteos"]["domingo"], r["conteos"]["feriado"],
                      r["conteos"].get("festivo", 0),
                      r["ded_normal_h"], 0, r["ded_domingo_h"], r["ded_feriado_h"],
                      r.get("ded_festivo_h", 0),
                      r["monto_normal"], 0, r["monto_domingo"], r["monto_feriado"],
                      r.get("monto_festivo", 0),
                      r["monto_base"], r["monto_deducciones"], r["total"], notas, fecha_reg, id_cob))

            # Detalle día por día (reemplazo)
            cursor.execute("DELETE FROM cobranza_detalle_dias WHERE id_cobranza=%s", (id_cob,))
            for d in self.dias:
                cursor.execute(
                    "INSERT INTO cobranza_detalle_dias (id_cobranza, fecha, categoria, feriado_nombre) VALUES (%s,%s,%s,%s)",
                    (id_cob, d["fecha"].strftime("%d/%m/%Y"), d["categoria"], d["feriado_nombre"]))

            # Detalle por unidad (solo plan Por Hora) (reemplazo)
            cursor.execute("DELETE FROM cobranza_quincena_unidades WHERE id_cobranza=%s", (id_cob,))
            if not es_viaje:
                for uc in r["unidades"]:
                    cursor.execute('''
                        INSERT INTO cobranza_quincena_unidades
                        (id_cobranza, unidad, precio_normal, precio_domingo, precio_feriado, horas_dia,
                         cant_normal, cant_domingo, cant_feriado,
                         ded_normal_h, ded_domingo_h, ded_feriado_h,
                         monto_normal, monto_domingo, monto_feriado,
                         monto_deducciones, subtotal)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ''', (id_cob, uc["unidad"], uc["precio_normal"], uc["precio_domingo"], uc["precio_feriado"],
                          uc["horas_dia"],
                          r["conteos"]["normal"], r["conteos"]["domingo"], r["conteos"]["feriado"],
                          uc["ded_normal_h"], uc["ded_domingo_h"], uc["ded_feriado_h"],
                          uc["monto_normal"], uc["monto_domingo"], uc["monto_feriado"],
                          uc["monto_deducciones"], uc["subtotal"]))

            # Detalle de viajes por distancia (solo plan Por Punto o Viaje) (reemplazo)
            cursor.execute("DELETE FROM cobranza_quincena_viajes WHERE id_cobranza=%s", (id_cob,))
            if es_viaje:
                for vj in r["viajes"]:
                    cursor.execute('''
                        INSERT INTO cobranza_quincena_viajes
                        (id_cobranza, zona, distancia_desde, distancia_hasta, precio_normal,
                         precio_domingo, precio_feriado, precio_festivo,
                         viajes_normal, viajes_domingo, viajes_feriado, viajes_festivo,
                         ded_normal, ded_domingo, ded_feriado, ded_festivo,
                         monto_base, monto_deducciones, subtotal)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ''', (id_cob, vj.get("distancia", ""),
                          vj.get("desde", 0), vj.get("hasta", 0),
                          vj["precio_normal"], vj["precio_domingo"], vj["precio_feriado"],
                          vj.get("precio_festivo", 0),
                          vj["viajes_normal"], vj["viajes_domingo"], vj["viajes_feriado"],
                          vj.get("viajes_festivo", 0),
                          vj["ded_normal"], vj["ded_domingo"], vj["ded_feriado"],
                          vj.get("ded_festivo", 0),
                          vj["monto_base"], vj["monto_deducciones"], vj["subtotal"]))

                # Detalle de viajes individuales (fecha, vehículo, tipo) — reemplazo
                cursor.execute("DELETE FROM cobranza_viajes_detalle WHERE id_cobranza=%s", (id_cob,))
                for t in self.viajes_registrados:
                    cursor.execute('''
                        INSERT INTO cobranza_viajes_detalle
                        (id_cobranza, zona, fecha, vehiculo, categoria, cantidad,
                         distancia_desde, distancia_hasta, precio, monto,
                         espera_pct, espera_monto)
                        VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                    ''', (id_cob, t.get("zona", ""), t["fecha"].strftime("%d/%m/%Y"),
                          t.get("vehiculo", ""), t["categoria"],
                          float(t.get("cantidad") or 1),
                          t.get("desde", 0), t.get("hasta", 0),
                          t.get("precio", 0), t.get("monto", 0),
                          float(t.get("espera_pct") or 0), float(t.get("espera_monto") or 0)))

            # Asientos de deducción con fecha (unidad o rango de distancia) — reemplazo
            cursor.execute("DELETE FROM cobranza_deducciones_detalle WHERE id_cobranza=%s", (id_cob,))
            for d in r.get("deducciones_detalle", []):
                fecha_d = d.get("fecha")
                cursor.execute('''
                    INSERT INTO cobranza_deducciones_detalle
                    (id_cobranza, plan, unidad, fecha, categoria, horas, minutos, cantidad,
                     distancia_desde, distancia_hasta, precio, motivo, monto, tipo)
                    VALUES (%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s,%s)
                ''', (id_cob, str(d.get("plan") or self.plan_cobro), str(d.get("unidad") or "")[:150],
                      fecha_d.strftime("%d/%m/%Y") if isinstance(fecha_d, date) else None,
                      d.get("categoria") or "normal", d.get("horas") or 0, d.get("minutos") or 0,
                      d.get("cantidad") or 0, d.get("desde") or 0, d.get("hasta") or 0,
                      d.get("precio") or 0, str(d.get("motivo") or "")[:200], d.get("monto") or 0,
                      d.get("tipo") or "DEDUCCION"))

            # Actualiza los precios/horas usados en la configuración de la unidad
            # (solo plan Por Hora; así se recuerdan los últimos precios al elegir al cliente).
            if es_nuevo and not es_viaje:
                for i, u in enumerate(self.unidades):
                    pn = r["unidades"][i]["precio_normal"]
                    pd = r["unidades"][i]["precio_domingo"]
                    pf = r["unidades"][i]["precio_feriado"]
                    hd = self._leer_float(u["horas_dia"], "Horas al día")
                    if u.get("id"):
                        cursor.execute('''
                            UPDATE clientes_unidades
                            SET precio_normal=%s, precio_domingo=%s, precio_feriado=%s, horas_dia=%s
                            WHERE id=%s
                        ''', (pn, pd, pf, hd, u["id"]))
                    else:
                        cursor.execute('''
                            INSERT INTO clientes_unidades
                            (id_cliente, id_vehiculo, unidad, precio_normal, precio_domingo, precio_feriado, horas_dia)
                            VALUES (%s,%s,%s,%s,%s,%s,%s)
                        ''', (self.cliente_id, u.get("id_vehiculo"), u["unidad"], pn, pd, pf, hd))

            conn.commit()
            self.registro_editando = id_cob
            registrar_auditoria(self.usuario_activo, "Cobranza",
                                f"Guardó cálculo de cobranza {mes:02d}/{anio} Q{quincena} de {self.cliente_nombre} (total {formatear_moneda(r['total'])})")
        except Exception as e:
            conn.rollback()
            messagebox.showerror("Error SQL", f"No se pudo guardar la quincena:\n{e}")
            return False
        finally:
            liberar_conexion(conn)

        # Mensaje flash
        try:
            self.frame_flash.place(relx=0.5, rely=0.95, anchor="s")
            self.frame_flash.lift()
            self.parent.update_idletasks()
            self.parent.after(1800, lambda: self.frame_flash.place_forget())
        except Exception:
            pass
        return True

    # ---------- PDF ----------
    def generar_pdf(self):
        if not REPORTLAB_DISPONIBLE:
            messagebox.showerror("Falta ReportLab", "No se pudo importar reportlab.\nInstale las dependencias con: python instalar_dependencias.py")
            return
        if self.registro_editando is None:
            if not messagebox.askyesno("Guardar primero",
                                       "Para generar el PDF primero se debe guardar la quincena.\n\n¿Desea guardarla ahora?"):
                return
            if not self.guardar_quincena():
                return
        else:
            # 🖨️ Si se agregaron deducciones u horas extras y se pulsa PDF
            #    sin guardar, el PDF saldría con la versión anterior.
            if not self.guardar_quincena():
                return
        try:
            ruta = self._generar_pdf_desde_registro(self.registro_editando)
        except Exception as e:
            messagebox.showerror("Error al generar el PDF", f"Ocurrió un error inesperado:\n{e}")
            return
        if ruta:
            abrir_documento(ruta)

    @con_letrero("Generando el PDF del cálculo…")
    def _generar_pdf_desde_registro(self, id_cob):
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showerror("Sin Conexión", "No se pudo conectar a la base de datos para generar el PDF.")
            return None
        try:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT id, id_cliente, cliente_nombre, cliente_ruc, anio, mes, quincena, plan_cobro,
                       cant_lunvie, cant_sabado, cant_domingo, cant_feriado, cant_festivo,
                       monto_base, monto_deducciones, total, notas, fecha_registro
                FROM cobranza_quincenas WHERE id=%s
            ''', (id_cob,))
            row = cursor.fetchone()
            if not row:
                messagebox.showerror("No Encontrado", "El registro de cobranza no existe.")
                return None
            (id_rec, id_cli, nom_cli, ruc_cli, anio, mes, quincena, plan,
             c_lunvie, c_sab, c_dom, c_fer, c_fest,
             m_base, m_ded, total, notas, fecha_reg) = row

            cursor.execute("SELECT fecha, categoria, feriado_nombre FROM cobranza_detalle_dias WHERE id_cobranza=%s ORDER BY fecha", (id_cob,))
            detalle = cursor.fetchall()

            cursor.execute('''
                SELECT unidad, precio_normal, precio_domingo, precio_feriado, horas_dia,
                       cant_normal, cant_domingo, cant_feriado,
                       ded_normal_h, ded_domingo_h, ded_feriado_h,
                       monto_normal, monto_domingo, monto_feriado,
                       monto_deducciones, subtotal
                FROM cobranza_quincena_unidades WHERE id_cobranza=%s ORDER BY id
            ''', (id_cob,))
            unidades = cursor.fetchall()

            cursor.execute('''
                SELECT COALESCE(zona, ''), distancia_desde, distancia_hasta, precio_normal,
                       precio_domingo, precio_feriado, precio_festivo,
                       viajes_normal, viajes_domingo, viajes_feriado, viajes_festivo,
                       ded_normal, ded_domingo, ded_feriado, ded_festivo,
                       monto_base, monto_deducciones, subtotal
                FROM cobranza_quincena_viajes WHERE id_cobranza=%s ORDER BY id
            ''', (id_cob,))
            todas_pdf = cursor.fetchall()
            # 🛣️ Solo lo que se calculó (zonas con viajes, deducciones o monto)
            viajes_pdf = []
            for fila in todas_pdf:
                try:
                    (zona, desde, hasta, pn, pd, pf, pfe, vn, vd, vf, vfe,
                     dn, dd, df, dfe, mb, md, sub) = fila
                except Exception:
                    continue
                if (float(vn or 0) or float(vd or 0) or float(vf or 0) or float(vfe or 0)
                        or float(dn or 0) or float(dd or 0) or float(df or 0) or float(dfe or 0)
                        or abs(float(mb or 0)) > 0.005 or abs(float(sub or 0)) > 0.005):
                    viajes_pdf.append(fila)

            # 🗓️ Traslados individuales CON FECHA (los que registra el asistente)
            traslados_pdf = []
            try:
                cursor.execute("""
                    SELECT fecha, COALESCE(zona, ''), COALESCE(vehiculo, ''),
                           COALESCE(categoria, ''), COALESCE(precio, 0), COALESCE(monto, 0),
                           COALESCE(cantidad, 0),
                           COALESCE(espera_pct, 0), COALESCE(espera_monto, 0)
                    FROM cobranza_viajes_detalle WHERE id_cobranza=%s ORDER BY fecha, id
                """, (id_cob,))
                traslados_pdf = cursor.fetchall()
            except Exception as e_tras:
                print("Aviso - traslados del PDF:", e_tras)

            # Asientos con fecha (deducciones y horas extras) — detalle uno por uno
            try:
                cursor.execute('''
                    SELECT plan, unidad, fecha, categoria, horas, minutos, cantidad,
                           distancia_desde, distancia_hasta, precio, motivo, monto, tipo
                    FROM cobranza_deducciones_detalle WHERE id_cobranza=%s
                    ORDER BY fecha ASC, id ASC
                ''', (id_cob,))
                asientos_pdf = cursor.fetchall()
            except Exception:
                try:
                    # Base de datos anterior sin la columna 'tipo'
                    cursor.execute('''
                        SELECT plan, unidad, fecha, categoria, horas, minutos, cantidad,
                               distancia_desde, distancia_hasta, precio, motivo, monto
                        FROM cobranza_deducciones_detalle WHERE id_cobranza=%s
                        ORDER BY fecha ASC, id ASC
                    ''', (id_cob,))
                    asientos_pdf = [tuple(r) + ("DEDUCCION",) for r in cursor.fetchall()]
                except Exception:
                    asientos_pdf = []

            # Orden definitivo: por FECHA de menor a mayor (sin fecha, al final).
            asientos_pdf = sorted(asientos_pdf, key=lambda f: clave_orden_fecha(f[2]))

            # Datos del cliente (actualizados)
            cliente_info = {"comercial": "", "contacto": "", "telefono": "", "direccion": ""}
            try:
                cursor.execute('''
                    SELECT COALESCE(razon_comercial,''), COALESCE(persona_contacto,''),
                           COALESCE(telefono,''), COALESCE(direccion_fiscal,'')
                    FROM clientes WHERE id=%s
                ''', (id_cli,))
                c_i = cursor.fetchone()
                if c_i:
                    cliente_info = {"comercial": c_i[0], "contacto": c_i[1], "telefono": c_i[2], "direccion": c_i[3]}
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo leer el registro:\n{e}")
            return None
        finally:
            liberar_conexion(conn)

        # Deducciones y horas extras por separado (cada una con su cuadro en el PDF)
        def _tipo_asiento(fila):
            try:
                return str(fila[12] or "DEDUCCION").upper()
            except Exception:
                return "DEDUCCION"

        # ⏱️ Tres bloques separados: deducciones, horas extras y HORAS DE FERIADO.
        #    Las de feriado YA están incluidas en el precio feriado (base), así que
        #    se detallan aparte: NO son deducción ni un extra que se suma.
        deducciones_pdf = [f for f in asientos_pdf if _tipo_asiento(f) == "DEDUCCION"]
        extras_pdf = [f for f in asientos_pdf if _tipo_asiento(f) == "EXTRA"]
        feriados_pdf = [f for f in asientos_pdf if _tipo_asiento(f) == "FERIADO"]
        # Horas y monto de horas extras por unidad (para el cuadro de cobro)
        extras_por_unidad_pdf = {}
        for fila in extras_pdf:
            nombre_u = str(fila[1] or "")
            horas_u, monto_u = extras_por_unidad_pdf.get(nombre_u, (0.0, 0.0))
            extras_por_unidad_pdf[nombre_u] = (
                horas_u + horas_de_asiento({"horas": fila[4], "minutos": fila[5]}),
                monto_u + float(fila[11] or 0))
        m_extras_pdf = sum(v[1] for v in extras_por_unidad_pdf.values())

        # 🗓️ Resumen de días por unidad para el plan Por Hora:
        #    UNIDAD | DÍAS NORMALES | DÍAS DOMINGO | (DÍAS FESTIVOS) | MONTO.
        #    Solo unidades con horas/día > 0 y días con monto > 0. Los días de
        #    FERIADO no se cuentan aquí; sus horas van al cuadro de extras.
        _cont_dias = {"normal": 0, "domingo": 0, "festivo": 0}
        if str(plan).strip() != "Por Punto o Viaje":
            for _f_d, _cat_d, _nombre_d in detalle:
                _cat_txt = str(_cat_d or "").lower()
                if _cat_txt in _cont_dias:
                    _cont_dias[_cat_txt] += 1
        filas_resumen_dias_pdf = []
        hay_festivos_resumen_dias_pdf = False
        if str(plan).strip() != "Por Punto o Viaje":
            for _fila_u in unidades:
                try:
                    _uni_txt = str(_fila_u[0] or "")
                    _pn = float(_fila_u[1] or 0)
                    _pd = float(_fila_u[2] or 0)
                    _pf = float(_fila_u[3] or 0)
                    _hd = float(_fila_u[4] or 0)
                except Exception:
                    continue
                if _hd <= 0:
                    continue
                _monto_n = monto_base_por_hora(1, _pn, _hd)
                _monto_d = monto_base_por_hora(1, _pd, _hd)
                _monto_f = monto_base_por_hora(1, _pf, _hd)
                _dias_n = _cont_dias["normal"] if _monto_n > 0.005 else 0
                _dias_d = _cont_dias["domingo"] if _monto_d > 0.005 else 0
                _dias_f = _cont_dias["festivo"] if _monto_f > 0.005 else 0
                if _dias_n == 0 and _dias_d == 0 and _dias_f == 0:
                    continue
                _monto_u = redondear_moneda(
                    _dias_n * _monto_n + _dias_d * _monto_d + _dias_f * _monto_f)
                filas_resumen_dias_pdf.append(
                    (_uni_txt, _dias_n, _dias_d, _dias_f, _monto_u))
                if _dias_f:
                    hay_festivos_resumen_dias_pdf = True

        config = _cargar_config_local()
        ruc_empresa = config.get("ruc_empresa", "")
        razon_empresa = config.get("razon_social_empresa", "")
        simbolo = config.get("simbolo_moneda", "S/.")

        # Carpeta de destino según la ESTRUCTURA:
        # Cálculos de cobranza/<Mes año>/<RUC>/<1ra|2da quincena>/
        carpeta_pdf = ""
        try:
            from app_paths import ruta_drive_configurada
            from estructura_archivos import ruta_para_registro
            _base_drive = os.path.expanduser(ruta_drive_configurada() or "")
            _id_cob = locals().get("id_cob")
            if _base_drive and os.path.isdir(_base_drive) and _id_cob:
                _ruta = ruta_para_registro("cobranza", "Cobranza.pdf", "cobranza_quincenas",
                                           _id_cob, _base_drive)
                if _ruta:
                    carpeta_pdf = os.path.dirname(_ruta)
        except Exception:
            carpeta_pdf = ""
        if not carpeta_pdf:
            carpeta_pdf = _carpeta_pdf()
        if not carpeta_pdf:
            try:
                from politica_almacenamiento import advertir
                advertir()
            except Exception:
                messagebox.showwarning("Almacenamiento bloqueado", "Este equipo no está autorizado a guardar archivos.")
            return
        # Si el PDF del mismo periodo ya está abierto en el visor (bloqueado),
        # se guarda una copia nueva con marca de tiempo para poder abrirla.
        # 🆔 El nombre incluye el ID del cálculo: dos quincenas del mismo
        #    cliente/periodo (o un recálculo) NO deben sobrescribirse entre sí.
        nombre_base = os.path.join(
            carpeta_pdf,
            f"Cobranza_{ruc_cli}_{anio:04d}-{mes:02d}_Q{quincena}_ID{id_cob}.pdf")
        if _archivo_bloqueado(nombre_base):
            nombre_archivo = os.path.join(
                carpeta_pdf,
                f"Cobranza_{ruc_cli}_{anio:04d}-{mes:02d}_Q{quincena}_ID{id_cob}_{datetime.now().strftime('%H%M%S')}.pdf")
            copia_generada = True
        else:
            nombre_archivo = nombre_base
            copia_generada = False

        # Red de seguridad: asegurar que la carpeta del PDF existe antes de guardar
        try:
            os.makedirs(os.path.dirname(nombre_archivo), exist_ok=True)
        except Exception:
            pass

        c = canvas.Canvas(nombre_archivo, pagesize=letter)
        ancho_pag = 612
        y = 760.0

        # 🏷️ Título según el plan: por punto se cobra por MES (no hay quincena)
        titulo_pdf = ("LIQUIDACIÓN DE SERVICIO"
                      if str(plan).strip() == "Por Punto o Viaje"
                      else "CÁLCULO DE COBRANZA QUINCENAL")

        # ---- Encabezado con logo ----
        ruta_logo = _obtener_logo_pdf()
        if ruta_logo and os.path.exists(ruta_logo):
            try:
                img = ImageReader(ruta_logo)
                w_orig, h_orig = img.getSize()
                alto = 70.0
                ancho = alto * (float(w_orig) / float(h_orig))
                c.drawImage(img, 40, y - alto, width=min(ancho, 160), height=alto)
                c.setFont("Helvetica-Bold", 15)
                c.setFillColorRGB(0.12, 0.32, 0.55)
                c.drawString(220, y - 25, titulo_pdf)
            except Exception:
                c.setFont("Helvetica-Bold", 15)
                c.setFillColorRGB(0.12, 0.32, 0.55)
                c.drawString(40, y - 25, titulo_pdf)
        else:
            c.setFont("Helvetica-Bold", 15)
            c.setFillColorRGB(0.12, 0.32, 0.55)
            c.drawString(40, y - 25, titulo_pdf)

        c.setFont("Helvetica-Bold", 10)
        c.setFillColorRGB(0, 0, 0)
        # La razón social se recorta si es muy larga: nunca debe montarse
        # encima del RUC que va alineado a la derecha.
        texto_ruc_emp = f"RUC: {ruc_empresa}" if ruc_empresa else ""
        ancho_ruc_emp = c.stringWidth(texto_ruc_emp, "Helvetica-Bold", 10) if texto_ruc_emp else 0.0
        if razon_empresa:
            ancho_disp = (572.0 - ancho_ruc_emp - 10.0) - 220.0
            c.drawString(220, y - 42, _recortar_texto(
                c, razon_empresa, max(ancho_disp, 60.0), "Helvetica-Bold", 10))
        if texto_ruc_emp:
            c.drawRightString(572, y - 42, texto_ruc_emp)
        c.setFont("Helvetica", 9)
        c.drawRightString(572, y - 57, f"Emisión: {datetime.now().strftime('%d/%m/%Y %H:%M')}")
        c.drawRightString(572, y - 69, f"N° Registro: {id_rec:04d}")
        y -= 80.0

        c.setLineWidth(1)
        c.line(40, y, 572, y)
        y -= 18.0

        # ---- Datos del cliente (nada se sale del margen de la hoja) ----
        MARGEN_DER = 572.0
        ANCHO_TOTAL = MARGEN_DER - 40.0     # 532 pt de ancho útil
        ANCHO_IZQ = 250.0
        ANCHO_DER = 265.0

        c.setFont("Helvetica-Bold", 11)
        c.drawString(40, y, "CLIENTE")
        c.setFont("Helvetica", 10)
        y_cli = y - 14.0

        # Razón Social: ancho completo, hasta 2 líneas
        for linea in _envolver_texto(c, f"Razón Social: {nom_cli}", ANCHO_TOTAL, max_lineas=2):
            c.drawString(40, y_cli, linea)
            y_cli -= 13.0

        # Razón Comercial: ancho completo, 1 línea
        if cliente_info["comercial"]:
            c.drawString(40, y_cli,
                         _envolver_texto(c, f"Razón Comercial: {cliente_info['comercial']}",
                                         ANCHO_TOTAL, max_lineas=1)[0])
            y_cli -= 13.0

        # Contacto (izquierda) y Teléfono (derecha) en la misma fila
        fila_usada = False
        if cliente_info["contacto"]:
            c.drawString(40, y_cli, _envolver_texto(
                c, f"Contacto: {cliente_info['contacto']}", ANCHO_IZQ, max_lineas=1)[0])
            fila_usada = True
        if cliente_info["telefono"]:
            c.drawRightString(MARGEN_DER, y_cli, _envolver_texto(
                c, f"Teléfono: {cliente_info['telefono']}", ANCHO_DER, max_lineas=1)[0])
            fila_usada = True
        if fila_usada:
            y_cli -= 13.0

        # RUC (izquierda)
        c.drawString(40, y_cli, f"RUC: {ruc_cli}")
        y_cli -= 13.0

        # DIRECCIÓN: en una línea propia, a todo el ancho de la hoja y
        # repartida hasta en 3 líneas, así las direcciones largas no se cortan.
        if cliente_info["direccion"]:
            for linea in _envolver_texto(c, f"Dirección: {cliente_info['direccion']}",
                                         ANCHO_TOTAL, max_lineas=3):
                c.drawString(40, y_cli, linea)
                y_cli -= 13.0

        # ---- Compactado automático: TODO el cálculo debe caber en UNA hoja ----
        # Se decide aquí (antes de dibujar el periodo y los cuadros) para poder
        # ajustar también los espacios entre secciones. Cada plan indica:
        # alto de fila, alto de encabezado, letra de las filas y los saltos
        # entre secciones; se usa el más holgado que todavía entre en la hoja.
        _PLANES_HOJA = (
            (15.0, 16.0, 8.0, 16.0, 24.0),   # normal
            (13.0, 15.0, 7.5, 15.0, 21.0),   # compacto
            (11.5, 14.0, 7.0, 14.0, 18.0),   # muy compacto
            (10.0, 13.0, 6.5, 12.0, 16.0),   # mínimo
            (8.4, 11.5, 6.0, 11.0, 14.0),    # cargado (muchos asientos)
        )
        filas_tablas = (len(filas_resumen_dias_pdf) + len(deducciones_pdf)
                        + len(extras_pdf) + len(feriados_pdf))
        if viajes_pdf:
            filas_tablas += len(viajes_pdf)
        # ---- Constantes de la tabla (alto de fila, letra y saltos) ----
        plan_hoja = _PLANES_HOJA[-1]
        for _plan in _PLANES_HOJA:
            # Filas + encabezados + títulos, subtotales, TOTAL y notas
            _extra_periodo = 0.0 if str(plan).strip() == "Por Punto o Viaje" else 13.0
            _y_tablas = (y_cli - 44.0 - _extra_periodo) - 2 * _plan[3] - _plan[4]
            _necesario = filas_tablas * _plan[0] + 4 * (_plan[1] + 14.0) + 165.0
            if _necesario <= (_y_tablas - 58.0):
                plan_hoja = _plan
                break
        (ALTO_FILA, ALTO_CAB, FUENTE_TABLA, SALTO_TITULO, SALTO_BLOQUE) = plan_hoja
        FUENTE_UNIDADES = FUENTE_TABLA + (1.0 if FUENTE_TABLA >= 7.5 else 0.0)
        BASE_TXT = ALTO_FILA / 2.0 + FUENTE_TABLA * 0.35
        BASE_CAB = ALTO_CAB / 2.0 + FUENTE_TABLA * 0.35
        LINEA_FILA = ALTO_FILA - 1.0            # separador gris entre filas
        SALTO_FIN_TABLA = BASE_TXT + 14.0       # tras el total de una tabla
        SALTO_SECCION = 15.0 + BASE_TXT - ALTO_FILA   # antes del título siguiente
        listo_layout = True

        # ---- Periodo (debajo del bloque del cliente) ----
        y_cli -= 4.0
        c.setFont("Helvetica-Bold", 11)
        c.drawString(40, y_cli, "PERIODO")
        c.setFont("Helvetica", 10)
        if str(plan).strip() == "Por Punto o Viaje":
            # 🗓️ Por punto se cobra por MES: no se menciona la quincena
            periodo_txt = f"{NOMBRES_MESES[mes-1]} {anio}"
        else:
            periodo_txt = (f"{NOMBRES_MESES[mes-1]} {anio} — "
                           f"Quincena {'1ª (1 al 15)' if quincena == 1 else '2ª (16 al fin)'}")
        c.drawString(40, y_cli - 13.0, _recortar_texto(c, periodo_txt, ANCHO_TOTAL, tam=10))
        if str(plan).strip() != "Por Punto o Viaje":
            _partes_conteo = [f"Días normales: {c_lunvie}",
                              f"Domingos: {c_dom}",
                              f"Feriados: {c_fer}"]
            if c_fest:
                _partes_conteo.append(f"Festivos: {c_fest}")
            c.drawString(40, y_cli - 26.0, "  ·  ".join(_partes_conteo))
            c.drawString(40, y_cli - 39.0, f"Plan de Cobro: {plan}")
            y = y_cli - 53.0
        else:
            c.drawString(40, y_cli - 26.0, f"Plan de Cobro: {plan}")
            y = y_cli - 40.0

        c.line(40, y, 572, y)
        y -= SALTO_TITULO

        y -= SALTO_BLOQUE

        if viajes_pdf:
            # 🧾 UN SOLO CUADRO: cada traslado con su fecha (o la zona si no hay detalle)
            c.setFont("Helvetica-Bold", 11)
            c.drawString(40, y, "DETALLE DE TRASLADOS")
            y -= SALTO_TITULO

            # filas: (fecha, zona, dia, cantidad, precio, monto)
            filas_pdf = []
            if traslados_pdf:
                for fila_t in traslados_pdf:
                    # (fecha, zona, vehiculo, categoria, precio, monto, cantidad)
                    (fecha_t, zona_t, vehiculo_t, cat_t, precio_t, monto_t) = fila_t[:6]
                    cant_t = float(fila_t[6]) if len(fila_t) > 6 and fila_t[6] else 0.0
                    espera_pct_t = float(fila_t[7]) if len(fila_t) > 7 and fila_t[7] else 0.0
                    espera_t = float(fila_t[8]) if len(fila_t) > 8 and fila_t[8] else 0.0
                    monto_fila = float(monto_t or 0) or float(precio_t or 0)
                    # 🔹 Cantidad real del traslado (0.5 = medio viaje).
                    #    El precio guardado es la TARIFA de la zona: si el monto no coincide
                    #    con la tarifa, la cantidad se deduce del monto (registros antiguos).
                    precio_ref = float(precio_t or 0)
                    if precio_ref > 0 and abs(monto_fila - precio_ref) > 0.005:
                        cant_t = monto_fila / precio_ref
                        precio_unit = precio_ref
                    else:
                        cant_t = cant_t if cant_t > 0 else 1.0
                        precio_unit = (monto_fila / cant_t) if cant_t else precio_ref
                    cant_t = round(cant_t, 4) or 1.0
                    # etiqueta corta del día (Normal / Domingo / Feriado)
                    etiqueta_dia = {"normal": "Normal", "domingo": "Domingo",
                                    "feriado": "Feriado", "festivo": "Festivo"}.get(
                                        str(cat_t or "").lower())
                    if not etiqueta_dia:
                        texto_cat = str(cat_t or "").lower()
                        if "festivo" in texto_cat:
                            etiqueta_dia = "Festivo"
                        elif "feriado" in texto_cat:
                            etiqueta_dia = "Feriado"
                        elif "domingo" in texto_cat:
                            etiqueta_dia = "Domingo"
                        else:
                            etiqueta_dia = "Normal"
                    filas_pdf.append((str(fecha_t or ""), str(zona_t or ""),
                                      etiqueta_dia,
                                      cant_t, round(precio_unit, 2), monto_fila,
                                      espera_pct_t, espera_t))
            else:
                for v in viajes_pdf:
                    (zona, desde, hasta, pn, pd, pf, pfe, vn, vd, vf, vfe,
                     dn, dd, df, dfe, mb, md, sub) = v
                    nombre = _etiqueta_rango({"nombre": zona, "desde": desde, "hasta": hasta})
                    for clave, etiqueta_dia, precio in (("normal", "Normal", pn),
                                                        ("domingo", "Domingo", pd),
                                                        ("feriado", "Feriado", pf),
                                                        ("festivo", "Festivo", pfe)):
                        cant = {"normal": vn, "domingo": vd, "feriado": vf,
                                "festivo": vfe}[clave]
                        cant = float(cant or 0)
                        if cant:
                            filas_pdf.append(("", nombre, etiqueta_dia, cant,
                                              float(precio or 0), cant * float(precio or 0),
                                              0.0, 0.0))

            # 🚫 Columnas sin datos no se imprimen
            hay_fecha = any(f[0] for f in filas_pdf)
            hay_precio = any(abs(f[4]) > 0.005 for f in filas_pdf)
            hay_espera = any(len(f) > 7 and abs(f[7]) > 0.005 for f in filas_pdf)
            columnas = []
            if hay_fecha:
                columnas.append(("F. SERVICIO", 74))    # fecha del servicio (abreviada)
            columnas += [("ZONA", 118), ("DÍA", 62), ("CANT.", 40)]
            if hay_precio:
                columnas.append(("PRECIO", 55))
            if hay_espera:
                columnas.append(("ESPERA", 66))
            columnas.append(("MONTO", 75))

            xs = [40]
            for _titulo, _ancho in columnas:
                xs.append(xs[-1] + _ancho)
            ancho_tabla = sum(a for _t, a in columnas)
            cab = [t for t, _a in columnas]

            def _cabecera_filas():
                nonlocal y
                c.setFillColorRGB(0.9, 0.93, 0.97)
                c.rect(40, y - ALTO_CAB, ancho_tabla, ALTO_CAB, stroke=0, fill=1)
                c.setFillColorRGB(0, 0, 0)
                c.setFont("Helvetica-Bold", max(FUENTE_TABLA - 1.0, 5.5))
                for j, (_t, w) in enumerate(columnas):
                    c.drawCentredString(xs[j] + w / 2, y - BASE_CAB, cab[j])
                c.setFont("Helvetica", FUENTE_TABLA)
                y -= ALTO_CAB

            if y - (ALTO_CAB + ALTO_FILA) < 58.0:
                c.showPage()
                y = 750.0
            _cabecera_filas()
            total_tabla = 0.0
            for fila_f in filas_pdf:
                (fecha_f, zona_f, dia_f, cant_f, precio_f, monto_f) = fila_f[:6]
                espera_pct_f = float(fila_f[6]) if len(fila_f) > 6 and fila_f[6] else 0.0
                espera_f = float(fila_f[7]) if len(fila_f) > 7 and fila_f[7] else 0.0
                if y - ALTO_FILA < 58.0:
                    c.showPage()
                    y = 750.0
                    _cabecera_filas()
                total_tabla += float(monto_f or 0) + espera_f
                c.setFillColorRGB(0, 0, 0)
                col = 0
                if hay_fecha:
                    c.drawString(xs[col] + 3, y - BASE_TXT, _recortar_texto(
                        c, fecha_f, columnas[col][1] - 6, "Helvetica", FUENTE_TABLA))
                    col += 1
                c.drawString(xs[col] + 3, y - BASE_TXT, _recortar_texto(
                    c, zona_f, columnas[col][1] - 6, "Helvetica", FUENTE_TABLA))
                col += 1
                c.drawCentredString(xs[col] + columnas[col][1] / 2, y - BASE_TXT,
                                    _recortar_texto(c, dia_f, columnas[col][1] - 4,
                                                    "Helvetica", FUENTE_TABLA))
                col += 1
                c.drawCentredString(xs[col] + columnas[col][1] / 2, y - BASE_TXT,
                                    _num_o_vacio(cant_f, False))
                col += 1
                if hay_precio:
                    c.drawCentredString(xs[col] + columnas[col][1] / 2, y - BASE_TXT,
                                        _num_o_vacio(precio_f))
                    col += 1
                if hay_espera:
                    c.drawCentredString(xs[col] + columnas[col][1] / 2, y - BASE_TXT, _recortar_texto(
                        c, ("%g%% %s" % (espera_pct_f, _num_o_vacio(espera_f)))
                        if espera_f > 0.005 else "—",
                        columnas[col][1] - 4, "Helvetica", FUENTE_TABLA))
                    col += 1
                # 🧾 El MONTO de la fila incluye el sobrecargo por espera (la columna ESPERA lo detalla)
                c.drawCentredString(xs[col] + columnas[col][1] / 2, y - BASE_TXT, _recortar_texto(
                    c, ("%s %s" % (simbolo, _num_o_vacio(float(monto_f or 0) + espera_f))),
                    columnas[col][1] - 4, "Helvetica", FUENTE_TABLA))
                c.setStrokeColorRGB(0.85, 0.85, 0.85)
                c.line(40, y - LINEA_FILA, 40 + ancho_tabla, y - LINEA_FILA)
                y -= ALTO_FILA
            c.setStrokeColorRGB(0, 0, 0)
            c.setLineWidth(1)
            c.line(40, y + 1 - (72.0 / 25.4), 40 + ancho_tabla,
                   y + 1 - (72.0 / 25.4))
            y -= 8.0 + (72.0 / 25.4)

            # 🧮 Cantidades por tarifa y totales calculados de esta misma tabla
            tot_norm = sum(f[3] for f in filas_pdf if f[2] == "Normal")
            tot_dom = sum(f[3] for f in filas_pdf if f[2] == "Domingo")
            tot_fer = sum(f[3] for f in filas_pdf if f[2] == "Feriado")
            total_viajes = tot_norm + tot_dom + tot_fer
            c.setFont("Helvetica-Bold", 10)
            partes = []
            if tot_norm:
                partes.append("Normal %g" % tot_norm)
            if tot_dom:
                partes.append("Domingo %g" % tot_dom)
            if tot_fer:
                partes.append("Feriado %g" % tot_fer)
            partes.append("TOTAL %g" % total_viajes)
            c.drawString(42, y - BASE_TXT, "VIAJES: " + "  ·  ".join(partes))
            y -= ALTO_FILA
            c.drawString(42, y - BASE_TXT, "")
            _monto_col = len(columnas) - 1
            _monto_cx = xs[_monto_col] + columnas[_monto_col][1] / 2
            c.drawCentredString(_monto_cx, y - BASE_TXT,
                                f"{simbolo} {formatear_numero(round(total_tabla, 2))}")
            y -= ALTO_FILA
            monto_ded_calc = float(m_ded or 0)
            if abs(monto_ded_calc) > 0.005:
                c.drawString(42, y - BASE_TXT, "TOTAL NO REALIZADOS (DEDUCCIÓN)")
                c.drawCentredString(_monto_cx, y - BASE_TXT,
                                    f"- {simbolo} {formatear_numero(round(monto_ded_calc, 2))}")
                y -= ALTO_FILA
            # ✅ Los totales del documento se recalculan con esta misma tabla
            total = max(0.0, total_tabla - monto_ded_calc)
            m_base = total_tabla
            y -= SALTO_SECCION
        else:
            # ---- Resumen de días por unidad ----
            # UNIDAD | DÍAS NORMALES | DÍAS DOMINGO | (DÍAS FESTIVOS) | MONTO
            c.setFont("Helvetica-Bold", 11)
            c.drawString(40, y, "DETALLE DE DÍAS DE LA QUINCENA")
            y -= ALTO_CAB
            if hay_festivos_resumen_dias_pdf:
                cols_d = [220, 78, 78, 78, 78]
                cab_d = ["UNIDAD", "DÍAS NORMALES", "DÍAS DOMINGO",
                         "DÍAS FESTIVOS", "MONTO"]
            else:
                cols_d = [250, 92, 92, 98]
                cab_d = ["UNIDAD", "DÍAS NORMALES", "DÍAS DOMINGO", "MONTO"]
            xs_d = [40]
            for w in cols_d:
                xs_d.append(xs_d[-1] + w)
            ancho_tabla = sum(cols_d)
            _col_monto = len(cols_d) - 1

            def _cabecera_dias():
                nonlocal y
                c.setFillColorRGB(0.9, 0.93, 0.97)
                c.rect(40, y - ALTO_CAB, ancho_tabla, ALTO_CAB, stroke=0, fill=1)
                c.setFillColorRGB(0, 0, 0)
                c.setFont("Helvetica-Bold", FUENTE_TABLA)
                for j, (w, txt) in enumerate(zip(cols_d, cab_d)):
                    c.drawCentredString(xs_d[j] + w / 2, y - BASE_CAB, txt)
                c.setFont("Helvetica", FUENTE_TABLA)
                y -= ALTO_CAB

            if y - (ALTO_CAB + ALTO_FILA) < 58.0:
                c.showPage()
                y = 750.0
            _cabecera_dias()
            for _uni_f, _dias_n, _dias_d, _dias_f, _monto_u in filas_resumen_dias_pdf:
                if y - ALTO_FILA < 58.0:
                    c.showPage()
                    y = 750.0
                    _cabecera_dias()
                c.setFillColorRGB(0, 0, 0)
                texto_uni, tam_uni = _fuente_ajustada(
                    c, _uni_f, cols_d[0] - 6, "Helvetica", FUENTE_TABLA, 6.0)
                c.setFont("Helvetica", tam_uni)
                c.drawString(xs_d[0] + 3, y - BASE_TXT, texto_uni)
                c.setFont("Helvetica", FUENTE_TABLA)
                c.drawCentredString(xs_d[1] + cols_d[1] / 2, y - BASE_TXT, str(_dias_n))
                c.drawCentredString(xs_d[2] + cols_d[2] / 2, y - BASE_TXT, str(_dias_d))
                if hay_festivos_resumen_dias_pdf:
                    c.drawCentredString(xs_d[3] + cols_d[3] / 2, y - BASE_TXT, str(_dias_f))
                c.drawCentredString(xs_d[_col_monto] + cols_d[_col_monto] / 2,
                                    y - BASE_TXT,
                                    f"{simbolo} {formatear_numero(round(_monto_u, 2))}")
                c.setStrokeColorRGB(0.85, 0.85, 0.85)
                c.line(40, y - LINEA_FILA, 40 + ancho_tabla, y - LINEA_FILA)
                y -= ALTO_FILA
            # Línea final del cuadro (bajada 1 mm) y TOTAL debajo de la línea,
            # igual que los demás cuadros.
            c.setStrokeColorRGB(0, 0, 0)
            c.setLineWidth(1)
            _linea_final_y = y + 1 - (72.0 / 25.4)
            c.line(40, _linea_final_y, 40 + ancho_tabla, _linea_final_y)
            _total_n = sum(int(_r[1]) for _r in filas_resumen_dias_pdf)
            _total_d = sum(int(_r[2]) for _r in filas_resumen_dias_pdf)
            _total_f = sum(int(_r[3]) for _r in filas_resumen_dias_pdf)
            _total_dia_pdf = redondear_moneda(
                sum(float(_r[4] or 0) for _r in filas_resumen_dias_pdf))
            _y_total_dia = _linea_final_y - (BASE_TXT + 2.0)
            c.setFillColorRGB(0, 0, 0)
            c.setFont("Helvetica-Bold", min(max(FUENTE_TABLA + 1.5, 7.5), 10.0))
            c.drawString(42, _y_total_dia, "TOTAL")
            c.drawCentredString(xs_d[1] + cols_d[1] / 2, _y_total_dia, str(_total_n))
            c.drawCentredString(xs_d[2] + cols_d[2] / 2, _y_total_dia, str(_total_d))
            if hay_festivos_resumen_dias_pdf:
                c.drawCentredString(xs_d[3] + cols_d[3] / 2, _y_total_dia, str(_total_f))
            c.drawCentredString(xs_d[_col_monto] + cols_d[_col_monto] / 2,
                                _y_total_dia,
                                f"{simbolo} {formatear_numero(round(_total_dia_pdf, 2))}")
            y = _y_total_dia - (2.0 * SALTO_FIN_TABLA)

        # ---- Asientos con fecha: deducciones y horas extras (uno por uno) ----
        es_viaje_pdf = (plan == "Por Punto o Viaje")

        def _tabla_asientos(titulo, filas, etiqueta_total, signo, monto_declarado=None):
            """Dibuja una tabla de asientos con fecha; devuelve la suma de montos."""
            nonlocal y
            if not filas:
                return 0.0
            # Solo se pasa a otra hoja si la tabla de verdad no entra aquí
            # (el cálculo ya viene compactado para caber en una sola hoja).
            if y - (ALTO_CAB + len(filas) * ALTO_FILA + 50.0) < 58.0:
                c.showPage()
                y = 750.0
            # Ancho total 532 pt (40 → 572): cada celda se recorta a su columna
            # para que ningún dato se monte sobre el de al lado.
            cols_dd = [62, 168, 46, 62, 110, 84]
            xs_dd = [40]
            for w in cols_dd:
                xs_dd.append(xs_dd[-1] + w)
            ancho_dd = sum(cols_dd)
            cab_dd = ["FECHA", "UNIDAD / DISTANCIA", "TIPO",
                      "CANT." if es_viaje_pdf else "TIEMPO", "MOTIVO", "MONTO"]

            def _cabecera():
                nonlocal y
                c.setFillColorRGB(0.9, 0.93, 0.97)
                c.rect(40, y - ALTO_CAB, ancho_dd, ALTO_CAB, stroke=0, fill=1)
                c.setFillColorRGB(0, 0, 0)
                c.setFont("Helvetica-Bold", max(FUENTE_TABLA - 0.5, 5.5))
                for j, (w, txt) in enumerate(zip(cols_dd, cab_dd)):
                    c.drawCentredString(xs_dd[j] + w / 2, y - BASE_CAB, txt)
                y -= ALTO_CAB
                c.setFont("Helvetica", FUENTE_TABLA)

            c.setFillColorRGB(0, 0, 0)
            c.setFont("Helvetica-Bold", 11)
            c.drawString(40, y, titulo)
            y -= ALTO_CAB
            _cabecera()
            total_asientos = 0.0
            for (plan_d, unidad_d, fecha_d, cat_d, horas_d, min_d, cant_d,
                 desde_d, hasta_d, precio_d, motivo_d, monto_d, tipo_d) in filas:
                if y - ALTO_FILA < 58.0:
                    c.showPage()
                    y = 750.0
                    _cabecera()
                try:
                    cant_v = float(cant_d or 0) if es_viaje_pdf else horas_de_asiento(
                        {"horas": horas_d, "minutos": min_d})
                except Exception:
                    cant_v = 0.0
                monto_v = float(monto_d or 0)
                total_asientos += monto_v
                c.setFillColorRGB(0, 0, 0)
                c.drawCentredString(xs_dd[0] + cols_dd[0] / 2, y - BASE_TXT,
                                    fecha_para_pdf(fecha_d))
                texto_uni_d, tam_uni_d = _fuente_ajustada(
                    c, str(unidad_d or ""), cols_dd[1] - 6, "Helvetica", FUENTE_TABLA, 6.0)
                c.setFont("Helvetica", tam_uni_d)
                c.drawString(xs_dd[1] + 3, y - BASE_TXT, texto_uni_d)
                c.setFont("Helvetica", FUENTE_TABLA)
                c.drawCentredString(xs_dd[2] + cols_dd[2] / 2, y - BASE_TXT, _recortar_texto(
                    c, str(ETIQUETAS_CORTAS.get(cat_d, cat_d) or ""), cols_dd[2] - 4,
                    "Helvetica", FUENTE_TABLA))
                # El tiempo se escribe en horas y minutos ('10 min', '1 h 30 min');
                # en el plan por viaje se muestra la cantidad de viajes con 2 decimales.
                c.drawCentredString(xs_dd[3] + cols_dd[3] / 2, y - BASE_TXT,
                                    numero_2_decimales(cant_v) if es_viaje_pdf
                                    else formato_horas_minutos(cant_v))
                texto_mot, tam_mot = _fuente_ajustada(
                    c, str(motivo_d or ""), cols_dd[4] - 6, "Helvetica", FUENTE_TABLA, 6.0)
                c.setFont("Helvetica", tam_mot)
                c.drawString(xs_dd[4] + 3, y - BASE_TXT, texto_mot)
                c.setFont("Helvetica", FUENTE_TABLA)
                c.drawCentredString(xs_dd[5] + cols_dd[5] / 2, y - BASE_TXT,
                                    f"{simbolo} {formatear_numero(round(monto_v, 2))}")
                c.setStrokeColorRGB(0.85, 0.85, 0.85)
                c.line(40, y - LINEA_FILA, 40 + ancho_dd, y - LINEA_FILA)
                y -= ALTO_FILA
            c.setStrokeColorRGB(0, 0, 0)
            c.setLineWidth(1)
            _mm_pt = 72.0 / 25.4
            c.line(40, y + 1 - _mm_pt, 40 + ancho_dd, y + 1 - _mm_pt)
            total_asientos = round(total_asientos, 2)
            c.setFont("Helvetica-Bold", 10)
            c.drawString(42, y - BASE_TXT - 1.0 - _mm_pt, etiqueta_total)
            c.drawCentredString(xs_dd[5] + cols_dd[5] / 2,
                                y - BASE_TXT - 1.0 - _mm_pt,
                                f"{signo}{simbolo} {formatear_numero(total_asientos)}")
            y -= SALTO_FIN_TABLA + _mm_pt
            if monto_declarado is not None:
                diferencia_ded = round(float(monto_declarado) - total_asientos, 2)
                if abs(diferencia_ded) > 0.009:
                    c.setFont("Helvetica", 8)
                    c.setFillColorRGB(0.4, 0.4, 0.4)
                    c.drawString(42, y - BASE_TXT + 1.0,
                                 "Diferencia por redondeo (deducción calculada − suma de asientos): "
                                 f"{simbolo} {formatear_numero(diferencia_ded)}")
                    c.setFillColorRGB(0, 0, 0)
                    y -= ALTO_FILA - 3.0
            y -= SALTO_FIN_TABLA
            return total_asientos

        _tabla_asientos("DETALLE DE DEDUCCIONES REGISTRADAS (ASIENTOS CON FECHA)",
                        deducciones_pdf, "TOTAL ASIENTOS DE DEDUCCIÓN", "- ", float(m_ded or 0))
        # 🎌 El cuadro de feriado va unido al de horas extras: el TIPO de cada
        #    fila indica Normal/Domingo/Feriado y el total suma ambos.
        def _clave_fecha_orden_pdf(_valor):
            try:
                return (0, datetime.strptime(fecha_para_pdf(_valor), "%d/%m/%Y").date())
            except Exception:
                return (1, datetime.max.date())
        _extras_y_feriado = sorted(extras_pdf + feriados_pdf,
                                   key=lambda _f: _clave_fecha_orden_pdf(_f[2]))
        _tabla_asientos("DETALLE DE HORAS EXTRAS Y FERIADO (ASIENTOS CON FECHA)",
                        _extras_y_feriado, "TOTAL HORAS EXTRAS", "+ ")

        # ---- Resumen de deducciones y horas extras ----
        # Se imprime siempre, aunque sea S/ 0,00, para que el PDF deje claro
        # qué se descontó y qué se agregó antes del total.
        # 🎌 En el plan Por Hora las horas de feriado se presentan dentro del
        #    cuadro de horas extras: la base del PDF queda solo con días
        #    normales/domingo/festivo y el total de extras suma extras + feriado.
        feriado_total_pdf = redondear_moneda(
            sum(float(_f[11] or 0) for _f in feriados_pdf))
        total_extras_pdf = redondear_moneda(
            float(m_extras_pdf or 0) + feriado_total_pdf)
        base_pdf = redondear_moneda(float(m_base or 0))
        if not es_viaje_pdf:
            base_pdf = redondear_moneda(base_pdf - feriado_total_pdf)
        if y < 105.0:
            c.showPage()
            y = 750.0
        c.setFont("Helvetica-Bold", 9)
        c.setFillColorRGB(0.25, 0.25, 0.25)
        c.drawString(40, y, "RESUMEN DE DEDUCCIONES Y HORAS EXTRAS")
        c.setFont("Helvetica", 8.5)
        c.drawString(40, y - 11.0,
                     "Base: %s %s    ·    Deducciones: -%s %s    ·    Horas extras: +%s %s"
                     % (simbolo, formatear_numero(round(base_pdf, 2)),
                        simbolo, formatear_numero(round(float(m_ded or 0), 2)),
                        simbolo, formatear_numero(round(float(m_extras_pdf or 0), 2))))
        if not es_viaje_pdf:
            c.drawString(40, y - 22.0,
                         "Feriado: +%s %s    ·    Total horas extras: +%s %s"
                         % (simbolo, formatear_numero(round(feriado_total_pdf, 2)),
                            simbolo, formatear_numero(round(total_extras_pdf, 2))))
        c.setFillColorRGB(0, 0, 0)
        y -= (33.0 if not es_viaje_pdf else 22.0)

        # ---- Total ----
        c.setFillColorRGB(0.9, 0.97, 0.93)
        c.rect(40, y - 20, 420, 20, stroke=0, fill=1)
        c.setFillColorRGB(0, 0, 0)
        c.setFont("Helvetica-Bold", 13)
        c.drawString(48, y - 14, "TOTAL A COBRAR")
        c.drawRightString(460, y - 14, f"{simbolo} {formatear_numero(round(float(total or 0), 2))}")
        y -= 30.0

        # Las notas se dibujan mientras quede sitio: nunca sobre el pie de página.
        if notas and y > 58:
            c.setFont("Helvetica-Bold", 10)
            c.drawString(40, y, "NOTAS:")
            c.setFont("Helvetica", 9)
            for linea in str(notas).split("\n"):
                if y < 54:      # no invadir el pie de página
                    break
                c.drawString(80, y, linea[:95])
                y -= 12.0
            y -= 10.0

        # (Sin firmas: el documento ya no lleva líneas de firma)

        c.setFont("Helvetica", 8)
        c.setFillColorRGB(0.4, 0.4, 0.4)
        c.drawCentredString(306, 40, _recortar_texto(
            c, f"Documento generado por el Sistema de Control de Flota Automotriz — {datetime.now().strftime('%d/%m/%Y %H:%M')}",
            520, "Helvetica", 8))
        c.drawCentredString(306, 30, _recortar_texto(
            c, f"Registro N° {id_rec:04d} — {periodo_txt} — Cliente: {nom_cli}", 520, "Helvetica", 8))

        try:
            c.save()
        except PermissionError:
            messagebox.showerror(
                "No se pudo guardar el PDF",
                f"No se pudo escribir el archivo PDF.\n\n"
                f"Puede estar abierto en el visor o la carpeta no permite escritura.\n"
                f"Ciérralo en el visor y verifica la carpeta, e inténtalo de nuevo.\n\n"
                f"Archivo: {nombre_archivo}")
            return None
        except Exception as e:
            messagebox.showerror("Error al generar el PDF", f"Ocurrió un error inesperado:\n{e}")
            return None

        if copia_generada:
            messagebox.showinfo(
                "PDF generado",
                f"El PDF anterior estaba abierto en el visor, por lo que se guardó una copia nueva:\n\n{os.path.basename(nombre_archivo)}")

        # Actualizar ruta del PDF en el registro
        conn2 = conectar_db(silencioso=True)
        if conn2:
            try:
                cur2 = conn2.cursor()
                cur2.execute("UPDATE cobranza_quincenas SET pdf_ruta=%s WHERE id=%s", (ruta_para_guardar(nombre_archivo), id_cob))
                conn2.commit()
                cur2.close()
            except Exception:
                pass
            finally:
                liberar_conexion(conn2)
        return nombre_archivo

    # ---------- ASISTENTE PASO A PASO ----------
    # =====================================================================
    # ⏱️ HORAS POR FERIADO (cada feriado puede tener sus propias horas)
    # =====================================================================
    def categoria_de_fecha(self, fecha):
        """Tipo de día (normal/domingo/feriado) de una fecha concreta."""
        for d in (self.dias or []):
            if d.get("fecha") == fecha:
                return str(d.get("categoria") or "normal")
        try:
            return clasificar_dia(fecha, self.feriados or {}, self.festivos or {})
        except Exception:
            return "normal"

    def horas_feriado_de_extras(self, asientos):
        """Horas de FERIADO registradas como HORAS EXTRAS (solo esas se facturan).

        Solo cuentan las horas extras cuyo «Tipo de día» sea Feriado (elegido a
        mano) o cuya fecha esté marcada como feriado en la quincena. El calendario
        de feriados ya no interviene.
        """
        total = 0.0
        for a in (asientos or []):
            try:
                if str(a.get("categoria") or "normal") == "feriado":
                    total += float(a.get("horas") or 0) + float(a.get("minutos") or 0) / 60.0
                    continue
                fecha = a.get("fecha")
                if not fecha:
                    continue
                if self.categoria_de_fecha(fecha) == "feriado":
                    total += float(a.get("horas") or 0) + float(a.get("minutos") or 0) / 60.0
            except Exception:
                continue
        return round(total, 3)

    def feriados_marcados(self):
        """Fechas marcadas como feriado en la quincena: [{'fecha', 'dia', 'texto'}]."""
        lista = []
        for d in (self.dias or []):
            try:
                if str(d.get("categoria", "")).lower() != "feriado":
                    continue
                fecha = str(d.get("fecha", ""))
                if fecha:
                    lista.append({"fecha": fecha, "dia": str(d.get("dia", "")),
                                  "texto": str(d.get("texto") or d.get("etiqueta") or fecha)})
            except Exception:
                continue
        return lista

    def horas_de_feriado(self, fecha, horas_dia=8.0, unidad=""):
        """Horas de un feriado, para un vehículo concreto (o las 'Horas/Día').

        Acepta los dos formatos guardados:
          {"2026-10-08": 6}                     -> 6 para todos los vehículos
          {"2026-10-08": {"ABC-123": 6}}          -> 6 solo para ese vehículo
        """
        valor = (getattr(self, "horas_feriado", {}) or {}).get(str(fecha))
        if valor is None:
            return float(horas_dia or 0)
        if isinstance(valor, dict):
            clave = str(unidad or "")
            if clave in valor:
                valor = valor[clave]
            elif not clave and len(valor) == 1:
                valor = list(valor.values())[0]      # un solo vehículo: se usa ese
            else:
                return float(horas_dia or 0)
        try:
            return float(valor)
        except Exception:
            return float(horas_dia or 0)

    def horas_feriados_suma(self, horas_dia=8.0, unidad=""):
        """Suma de horas de TODOS los feriados marcados, para un vehículo."""
        return round(sum(self.horas_de_feriado(f["fecha"], horas_dia, unidad)
                         for f in self.feriados_marcados()), 3)

    def vehiculos_para_horas(self):
        """Vehículos/unidades del cálculo (para el desplegable de horas por feriado)."""
        lista = []
        for u in (getattr(self, "unidades", None) or []):
            nombre = str(u.get("unidad") or u.get("placa") or "").strip()
            if nombre and nombre not in lista:
                lista.append(nombre)
        return lista

    def abrir_horas_feriado(self):
        """Ventana para poner las horas trabajadas en cada feriado de la quincena."""
        feriados = self.feriados_marcados()
        if not feriados:
            return messagebox.showinfo(
                "Horas por feriado",
                "En esta quincena no hay feriados marcados.\n\n"
                "Marque los feriados en la tabla de días (botón «🎌 Marcar/Desmarcar Feriado») "
                "y vuelva a abrir esta ventana.", parent=self.winfo_toplevel())
        familia = globals().get("familia_fuente", "Arial")
        v = ctk.CTkToplevel(self.winfo_toplevel())
        v.title("Horas trabajadas en cada feriado")
        v.geometry("620x560")
        v.transient(self.winfo_toplevel())
        try:
            v.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(v, text="⏱️ HORAS TRABAJADAS EN CADA FERIADO", font=(familia, 15, "bold"),
                     text_color="#1f538d").pack(pady=(12, 2))
        ctk.CTkLabel(v, text="Elija el VEHÍCULO y ponga las horas de cada feriado (si lo deja vacío se usan "
                             "las «Horas/Día» de ese vehículo). Se aplican a su precio de feriado.",
                     font=(familia, 11), text_color="gray", wraplength=560,
                     justify="left").pack(pady=(0, 8), padx=14)

        marco = ctk.CTkScrollableFrame(v, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=12, pady=(0, 6))
        vehiculos = self.vehiculos_para_horas() if hasattr(self, "vehiculos_para_horas") else []
        entradas = {}
        for f in feriados:
            fila = ctk.CTkFrame(marco, fg_color="#f7f9fb", corner_radius=8)
            fila.pack(fill="x", pady=4)
            ctk.CTkLabel(fila, text="🎌 %s" % (f["texto"] or f["fecha"]), font=(familia, 12, "bold"),
                         anchor="w").pack(side="left", padx=10, pady=8)
            ctk.CTkLabel(fila, text="Vehículo:", font=(familia, 11, "bold")).pack(side="left", padx=(10, 4))
            cmb = ctk.CTkComboBox(fila, values=(vehiculos or ["(sin unidades)"]), width=150, state="readonly")
            cmb.pack(side="left", pady=8)
            ctk.CTkLabel(fila, text="Horas:", font=(familia, 11, "bold")).pack(side="left", padx=(10, 4))
            e = ctk.CTkEntry(fila, width=80)
            e.pack(side="left", pady=8)
            actual = (getattr(self, "horas_feriado", {}) or {}).get(f["fecha"])
            if vehiculos:
                cmb.set(vehiculos[0])
            if isinstance(actual, dict) and actual:
                # Ya guardado por vehículo: se muestra el primero que tenga horas
                primero = next(iter(actual))
                if primero in vehiculos:
                    cmb.set(primero)
                e.insert(0, "%g" % float(actual.get(primero) or 0))
            elif actual not in (None, ""):
                try:
                    e.insert(0, "%g" % float(actual))
                except Exception:
                    pass
            entradas[f["fecha"]] = (cmb, e)

        def guardar():
            nuevas, errores = {}, []
            for fecha, (combo, entrada) in entradas.items():
                texto = entrada.get().strip().replace(",", ".")
                if not texto:
                    continue
                try:
                    valor = float(texto)
                except Exception:
                    errores.append(fecha)
                    continue
                if valor > 0:
                    vehiculo = str(combo.get() or "").strip()
                    nuevas.setdefault(fecha, {})[vehiculo] = valor
            self.horas_feriado = nuevas
            try:
                v.destroy()
            except Exception:
                pass
            if errores:
                messagebox.showwarning("Horas por feriado",
                                       "Estos feriados no tienen un número válido:\n" + ", ".join(errores),
                                       parent=self.winfo_toplevel())
            try:
                self._pintar_dias()
            except Exception:
                pass
            for nombre_metodo in ("actualizar_totales", "calcular", "actualizar_resumen"):
                metodo = getattr(self, nombre_metodo, None)
                if callable(metodo):
                    try:
                        metodo()
                    except Exception:
                        pass
                    break
            detalle = ", ".join("%s: %s" % (f, ", ".join("%s=%gh" % (v, h) for v, h in sorted(d.items())))
                                for f, d in sorted(nuevas.items()))
            messagebox.showinfo("Horas por feriado",
                                "Se guardaron las horas de %d feriado(s).%s"
                                % (len(nuevas), ("\n\n" + detalle) if detalle else ""),
                                parent=self.winfo_toplevel())

        barra = ctk.CTkFrame(v, fg_color="transparent")
        barra.pack(fill="x", padx=12, pady=(0, 12))
        ctk.CTkButton(barra, text="✅ Guardar horas", height=40, font=(familia, 13, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449", command=guardar).pack(
            side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(barra, text="⭯ Usar Horas/Día en todos", height=40, font=(familia, 12, "bold"),
                      fg_color="#7f8c8d", hover_color="#606b6b",
                      command=lambda: (setattr(self, "horas_feriado", {}), v.destroy())).pack(
            side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(barra, text="❌ Cancelar", height=40, font=(familia, 12, "bold"),
                      fg_color="#c0392b", hover_color="#96281b", command=v.destroy).pack(
            side="left", expand=True, fill="x", padx=(6, 0))
        return v

    def abrir_asistente(self, editar=False):
        """Abre el asistente paso a paso (con `editar=True` usa el registro cargado)."""
        if not editar:
            # Un asistente nuevo empieza un cálculo nuevo: así un registro que se
            # cargó antes no se actualiza por error al guardar.
            self.registro_editando = None
        try:
            ventana = AsistenteCobranza(self.parent, self, editar=editar)
            self._asistente_abierto = True

            def _al_cerrar(_evento=None):
                self._asistente_abierto = False

            try:
                ventana.bind("<Destroy>", _al_cerrar)
            except Exception:
                self._asistente_abierto = False
        except Exception as e:
            self._asistente_abierto = False
            messagebox.showerror("No se pudo abrir el asistente", str(e))

    # ---------- REGISTROS ----------
    def abrir_registros(self):
        VentanaRegistrosCobranza(self.parent, self)

    def _indice_rango_guardado(self, zona="", desde=0, hasta=0, precio=0):
        """Ubica el rango/zona de un traslado o deducción ya guardado.

        Primero por el NOMBRE de la zona (lo habitual). Si el registro es
        antiguo y no lo tiene, por las distancias y, cuando varias zonas
        comparten la misma distancia, por el precio (tarifa) del movimiento.
        """
        nombre = str(zona or "").strip().lower()
        if nombre:
            for i, rg in enumerate(self.rangos_viaje):
                if str(rg.get("nombre") or "").strip().lower() == nombre:
                    return i
        try:
            desde_f, hasta_f = float(desde or 0), float(hasta or 0)
        except Exception:
            desde_f, hasta_f = 0.0, 0.0
        candidatos = [i for i, rg in enumerate(self.rangos_viaje)
                      if abs(float(rg.get("distancia_desde", 0) or 0) - desde_f) < 0.001
                      and abs(float(rg.get("distancia_hasta", 0) or 0) - hasta_f) < 0.001]
        if not candidatos:
            return None
        if len(candidatos) == 1:
            return candidatos[0]
        precio_f = float(precio or 0)
        for i in candidatos:
            rg = self.rangos_viaje[i]
            if any(abs(float(rg.get(k) or 0) - precio_f) < 0.005
                   for k in ("precio_normal", "precio_domingo", "precio_feriado")):
                return i
        return candidatos[0]

    @con_letrero("Leyendo el registro de cobranza…")
    def cargar_registro(self, id_cob):
        """Carga un registro guardado de vuelta en el formulario (editar)."""
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showerror("Sin Conexión", "No se pudo conectar a la base de datos.")
            return False
        try:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT id, id_cliente, cliente_nombre, cliente_ruc, anio, mes, quincena, plan_cobro,
                       precio_normal, precio_domingo, precio_feriado,
                       cant_lunvie, cant_sabado, cant_domingo, cant_feriado,
                       ded_normal_h, ded_sabado_h, ded_domingo_h, ded_feriado_h,
                       monto_lunvie, monto_domingo, monto_feriado,
                       notas
                FROM cobranza_quincenas WHERE id=%s
            ''', (id_cob,))
            row = cursor.fetchone()
            if not row:
                messagebox.showerror("No Encontrado", "El registro no existe.")
                return False
            cursor.execute("SELECT fecha, categoria, feriado_nombre FROM cobranza_detalle_dias WHERE id_cobranza=%s ORDER BY fecha", (id_cob,))
            detalle = cursor.fetchall()
            cursor.execute('''
                SELECT unidad, precio_normal, precio_domingo, precio_feriado, horas_dia,
                       ded_normal_h, ded_domingo_h, ded_feriado_h
                FROM cobranza_quincena_unidades WHERE id_cobranza=%s ORDER BY id
            ''', (id_cob,))
            unidades_rows = cursor.fetchall()
            cursor.execute('''
                SELECT COALESCE(zona, ''), distancia_desde, distancia_hasta,
                       precio_normal, precio_domingo, precio_feriado, precio_festivo,
                       viajes_normal, viajes_domingo, viajes_feriado, viajes_festivo,
                       ded_normal, ded_domingo, ded_feriado, ded_festivo
                FROM cobranza_quincena_viajes WHERE id_cobranza=%s ORDER BY id
            ''', (id_cob,))
            viajes_rows = cursor.fetchall()
            cursor.execute('''
                SELECT fecha, vehiculo, categoria, distancia_desde, distancia_hasta, precio, monto,
                       COALESCE(espera_pct, 0), COALESCE(espera_monto, 0), COALESCE(zona, ''),
                       COALESCE(cantidad, 0)
                FROM cobranza_viajes_detalle WHERE id_cobranza=%s ORDER BY id
            ''', (id_cob,))
            viajes_detalle_rows = cursor.fetchall()
            # Asientos de deducción con fecha (horas/minutos por unidad o cantidad por rango)
            try:
                cursor.execute('''
                    SELECT plan, unidad, fecha, categoria, horas, minutos, cantidad,
                           distancia_desde, distancia_hasta, precio, motivo, monto, tipo
                    FROM cobranza_deducciones_detalle WHERE id_cobranza=%s
                    ORDER BY fecha ASC, id ASC
                ''', (id_cob,))
                deducciones_rows = cursor.fetchall()
            except Exception:
                deducciones_rows = []
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo cargar el registro:\n{e}")
            return False
        finally:
            liberar_conexion(conn)

        (id_rec, id_cli, nom_cli, ruc_cli, anio, mes, quincena, plan,
         p_normal, p_domingo, p_feriado, c_lunvie, c_sab, c_dom, c_fer,
         d_normal, d_sab, d_dom, d_fer,
         m_lunvie, m_domingo, m_feriado, notas) = row

        # Cliente
        self.cliente_id = id_cli
        self.cliente_nombre = nom_cli
        self.cliente_ruc = ruc_cli
        self.plan_cobro = plan if plan in PLANES else "Por Hora"
        try:
            seleccion = f"{ruc_cli} | {nom_cli}"
            if seleccion in self.combo_cliente.cget("values"):
                self.combo_cliente.set(seleccion)
            else:
                self.combo_cliente.configure(values=list(self.combo_cliente.cget("values")) + [seleccion])
                self.combo_cliente.set(seleccion)
            self.on_cliente_seleccionado(seleccion)
        except Exception:
            pass
        # Asegurar etiquetas del plan aunque el cliente no esté en la lista local
        self.lbl_plan.configure(text=self.plan_cobro)
        self.lbl_cliente_info.configure(text=f"{self.cliente_ruc} | {self.cliente_nombre}")
        self.aplicar_plan(self.plan_cobro)

        # Periodo
        try:
            self.combo_mes.set(f"{mes:02d} - {NOMBRES_MESES[mes-1]}")
            self.combo_anio.set(str(anio))
            self.combo_quincena.set("Primera (1 al 15)" if quincena == 1 else "Segunda (16 al fin)")
        except Exception:
            pass

        try:
            self.festivos = festivos_comerciales(anio)
        except Exception:
            pass
        # Días desde el detalle guardado
        self.dias = []
        for fecha_s, categoria, fer_nombre in detalle:
            try:
                dt = datetime.strptime(fecha_s, "%d/%m/%Y").date()
            except Exception:
                continue
            self.dias.append({"fecha": dt, "categoria": categoria if categoria in dict(CATEGORIAS) else "normal",
                              "feriado_nombre": fer_nombre or ""})
        for item in self.tabla_dias.get_children():
            self.tabla_dias.delete(item)
        for d in self.dias:
            etiqueta_cat = dict(CATEGORIAS)[d["categoria"]]
            nombre = (d["feriado_nombre"] if d["categoria"] in ("feriado", "festivo")
                      else "")
            self.tabla_dias.insert("", tk.END, values=(
                d["fecha"].strftime("%d/%m/%Y"),
                DIAS_SEMANA[d["fecha"].weekday()],
                etiqueta_cat,
                nombre,
            ))

        # Detalle según el plan: unidades (Por Hora) o viajes por distancia (Por Punto/Viaje)
        self.unidades = []
        self.rangos_viaje = []
        self.viajes_registrados = []
        self.deducciones_registradas = []
        if self.plan_cobro == "Por Punto o Viaje":
            for (zona_v, desde, hasta, pn, pd, pf, pfe, vn, vd, vf, vfe,
                 dn, dd, df, dfe) in viajes_rows:
                nombre_v = str(zona_v or "").strip()
                self.rangos_viaje.append({
                    "id": None,
                    # 🏷️ Se recupera el NOMBRE de la zona tal como se guardó:
                    #    sin esto, al editar el registro las zonas salían «—».
                    "nombre": nombre_v,
                    "es_zona": _es_nombre_de_zona(nombre_v),
                    "distancia_desde": float(desde or 0), "distancia_hasta": float(hasta or 0),
                    "precio_normal": float(pn or 0), "precio_domingo": float(pd or 0),
                    "precio_feriado": float(pf or 0),
                    "precio_festivo": float(pfe or 0),
                    # 🚚 Se conservan los medios viajes (1.5) que ya estaban guardados.
                    "viajes": {"normal": float(vn or 0), "domingo": float(vd or 0),
                               "feriado": float(vf or 0), "festivo": float(vfe or 0)},
                    "ded": {"normal": float(dn or 0), "domingo": float(dd or 0),
                            "feriado": float(df or 0), "festivo": float(dfe or 0)},
                })
            # Recupera los asientos de deducción con fecha (cantidad no realizada por rango)
            for (plan_d, unidad_d, fecha_s, cat_d, horas_d, min_d, cant_d,
                 desde_d, hasta_d, precio_d, motivo_d, monto_d, tipo_d) in deducciones_rows:
                if str(tipo_d or "DEDUCCION").upper() in ("EXTRA", "FERIADO"):
                    continue  # el plan por viajes no usa horas extras
                idx = self._indice_rango_guardado(unidad_d, desde_d, hasta_d, precio_d)
                if idx is None:
                    continue
                try:
                    fecha_dt = datetime.strptime(str(fecha_s), "%d/%m/%Y").date() if fecha_s else None
                except Exception:
                    fecha_dt = None
                cat = cat_d if cat_d in dict(CATEGORIAS) else "normal"
                cant = float(cant_d or 0)
                zona_d = str(self.rangos_viaje[idx].get("nombre") or "")
                # Las columnas del registro guardan cuadro + asientos: se descuentan aquí
                # porque los asientos se vuelven a sumar al recalcular.
                self.rangos_viaje[idx]["ded"][cat] = max(
                    0.0, float(self.rangos_viaje[idx]["ded"].get(cat, 0) or 0) - cant)
                self.deducciones_registradas.append({
                    "fecha": fecha_dt, "categoria": cat, "rango_idx": idx,
                    "cantidad": cant, "motivo": str(motivo_d or ""),
                    "precio": float(precio_d or 0), "monto": float(monto_d or 0),
                    "desde": float(desde_d or 0), "hasta": float(hasta_d or 0),
                    "zona": zona_d,
                })

            # Recupera los viajes individuales registrados (fecha, vehículo, tipo)
            for (fecha_s, vehiculo, categoria, desde, hasta, precio, monto,
                 espera_pct, espera_monto, zona_v, cant_v) in viajes_detalle_rows:
                zona_t = str(zona_v or "").strip()
                rango_idx = self._indice_rango_guardado(zona_t, desde, hasta, precio)
                if rango_idx is None:
                    continue
                try:
                    dt = datetime.strptime(fecha_s, "%d/%m/%Y").date()
                except Exception:
                    continue
                cant_v = float(cant_v or 0)
                precio_v = float(precio or 0)
                monto_v = float(monto or 0)
                if cant_v <= 0:
                    # Registros antiguos sin el dato de cantidad: se deduce del monto/tarifa.
                    if precio_v > 0 and monto_v > 0:
                        cant_v = round(monto_v / precio_v, 4)
                    else:
                        cant_v = 1.0
                self.viajes_registrados.append({
                    "fecha": dt, "categoria": categoria if categoria in dict(CATEGORIAS) else "normal",
                    "rango_idx": rango_idx, "vehiculo": str(vehiculo or ""),
                    "cantidad": cant_v,
                    "precio": precio_v, "monto": monto_v,
                    "desde": float(desde or 0), "hasta": float(hasta or 0),
                    "zona": zona_t or str(self.rangos_viaje[rango_idx].get("nombre") or ""),
                    "espera_pct": float(espera_pct or 0), "espera_monto": float(espera_monto or 0),
                })
            self.pintar_viajes()
            self._pintar_viajes_registrados()
            self._pintar_deducciones_registradas()
        else:
            if unidades_rows:
                for (uni, pn, pd, pf, hd, dn, dd, df) in unidades_rows:
                    self.unidades.append({
                        "id": None, "id_vehiculo": None, "unidad": str(uni or ""),
                        "precio_normal": float(pn or 0), "precio_domingo": float(pd or 0),
                        "precio_feriado": float(pf or 0), "horas_dia": float(hd or 0),
                        "ded": {"normal": [float(dn or 0), 0.0], "domingo": [float(dd or 0), 0.0],
                                "feriado": [float(df or 0), 0.0]},
                    })
            else:
                # Registro sin detalle por unidad: usar las unidades actuales configuradas
                # del cliente (vehículos, horas y precios) para poder visualizarlo/recargarlo.
                self.cargar_unidades_cliente()
                if not self.unidades:
                    # Respaldo: una unidad "Cliente" reconstruida con los montos del registro
                    # (precio efectivo diario = monto ÷ días de la categoría; horas/día 1 para
                    #  que el cálculo actual reproduzca el mismo total).
                    def _precio_efectivo(monto, cant):
                        try:
                            return float(monto or 0) / float(cant) if float(cant or 0) > 0 else 0.0
                        except Exception:
                            return 0.0
                    self.unidades.append({
                        "id": None, "id_vehiculo": None, "unidad": "Cliente",
                        "precio_normal": _precio_efectivo(m_lunvie, c_lunvie),
                        "precio_domingo": _precio_efectivo(m_domingo, c_dom),
                        "precio_feriado": _precio_efectivo(m_feriado, c_fer),
                        "horas_dia": 1.0,
                        "ded": {"normal": [float(d_normal or 0), 0.0], "domingo": [float(d_dom or 0), 0.0],
                                "feriado": [float(d_fer or 0), 0.0]},
                    })
            # Nombre actual de la unidad: si el chofer cambió en el padrón,
            # el registro histórico debe mostrar al chofer vigente.
            refrescar_etiquetas_unidades(self.unidades)
            # Asientos con fecha de cada unidad: deducciones y horas extras
            ded_por_unidad = {}
            extras_por_unidad = {}
            for (plan_d, unidad_d, fecha_s, cat_d, horas_d, min_d, cant_d,
                 desde_d, hasta_d, precio_d, motivo_d, monto_d, tipo_d) in deducciones_rows:
                try:
                    fecha_dt = datetime.strptime(str(fecha_s), "%d/%m/%Y").date() if fecha_s else None
                except Exception:
                    fecha_dt = None
                asiento = nuevo_asiento_deduccion(fecha_dt, cat_d, horas_d, min_d, 0.0, motivo_d)
                if str(tipo_d or "DEDUCCION").upper() in ("EXTRA", "FERIADO"):
                    extras_por_unidad.setdefault(str(unidad_d or ""), []).append(asiento)
                else:
                    ded_por_unidad.setdefault(str(unidad_d or ""), []).append(asiento)
            for u in self.unidades:
                nombre_u = str(u.get("unidad") or "")
                u.setdefault("ded_asientos", [])
                u.setdefault("extras_asientos", [])
                asientos_u = ded_por_unidad.get(nombre_u)
                if asientos_u:
                    u["ded_asientos"] = asientos_u
                    # Las horas guardadas ya incluyen los asientos: se recalculan desde
                    # el detalle para no contarlas dos veces.
                    u["ded"] = ded_agrupada_desde_asientos(asientos_u)
                if extras_por_unidad.get(nombre_u):
                    u["extras_asientos"] = extras_por_unidad[nombre_u]
            self.pintar_unidades()

        self.ent_notas.delete(0, tk.END)
        self.ent_notas.insert(0, str(notas or ""))

        self.registro_editando = id_rec
        self.recalcular()
        return True

    # ---------- LIMPIAR ----------
    def limpiar_formulario(self):
        self.cliente_id = None
        self.registro_editando = None
        self.dias = []
        self.feriados = {}
        self.unidades = []
        self.rangos_viaje = []
        self.viajes_registrados = []
        self.deducciones_registradas = []
        try:
            self.combo_cliente.set("— Seleccione un cliente —")
        except Exception:
            pass
        self.lbl_plan.configure(text="Por Hora")
        self.lbl_cliente_info.configure(text="")
        self.lbl_conteo.configure(text="")
        self.lbl_origen_feriados.configure(text="")
        self.lbl_sin_unidades.configure(text="")
        self.lbl_sin_viajes.configure(text="")
        self.lbl_dia_detectado.configure(text="")
        for item in self.tabla_dias.get_children():
            self.tabla_dias.delete(item)
        for item in self.tabla_unidades.get_children():
            self.tabla_unidades.delete(item)
        for item in self.tabla_viajes_reg.get_children():
            self.tabla_viajes_reg.delete(item)
        for item in self.tabla_ded_reg.get_children():
            self.tabla_ded_reg.delete(item)
        for w in self.frame_viajes_grid.winfo_children():
            w.destroy()
        self.ent_viajes = []
        self.ent_fecha_viaje.delete(0, tk.END)
        self.ent_fecha_ded.delete(0, tk.END)
        self.ent_cant_ded.delete(0, tk.END)
        self.ent_motivo_ded.delete(0, tk.END)
        self.lbl_dia_detectado_ded.configure(text="")
        self.lbl_total_ded.configure(text="TOTAL DEDUCCIONES REGISTRADAS: S/ 0,00")
        try:
            self.combo_vehiculo_viaje.set("— Seleccione vehículo —")
            self.lbl_total_viajes.configure(text="TOTAL VIAJES: S/ 0,00")
        except Exception:
            pass
        self.ent_notas.delete(0, tk.END)
        self.aplicar_plan("Por Hora")
        self.recalcular()
        self._subir_pantalla()


# =========================================================
# 🚀 DIÁLOGO: EDITAR UNIDAD (precios, horas/día y deducciones)
# =========================================================
class DialogoUnidad(ctk.CTkToplevel):
    """Permite editar precios, horas/día y (opcionalmente) deducciones de una unidad."""

    def __init__(self, parent, unidad, plan, con_deducciones=True, app=None):
        super().__init__(parent)
        self.result = None
        self.plan = plan
        self.con_deducciones = con_deducciones
        self.app = app          # aplicación principal (días de la quincena → tipo de día)
        self.filas_ded = []     # asientos de deducción (una fila por asiento)
        self.filas_extras = []  # asientos de horas extras (una fila por asiento)
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"
        self.familia_fuente = familia_fuente

        self.title("Editar Unidad" if con_deducciones else "Configurar Unidad")
        # 📐 La ventana se ajusta a la pantalla y se puede agrandar: con muchos
        #    asientos el contenido no cabe en un alto fijo.
        _sw, _sh = self.winfo_screenwidth(), self.winfo_screenheight()
        ancho = min(780, max(660, _sw - 80)) if con_deducciones else 440
        alto = min(760, max(520, _sh - 120)) if con_deducciones else 380
        self.geometry(f"{ancho}x{alto}")
        self.resizable(bool(con_deducciones), bool(con_deducciones))
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (ancho // 2)
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (alto // 2)
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        # Barra de botones FIJA al pie (queda fuera del área con desplazamiento,
        # así siempre está visible aunque el contenido sea largo).
        f_acciones = ctk.CTkFrame(self, fg_color="transparent")
        f_acciones.pack(side="bottom", fill="x", padx=10, pady=(0, 10))

        scroll = ctk.CTkScrollableFrame(self, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=10, pady=(10, 4))

        ctk.CTkLabel(scroll, text=f"🚗 {unidad['unidad']}", font=(familia_fuente, 15, "bold"),
                     text_color="#1f538d").pack(anchor="w", pady=(0, 10))

        # ---- Datos generales ----
        f_datos = ctk.CTkFrame(scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f_datos.pack(fill="x", pady=5, ipady=6)
        f_datos.columnconfigure(1, weight=1)

        ctk.CTkLabel(f_datos, text="Horas al día:", font=(familia_fuente, 12, "bold")).grid(
            row=0, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_horas = ctk.CTkEntry(f_datos, width=140, placeholder_text="8")
        self.ent_horas.grid(row=0, column=1, sticky="w", padx=5, pady=8)
        self.ent_horas.insert(0, f"{float(unidad.get('horas_dia') or 0):g}")

        ctk.CTkLabel(f_datos, text="Precio Día Normal (Lun–Sáb):", font=(familia_fuente, 12, "bold")).grid(
            row=1, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_pn = ctk.CTkEntry(f_datos, width=140, placeholder_text="0.00")
        self.ent_pn.grid(row=1, column=1, sticky="w", padx=5, pady=8)
        self.ent_pn.insert(0, f"{float(unidad.get('precio_normal') or 0):g}")

        ctk.CTkLabel(f_datos, text="Precio Domingo:", font=(familia_fuente, 12, "bold")).grid(
            row=2, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_pd = ctk.CTkEntry(f_datos, width=140, placeholder_text="0.00")
        self.ent_pd.grid(row=2, column=1, sticky="w", padx=5, pady=8)
        self.ent_pd.insert(0, f"{float(unidad.get('precio_domingo') or 0):g}")

        ctk.CTkLabel(f_datos, text="Precio Feriado:", font=(familia_fuente, 12, "bold")).grid(
            row=3, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_pf = ctk.CTkEntry(f_datos, width=140, placeholder_text="0.00")
        self.ent_pf.grid(row=3, column=1, sticky="w", padx=5, pady=8)
        self.ent_pf.insert(0, f"{float(unidad.get('precio_feriado') or 0):g}")

        if plan == "Por Hora":
            hint = "Cobro diario = precio por hora × horas del día. Deducción: horas ausentes × precio por hora."
        else:
            hint = "Deducción: viajes / puntos no realizados × precio por viaje."
        ctk.CTkLabel(f_datos, text=hint, font=(familia_fuente, 10), text_color="gray").grid(
            row=4, column=0, columnspan=2, sticky="w", padx=15, pady=(0, 8))

        # ---- Asientos con fecha: DEDUCCIONES y HORAS EXTRAS ----
        if con_deducciones:
            f_asi = ctk.CTkFrame(scroll, corner_radius=10, border_width=1, border_color="#e0e0e0")
            f_asi.pack(fill="x", pady=5, ipady=6)

            def _crear_seccion(titulo, ayuda, color_total, destino):
                """Crea un cuadro de asientos (fecha, tipo de día, horas, minutos, motivo)."""
                ctk.CTkLabel(f_asi, text=titulo, font=(familia_fuente, 13, "bold"),
                             text_color="#1f538d").pack(anchor="w", padx=15, pady=(8, 2))
                ctk.CTkLabel(f_asi, text=ayuda, font=(familia_fuente, 10), text_color="gray",
                             justify="left", wraplength=700).pack(anchor="w", padx=15, pady=(0, 6))

                f_cab = ctk.CTkFrame(f_asi, fg_color="transparent")
                f_cab.pack(fill="x", padx=12)
                for col, (txt, w) in enumerate((("Fecha", 96), ("", 34), ("Tipo de día", 118),
                                                ("Horas", 66), ("Minutos", 66), ("Motivo", 220), ("", 32))):
                    ctk.CTkLabel(f_cab, text=txt, width=w, anchor="w",
                                 font=(familia_fuente, 10, "bold"),
                                 text_color="#7f8c8d").grid(row=0, column=col, padx=3, sticky="w")

                # 📜 Caja de altura FIJA con desplazamiento propio: así se ven TODOS
                #    los asientos aunque haya muchos (la ventana no crece sin fin).
                caja_asientos = ctk.CTkFrame(f_asi, fg_color="transparent", height=150)
                caja_asientos.pack(fill="x", padx=12, pady=(2, 4))
                try:
                    caja_asientos.pack_propagate(False)
                except Exception:
                    pass
                # 📜 Barra vertical bien visible para navegar por los asientos
                contenedor = ctk.CTkScrollableFrame(
                    caja_asientos, fg_color="transparent",
                    scrollbar_button_color="#1f538d",
                    scrollbar_button_hover_color="#163b65",
                    scrollbar_fg_color="#e8eef5")
                contenedor.pack(fill="both", expand=True)
                try:
                    contenedor._scrollbar.configure(width=18)
                except Exception:
                    pass

                f_acc = ctk.CTkFrame(f_asi, fg_color="transparent")
                f_acc.pack(fill="x", padx=12, pady=(2, 4))
                ctk.CTkButton(f_acc, text="➕ Agregar asiento", width=170,
                              font=(familia_fuente, 11, "bold"), fg_color="#e67e22",
                              hover_color="#d35400",
                              command=lambda d=destino: self._agregar_fila_asiento(d)).pack(
                    side="left", padx=(0, 8))
                ctk.CTkButton(f_acc, text="🧹 Vaciar asientos", width=150,
                              font=(familia_fuente, 11, "bold"), fg_color="#7f8c8d",
                              hover_color="#606b6b",
                              command=lambda d=destino: self._vaciar_asientos(d)).pack(side="left")

                lbl = ctk.CTkLabel(f_asi, text="", font=(familia_fuente, 11, "bold"),
                                   text_color=color_total, justify="left")
                lbl.pack(anchor="w", padx=15, pady=(2, 8))
                ctk.CTkFrame(f_asi, height=1, fg_color="#dcdcdc").pack(fill="x", padx=15, pady=(0, 4))
                return contenedor, lbl

            self.frame_asientos, self.lbl_total_ded = _crear_seccion(
                "➖ DEDUCCIONES DE LA QUINCENA (asientos con fecha)",
                ("Registre uno o varios asientos: fecha, horas y minutos no prestados y el motivo.\n"
                 "El tipo de día se sugiere según la fecha y se puede cambiar a mano.\n"
                 "Estos asientos se RESTAN del cobro y se detallan en el PDF."),
                "#c0392b", "ded")

            self.frame_extras, self.lbl_total_extras = _crear_seccion(
                "⏱️ HORAS EXTRAS DE LA QUINCENA (asientos con fecha)",
                ("Registre las horas trabajadas de más: fecha, horas/minutos extras y el motivo.\n"
                 "Se valorizan al precio por hora de la unidad según el tipo de día (Normal/Domingo/Feriado)\n"
                 "y SUMAN al cobro: subtotal = base − deducciones + horas extras.\n"
                 "Las horas de tipo Feriado ya se cobran dentro de la base (no se suman aparte)."),
                "#27ae60", "ext")

            # Asientos guardados; si el registro es antiguo (sin detalle) se muestra el resumen.
            asientos_ini = [dict(a) for a in (unidad.get("ded_asientos") or [])]
            if not asientos_ini:
                for clave, _etq in CATEGORIAS:
                    h, m = (unidad.get("ded") or {}).get(clave, [0.0, 0.0])
                    if float(h or 0) or float(m or 0):
                        asientos_ini.append(nuevo_asiento_deduccion(
                            None, clave, h, m, motivo="Sin detalle (registro anterior)"))
            for a in asientos_ini:
                self._agregar_fila_asiento("ded", a)
            for a in (unidad.get("extras_asientos") or []):
                self._agregar_fila_asiento("ext", a)
            self._actualizar_total_asientos("ded")
            self._actualizar_total_asientos("ext")

        # ---- Acciones (en la barra fija del pie) ----
        btn_ok = ctk.CTkButton(f_acciones, text="💾 Guardar", width=150, height=38,
                               font=(familia_fuente, 13, "bold"), fg_color="#27ae60",
                               hover_color="#1e8449", command=lambda: self._aceptar(unidad))
        btn_ok.pack(side="left", padx=5)
        btn_cancel = ctk.CTkButton(f_acciones, text="✖ Cancelar", width=120, height=38,
                                   font=(familia_fuente, 13, "bold"), fg_color="#7f8c8d",
                                   hover_color="#606b6b", command=self.destroy)
        btn_cancel.pack(side="right", padx=5)

        self.wait_window()

    def _leer_num(self, entry, nombre):
        try:
            v = float(str(entry.get()).strip().replace(",", "") or 0)
            if v < 0:
                raise ValueError
            return v
        except ValueError:
            raise ValueError(f"'{nombre}' debe ser un número válido (mayor o igual a 0).")

    # ---------- Asientos con fecha (deducciones y horas extras) ----------
    def _categoria_para_fecha(self, fecha):
        """Tipo de día (normal/domingo/feriado) según la quincena cargada."""
        for d in (getattr(self.app, "dias", None) or []):
            if d.get("fecha") == fecha:
                return d.get("categoria", "normal")
        try:
            return clasificar_dia(fecha, getattr(self.app, "feriados", None) or {})
        except Exception:
            return "normal"

    def _sincronizar_tipo(self, item):
        """Sugiere el tipo de día según la FECHA, pero respeta el «Feriado» elegido a mano."""
        try:
            fecha = datetime.strptime(item["fecha"].get().strip(), "%d/%m/%Y").date()
        except Exception:
            return
        actual = ""
        try:
            actual = item["tipo"].get()
        except Exception:
            pass
        # Si ya está marcado como Feriado a mano, no se lo cambiamos
        if actual == ETIQUETAS_CORTAS.get("feriado", "Feriado"):
            try:
                self._actualizar_total_asientos(item.get("destino", "ded"))
            except Exception:
                pass
            return
        try:
            item["tipo"].set(ETIQUETAS_CORTAS.get(self._categoria_para_fecha(fecha), "Normal"))
        except Exception:
            pass
        try:
            self._actualizar_total_asientos(item.get("destino", "ded"))
        except Exception:
            pass

    def _abrir_calendario_asiento(self, item):
        """Calendario de la quincena para elegir la fecha del asiento."""
        anio = mes = None
        dias_q = {}
        dias = getattr(self.app, "dias", None) or []
        if dias:
            anio, mes = dias[0]["fecha"].year, dias[0]["fecha"].month
            for d in dias:
                if d["fecha"].year == anio and d["fecha"].month == mes:
                    dias_q[d["fecha"].day] = d["categoria"]
        try:
            CalendarioPopup(self, item["fecha"], lambda: self._sincronizar_tipo(item),
                            anio=anio, mes=mes, dias_resaltados=dias_q)
        except Exception as e:
            print("[Calendario Asiento Error]", e)

    def _widgets_asiento(self, destino):
        """(contenedor, lista de filas, etiqueta de totales) del cuadro indicado."""
        if destino == "ext":
            return self.frame_extras, self.filas_extras, self.lbl_total_extras
        return self.frame_asientos, self.filas_ded, self.lbl_total_ded

    def _agregar_fila_asiento(self, destino="ded", asiento=None):
        """Agrega una fila (asiento con fecha) al cuadro de deducciones o de horas extras."""
        asiento = asiento or {}
        contenedor, lista, _lbl = self._widgets_asiento(destino)
        fam = self.familia_fuente
        fila = ctk.CTkFrame(contenedor, fg_color="transparent")
        fila.pack(fill="x", pady=1)
        item = {"frame": fila, "destino": destino}

        e_fecha = ctk.CTkEntry(fila, width=96, placeholder_text="dd/mm/aaaa")
        e_fecha.grid(row=0, column=0, padx=3, sticky="w")
        item["fecha"] = e_fecha

        ctk.CTkButton(fila, text="📅", width=30, font=(fam, 12),
                      command=lambda it=item: self._abrir_calendario_asiento(it)).grid(
            row=0, column=1, padx=3)

        # ✏️ El tipo de día se puede cambiar a mano (p. ej. marcar «Feriado» en Horas Extras)
        combo = ctk.CTkOptionMenu(fila, values=list(ETIQUETAS_CORTAS.values()), width=118,
                                  font=(fam, 11), state="normal",
                                  command=lambda _v, d=destino: self._actualizar_total_asientos(d))
        combo.grid(row=0, column=2, padx=3, sticky="w")
        item["tipo"] = combo

        e_h = ctk.CTkEntry(fila, width=66, justify="center", placeholder_text="0")
        e_h.grid(row=0, column=3, padx=3)
        item["horas"] = e_h
        e_m = ctk.CTkEntry(fila, width=66, justify="center", placeholder_text="0")
        e_m.grid(row=0, column=4, padx=3)
        item["min"] = e_m
        e_mot = ctk.CTkEntry(fila, width=220, placeholder_text="Motivo / detalle")
        e_mot.grid(row=0, column=5, padx=3)
        item["motivo"] = e_mot

        ctk.CTkButton(fila, text="🗑", width=32, font=(fam, 12), fg_color="#e74c3c",
                      hover_color="#c0392b",
                      command=lambda it=item: self._quitar_fila_asiento(it)).grid(row=0, column=6, padx=3)

        cat = asiento.get("categoria") if asiento.get("categoria") in ETIQUETAS_CORTAS else "normal"
        combo.set(ETIQUETAS_CORTAS.get(cat, "Normal"))
        if asiento.get("fecha"):
            try:
                e_fecha.insert(0, asiento["fecha"].strftime("%d/%m/%Y"))
            except Exception:
                pass
        horas_ini = float(asiento.get("horas") or 0)
        min_ini = float(asiento.get("minutos") or 0)
        if horas_ini:
            e_h.insert(0, f"{horas_ini:g}")
        if min_ini:
            e_m.insert(0, f"{min_ini:g}")
        e_mot.insert(0, str(asiento.get("motivo") or ""))

        for w in (e_h, e_m):
            w.bind("<KeyRelease>", lambda e, d=destino: self._actualizar_total_asientos(d))
        e_fecha.bind("<KeyRelease>", lambda e, it=item: self._sincronizar_tipo(it))
        e_fecha.bind("<FocusOut>", lambda e, it=item: self._sincronizar_tipo(it))
        # Si ya trae fecha (asiento guardado), el tipo se recalcula desde ella
        self._sincronizar_tipo(item)

        lista.append(item)
        self._actualizar_total_asientos(destino)

    def _quitar_fila_asiento(self, item):
        destino = item.get("destino", "ded")
        try:
            item["frame"].destroy()
        except Exception:
            pass
        _c, lista, _lbl = self._widgets_asiento(destino)
        if item in lista:
            lista.remove(item)
        self._actualizar_total_asientos(destino)

    def _vaciar_asientos(self, destino="ded"):
        """Quita todas las filas del cuadro indicado ('ded' o 'ext')."""
        _c, lista, _lbl = self._widgets_asiento(destino)
        for item in list(lista):
            self._quitar_fila_asiento(item)

    def _leer_asientos_filas(self, destino="ded", validar=False):
        """Lee un cuadro de asientos y devuelve la lista de asientos."""
        _c, lista, _lbl = self._widgets_asiento(destino)
        nombre = "Horas extras" if destino == "ext" else "Deducción"
        asientos = []
        for i, item in enumerate(lista, start=1):
            texto = item["fecha"].get().strip()
            fecha = None
            if texto:
                try:
                    fecha = datetime.strptime(texto, "%d/%m/%Y").date()
                except Exception:
                    if validar:
                        raise ValueError(f"{nombre} {i}: la fecha '{texto}' no es válida (use dd/mm/aaaa).")
            cat = ETIQUETAS_CORTAS_A_CLAVE.get(item["tipo"].get(), "normal")
            horas = self._leer_num(item["horas"], f"{nombre} {i}: horas")
            minutos = self._leer_num(item["min"], f"{nombre} {i}: minutos")
            asientos.append(nuevo_asiento_deduccion(fecha, cat, horas, minutos, 0.0,
                                                    item["motivo"].get().strip()))
        return asientos

    def _actualizar_total_asientos(self, destino="ded"):
        """Resumen de horas y monto de los asientos (deducido o a sumar por horas extras)."""
        try:
            asientos = self._leer_asientos_filas(destino)
            precios = {"normal": self._leer_num(self.ent_pn, "Precio Día Normal"),
                       "domingo": self._leer_num(self.ent_pd, "Precio Domingo"),
                       "feriado": self._leer_num(self.ent_pf, "Precio Feriado"),
                       # El festivo usa el mismo precio feriado en este diálogo;
                       # se incluye para que los asientos festivos no rompan la ventana.
                       "festivo": self._leer_num(self.ent_pf, "Precio Feriado")}
        except Exception:
            return
        horas_cat = {clave: 0.0 for clave, _ in CATEGORIAS}
        monto_cat = {clave: 0.0 for clave, _ in CATEGORIAS}
        for a in asientos:
            horas_a = horas_de_asiento(a)
            if horas_a <= 0:
                continue
            cat = a.get("categoria") if a.get("categoria") in precios else "normal"
            es_fer = asiento_es_feriado(self.app, a)
            if destino == "ext" and es_fer:
                cat = "feriado"
            cat = cat if cat in horas_cat else "normal"
            precio_a = precios["feriado"] if (destino == "ext" and es_fer) else precios[cat]
            horas_cat[cat] += horas_a
            monto_cat[cat] += monto_asiento_por_hora(
                a.get("horas"), a.get("minutos"), precio_a)
        partes = []
        for clave, _etq in CATEGORIAS:
            if horas_cat[clave]:
                partes.append(f"{ETIQUETAS_CORTAS[clave]}: {horas_cat[clave]:g} h "
                              f"({formatear_moneda(redondear_moneda(monto_cat[clave]))})")
        resumen = f"Asientos: {len(asientos)}  |  " + "  ·  ".join(partes)
        if destino == "ext":
            monto_extras = sum(monto_cat[c] for c, _ in CATEGORIAS if c != "feriado")
            monto_fer = monto_cat.get("feriado", 0.0)
            texto = resumen + (f"\nMONTO A SUMAR (HORAS EXTRAS): "
                               f"{formatear_moneda(redondear_moneda(monto_extras))}")
            if abs(monto_fer) > 0.005:
                texto += (f"   |   FERIADO (ya incluido en la base): "
                          f"{formatear_moneda(redondear_moneda(monto_fer))}")
            etiqueta = self.lbl_total_extras
        else:
            texto = resumen + (f"\nMONTO DEDUCIDO: "
                               f"{formatear_moneda(redondear_moneda(sum(monto_cat.values())))}")
            etiqueta = self.lbl_total_ded
        try:
            etiqueta.configure(text=texto)
        except Exception:
            pass

    def _aceptar(self, unidad):
        try:
            horas_dia = self._leer_num(self.ent_horas, "Horas al día")
            pn = self._leer_num(self.ent_pn, "Precio Día Normal")
            pd = self._leer_num(self.ent_pd, "Precio Domingo")
            pf = self._leer_num(self.ent_pf, "Precio Feriado")
            asientos = []
            extras = []
            ded = {}
            if self.con_deducciones:
                asientos = self._leer_asientos_filas("ded", validar=True)
                # Las horas por categoría salen de la suma de los asientos con fecha
                ded = ded_agrupada_desde_asientos(asientos)
                extras = self._leer_asientos_filas("ext", validar=True)
        except ValueError as e:
            messagebox.showerror("Datos Inválidos", str(e), parent=self)
            return
        resultado = dict(unidad)
        resultado["horas_dia"] = horas_dia
        resultado["precio_normal"] = pn
        resultado["precio_domingo"] = pd
        resultado["precio_feriado"] = pf
        if self.con_deducciones:
            resultado["ded"] = ded
            resultado["ded_asientos"] = asientos
            resultado["extras_asientos"] = extras
        self.result = resultado
        self.destroy()


# =========================================================
# 🚀 DIÁLOGO: SELECCIONAR VEHÍCULO DE LA FLOTA
# =========================================================
class DialogoSeleccionVehiculo(ctk.CTkToplevel):
    """Lista los vehículos de la flota no asignados al cliente para agregarlos."""

    def __init__(self, parent, id_cliente, excluir_ids=None):
        super().__init__(parent)
        self.result = None
        self.id_cliente = id_cliente
        self.excluir_ids = set(excluir_ids or [])
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"

        self.title("Agregar Vehículo de la Flota")
        self.geometry("700x560")
        self.resizable(False, False)
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (700 // 2)
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (560 // 2)
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        ctk.CTkLabel(self, text="🚗 SELECCIONAR VEHÍCULOS DE LA FLOTA",
                     font=(familia_fuente, 15, "bold"), text_color="#1f538d").pack(pady=(12, 4))
        ctk.CTkLabel(self, text="Solo se muestran los vehículos aún no asignados a este cliente.\n"
                                "Mantén presionada la tecla Ctrl (o Shift) para seleccionar varios y agregarlos en bloque.",
                     font=(familia_fuente, 10), text_color="gray", justify="center").pack()

        f_tbl = ctk.CTkFrame(self, corner_radius=10)
        f_tbl.pack(fill="both", expand=True, padx=15, pady=8)

        columnas = ("placa", "marca", "chofer", "estado")
        style = ttk.Style()
        if sys.platform == "darwin":
            style.theme_use("clam")
        style.configure("Treeview", background="#ffffff", foreground="#000000",
                        fieldbackground="#ffffff", rowheight=26, font=(familia_fuente, 10),
                        bordercolor="#e0e0e0", borderwidth=1)
        style.map("Treeview", background=[("selected", "#1f538d")], foreground=[("selected", "#ffffff")])
        style.configure("Treeview.Heading", background="#f0f0f0", foreground="#000000",
                        font=(familia_fuente, 10, "bold"), bordercolor="#e0e0e0", borderwidth=1, relief="flat")

        self.tabla = ttk.Treeview(f_tbl, columns=columnas, show="headings", selectmode="extended",
                                  style="Treeview")
        self.tabla.heading("placa", text="Placa", anchor="center")
        self.tabla.heading("marca", text="Marca", anchor="center")
        self.tabla.heading("chofer", text="Chofer asignado", anchor="center")
        self.tabla.heading("estado", text="Estado", anchor="center")
        self.tabla.column("placa", width=95, anchor="center")
        self.tabla.column("marca", width=180, anchor="w")
        self.tabla.column("chofer", width=250, anchor="w")
        self.tabla.column("estado", width=100, anchor="center")
        self.tabla.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        scr = ttk.Scrollbar(f_tbl, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scr.set)
        scr.pack(side="right", fill="y", pady=10, padx=(0, 10))
        self.tabla.bind("<Double-1>", lambda e: self._agregar())

        f_btns = ctk.CTkFrame(self, fg_color="transparent")
        f_btns.pack(fill="x", padx=15, pady=10)
        btn_add = ctk.CTkButton(f_btns, text="➕ Agregar seleccionados", width=230, height=40,
                                font=(familia_fuente, 13, "bold"),
                                fg_color="#27ae60", hover_color="#1e8449", command=self._agregar)
        btn_add.pack(side="left", padx=5)
        btn_cancel = ctk.CTkButton(f_btns, text="✖ Cerrar", width=120, height=40,
                                   font=(familia_fuente, 13, "bold"),
                                   fg_color="#7f8c8d", hover_color="#606b6b", command=self.destroy)
        btn_cancel.pack(side="right", padx=5)

        self.lbl_sel = ctk.CTkLabel(f_btns, text="", font=(familia_fuente, 11, "bold"),
                                    text_color="#1f538d")
        self.lbl_sel.pack(side="right", padx=10)

        self.cargar_vehiculos()
        self.tabla.bind("<<TreeviewSelect>>", lambda e: self._actualizar_contador())
        self._actualizar_contador()
        self.wait_window()

    def cargar_vehiculos(self):
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showwarning("Modo Lectura", "Sin conexión a la base de datos.", parent=self)
            return
        try:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT v.id, v.placa, v.marca, v.modelo, v.anio, v.color, v.estado
                FROM flota_vehiculos v
                WHERE v.id NOT IN (
                    SELECT id_vehiculo FROM clientes_unidades
                    WHERE id_cliente = %s AND id_vehiculo IS NOT NULL
                )
                ORDER BY v.placa ASC
            ''', (self.id_cliente,))
            filas_db = cursor.fetchall()
            cursor.close()
            # Nombre del chofer asignado a cada placa (módulo de Choferes)
            choferes = choferes_por_placa()
            for r in filas_db:
                if r[0] in self.excluir_ids:
                    continue  # ya está en la lista actual (sin guardar)
                placa = str(r[1] or "")
                marca = str(r[2] or "")
                chofer = choferes.get(placa.strip().upper(), "")
                # Nombre de la unidad: PLACA — MARCA — CHOFER (sin modelo, año ni color)
                etiqueta = etiqueta_unidad(placa, marca, chofer)
                self.tabla.insert("", tk.END, values=(placa, marca, chofer or "(sin chofer)", r[6]))
                self._filas = getattr(self, "_filas", [])
                self._filas.append({"id_vehiculo": r[0], "placa": placa, "marca": marca,
                                    "chofer": chofer, "desc": etiqueta})
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron cargar los vehículos:\n{e}", parent=self)
        finally:
            liberar_conexion(conn)

    def _actualizar_contador(self):
        try:
            n = len(self.tabla.selection())
            self.lbl_sel.configure(text=f"Seleccionados: {n}" if n else "Selecciona vehículos")
        except Exception:
            pass

    def _agregar(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Seleccione vehículos", "Seleccione uno o varios vehículos de la lista.", parent=self)
            return
        filas = getattr(self, "_filas", [])
        resultados = []
        for iid in sel:
            idx = self.tabla.index(iid)
            if idx < len(filas):
                f = filas[idx]
                resultados.append({
                    "id_vehiculo": f["id_vehiculo"],
                    "unidad": f.get("desc") or etiqueta_unidad(f["placa"], f.get("marca", ""),
                                                               f.get("chofer", "")),
                })
        if resultados:
            self.result = resultados  # lista de vehículos seleccionados
        self.destroy()


# =========================================================
# 🚀 VENTANA: UNIDADES ASIGNADAS DEL CLIENTE
# =========================================================
class VentanaUnidadesCliente(ctk.CTkToplevel):
    """Asigna vehículos de la flota al cliente y configura sus precios y horas/día."""

    def __init__(self, parent, app, id_cliente, nombre_cliente):
        super().__init__(parent)
        self.app = app
        self.id_cliente = id_cliente
        self.nombre_cliente = nombre_cliente
        self.filas = []
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"

        self.title(f"Unidades Asignadas — {nombre_cliente}")
        self.geometry("760x480")
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (760 // 2)
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (480 // 2)
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        f_top = ctk.CTkFrame(self, fg_color="transparent")
        f_top.pack(fill="x", padx=15, pady=(12, 6))
        ctk.CTkLabel(f_top, text=f"🚗 UNIDADES ASIGNADAS — {nombre_cliente}",
                     font=(familia_fuente, 15, "bold"), text_color="#1f538d").pack(side="left")

        self.lbl_aviso = ctk.CTkLabel(self, text="", font=(familia_fuente, 11, "bold"),
                                      text_color="#922b21", fg_color="#fdecea",
                                      corner_radius=8, justify="left", wraplength=700)

        self.f_tbl = ctk.CTkFrame(self, corner_radius=10)
        self.f_tbl.pack(fill="both", expand=True, padx=15, pady=6)

        columnas = ("unidad", "horas", "pnormal", "pdom", "pfer")
        style = ttk.Style()
        if sys.platform == "darwin":
            style.theme_use("clam")
        style.configure("Treeview", background="#ffffff", foreground="#000000",
                        fieldbackground="#ffffff", rowheight=26, font=(familia_fuente, 10),
                        bordercolor="#e0e0e0", borderwidth=1)
        style.map("Treeview", background=[("selected", "#1f538d")], foreground=[("selected", "#ffffff")])
        style.configure("Treeview.Heading", background="#f0f0f0", foreground="#000000",
                        font=(familia_fuente, 10, "bold"), bordercolor="#e0e0e0", borderwidth=1, relief="flat")

        self.tabla = ttk.Treeview(self.f_tbl, columns=columnas, show="headings", selectmode="browse",
                                  style="Treeview")
        self.tabla.heading("unidad", text="Unidad", anchor="center")
        self.tabla.heading("horas", text="Horas/Día", anchor="center")
        self.tabla.heading("pnormal", text="P. Normal", anchor="center")
        self.tabla.heading("pdom", text="P. Domingo", anchor="center")
        self.tabla.heading("pfer", text="P. Feriado", anchor="center")
        self.tabla.column("unidad", width=280, anchor="w")
        self.tabla.column("horas", width=80, anchor="center")
        self.tabla.column("pnormal", width=90, anchor="center")
        self.tabla.column("pdom", width=90, anchor="center")
        self.tabla.column("pfer", width=90, anchor="center")
        self.tabla.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        scr = ttk.Scrollbar(self.f_tbl, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scr.set)
        scr.pack(side="right", fill="y", pady=10, padx=(0, 10))
        self.tabla.bind("<Double-1>", lambda e: self.editar())

        f_btns = ctk.CTkFrame(self, fg_color="transparent")
        f_btns.pack(fill="x", padx=15, pady=8)
        btn_add = ctk.CTkButton(f_btns, text="➕ Agregar de la Flota", width=170, font=(familia_fuente, 12, "bold"),
                                fg_color="#27ae60", hover_color="#1e8449", command=self.agregar)
        btn_add.pack(side="left", padx=5)
        btn_edit = ctk.CTkButton(f_btns, text="✏️ Editar", width=110, font=(familia_fuente, 12, "bold"),
                                 fg_color="#34495e", hover_color="#2c3e50", command=self.editar)
        btn_edit.pack(side="left", padx=5)
        btn_del = ctk.CTkButton(f_btns, text="➖ Quitar", width=110, font=(familia_fuente, 12, "bold"),
                                fg_color="#e74c3c", hover_color="#c0392b", command=self.quitar)
        btn_del.pack(side="left", padx=5)
        btn_save = ctk.CTkButton(f_btns, text="💾 Guardar", width=140, font=(familia_fuente, 12, "bold"),
                                 fg_color="#1f538d", hover_color="#163b65", command=self.guardar)
        btn_save.pack(side="right", padx=5)
        btn_cerrar = ctk.CTkButton(f_btns, text="✖ Cerrar", width=100, font=(familia_fuente, 12, "bold"),
                                   fg_color="#7f8c8d", hover_color="#606b6b", command=self.destroy)
        btn_cerrar.pack(side="right", padx=5)

        self.cargar_filas()

    @con_letrero("Leyendo la base de datos…")
    def cargar_filas(self):
        self.filas = []
        conn = conectar_db(silencioso=True)
        if conn:
            try:
                cursor = conn.cursor()
                cursor.execute('''
                    SELECT id, id_vehiculo, unidad, precio_normal, precio_domingo, precio_feriado, horas_dia
                    FROM clientes_unidades WHERE id_cliente=%s ORDER BY id
                ''', (self.id_cliente,))
                for r in cursor.fetchall():
                    self.filas.append({
                        "id": r[0], "id_vehiculo": r[1], "unidad": str(r[2] or ""),
                        "precio_normal": float(r[3] or 0), "precio_domingo": float(r[4] or 0),
                        "precio_feriado": float(r[5] or 0), "horas_dia": float(r[6] or 0),
                    })
                cursor.close()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudieron cargar las unidades:\n{e}", parent=self)
            finally:
                liberar_conexion(conn)
        refrescar_etiquetas_unidades(self.filas)   # PLACA — MARCA — CHOFER
        self.pintar()

    def pintar(self):
        for item in self.tabla.get_children():
            self.tabla.delete(item)
        for f in self.filas:
            self.tabla.insert("", tk.END, values=(
                f["unidad"],
                f"{float(f['horas_dia'] or 0):g}",
                f"{float(f['precio_normal'] or 0):g}",
                f"{float(f['precio_domingo'] or 0):g}",
                f"{float(f['precio_feriado'] or 0):g}",
            ))
        self._avisar_chofer_inactivo()

    def _avisar_chofer_inactivo(self):
        """⚠️ Aviso: unidades de la lista cuyo chofer está de baja o sin asignar."""
        try:
            texto = texto_aviso_choferes(self.filas)
            if not texto:
                self.lbl_aviso.pack_forget()
                self.lbl_aviso.configure(text="")
                return
            self.lbl_aviso.configure(text=texto)
            self.lbl_aviso.pack(fill="x", padx=15, pady=(0, 2), before=self.f_tbl)
        except Exception:
            pass

    def agregar(self):
        excluir = [f.get("id_vehiculo") for f in self.filas if f.get("id_vehiculo")]
        dlg = DialogoSeleccionVehiculo(self, self.id_cliente, excluir_ids=excluir)
        if dlg.result:
            agregados = 0
            for v in dlg.result:
                if any(f.get("id_vehiculo") == v["id_vehiculo"] for f in self.filas):
                    continue  # ya está en la lista
                self.filas.append({
                    "id": None, "id_vehiculo": v["id_vehiculo"], "unidad": v["unidad"],
                    "precio_normal": 0.0, "precio_domingo": 0.0, "precio_feriado": 0.0, "horas_dia": 8.0,
                })
                agregados += 1
            self.pintar()
            if agregados > 1:
                messagebox.showinfo("Unidades agregadas", f"{agregados} vehículos agregados.", parent=self)

    def editar(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Seleccione una unidad", "Seleccione una unidad de la lista.", parent=self)
            return
        idx = self.tabla.index(sel[0])
        dlg = DialogoUnidad(self, self.filas[idx], "Por Hora", con_deducciones=False)
        if dlg.result is not None:
            self.filas[idx] = dlg.result
            self.pintar()

    def quitar(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Seleccione una unidad", "Seleccione una unidad de la lista.", parent=self)
            return
        idx = self.tabla.index(sel[0])
        if messagebox.askyesno("Quitar unidad", f"¿Quitar la unidad '{self.filas[idx]['unidad']}' de este cliente?", parent=self):
            self.filas.pop(idx)
            self.pintar()

    @con_letrero("Guardando en la base de datos…")
    def guardar(self):
        conn = conectar_db()
        if not conn:
            messagebox.showwarning("Modo Lectura", "Sin conexión. No se puede guardar.", parent=self)
            return
        try:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM clientes_unidades WHERE id_cliente=%s", (self.id_cliente,))
            vistos = set()
            for f in self.filas:
                idv = f.get("id_vehiculo")
                if idv is not None:
                    if idv in vistos:
                        continue  # evita duplicar el mismo vehículo
                    vistos.add(idv)
                cursor.execute('''
                    INSERT INTO clientes_unidades
                    (id_cliente, id_vehiculo, unidad, precio_normal, precio_domingo, precio_feriado, horas_dia)
                    VALUES (%s,%s,%s,%s,%s,%s,%s)
                ''', (self.id_cliente, idv, f["unidad"],
                      f["precio_normal"], f["precio_domingo"], f["precio_feriado"], f["horas_dia"]))
            conn.commit()
            registrar_auditoria(self.app.usuario_activo, "Cobranza",
                                f"Configuró las unidades asignadas del cliente '{self.nombre_cliente}'")
            messagebox.showinfo("Guardado", "Unidades del cliente guardadas correctamente.", parent=self)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar:\n{e}", parent=self)
        finally:
            liberar_conexion(conn)
        self.app.cargar_unidades_cliente()
        self.destroy()




# =========================================================
# 🚀 DIÁLOGO: AGREGAR/EDITAR RANGO DE DISTANCIA
# =========================================================
class DialogoRangoDistancia(ctk.CTkToplevel):
    def __init__(self, parent, datos=None):
        super().__init__(parent)
        self.result = None
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"
        self.title("Rango de Distancia" if not datos else "Editar Rango de Distancia")
        self.geometry("380x330")
        self.resizable(False, False)
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (380 // 2)
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (330 // 2)
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        f = ctk.CTkFrame(self, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f.pack(fill="both", expand=True, padx=15, pady=15, ipady=10)
        f.columnconfigure(1, weight=1)

        ctk.CTkLabel(f, text="Distancia desde (km):", font=(familia_fuente, 12, "bold")).grid(
            row=0, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_desde = ctk.CTkEntry(f, width=120)
        self.ent_desde.grid(row=0, column=1, sticky="w", padx=5, pady=8)

        ctk.CTkLabel(f, text="Distancia hasta (km):", font=(familia_fuente, 12, "bold")).grid(
            row=1, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_hasta = ctk.CTkEntry(f, width=120)
        self.ent_hasta.grid(row=1, column=1, sticky="w", padx=5, pady=8)

        ctk.CTkLabel(f, text="Precio día normal:", font=(familia_fuente, 12, "bold")).grid(
            row=2, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_pn = ctk.CTkEntry(f, width=120, placeholder_text="0.00")
        self.ent_pn.grid(row=2, column=1, sticky="w", padx=5, pady=8)

        ctk.CTkLabel(f, text="Precio domingo:", font=(familia_fuente, 12, "bold")).grid(
            row=3, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_pd = ctk.CTkEntry(f, width=120, placeholder_text="0.00")
        self.ent_pd.grid(row=3, column=1, sticky="w", padx=5, pady=8)

        ctk.CTkLabel(f, text="Precio feriado:", font=(familia_fuente, 12, "bold")).grid(
            row=4, column=0, sticky="w", padx=(15, 5), pady=8)
        self.ent_pf = ctk.CTkEntry(f, width=120, placeholder_text="0.00")
        self.ent_pf.grid(row=4, column=1, sticky="w", padx=5, pady=8)

        f_acc = ctk.CTkFrame(f, fg_color="transparent")
        f_acc.grid(row=5, column=0, columnspan=2, pady=12)
        btn_ok = ctk.CTkButton(f_acc, text="💾 Guardar", width=130, font=(familia_fuente, 12, "bold"),
                               fg_color="#27ae60", hover_color="#1e8449", command=self._aceptar)
        btn_ok.pack(side="left", padx=5)
        btn_cancel = ctk.CTkButton(f_acc, text="✖ Cancelar", width=110, font=(familia_fuente, 12, "bold"),
                                   fg_color="#7f8c8d", hover_color="#606b6b", command=self.destroy)
        btn_cancel.pack(side="left", padx=5)

        if datos:
            self.ent_desde.insert(0, f"{float(datos.get('distancia_desde') or 0):g}")
            self.ent_hasta.insert(0, f"{float(datos.get('distancia_hasta') or 0):g}")
            self.ent_pn.insert(0, f"{float(datos.get('precio_normal') or 0):g}")
            self.ent_pd.insert(0, f"{float(datos.get('precio_domingo') or 0):g}")
            self.ent_pf.insert(0, f"{float(datos.get('precio_feriado') or 0):g}")

        self.wait_window()

    def _leer_num(self, entry, nombre):
        try:
            v = float(str(entry.get()).strip().replace(",", "") or 0)
            if v < 0:
                raise ValueError
            return v
        except ValueError:
            raise ValueError(f"'{nombre}' debe ser un número válido (mayor o igual a 0).")

    def _aceptar(self):
        try:
            desde = self._leer_num(self.ent_desde, "Distancia desde")
            hasta = self._leer_num(self.ent_hasta, "Distancia hasta")
            if hasta < desde:
                raise ValueError("La distancia 'hasta' debe ser mayor o igual que 'desde'.")
            pn = self._leer_num(self.ent_pn, "Precio día normal")
            pd = self._leer_num(self.ent_pd, "Precio domingo")
            pf = self._leer_num(self.ent_pf, "Precio feriado")
        except ValueError as e:
            messagebox.showerror("Datos Inválidos", str(e), parent=self)
            return
        self.result = {"distancia_desde": desde, "distancia_hasta": hasta,
                       "precio_normal": pn, "precio_domingo": pd, "precio_feriado": pf}
        self.destroy()


# =========================================================
# 🚀 VENTANA: TABLA DE PRECIOS POR DISTANCIA DEL CLIENTE
# =========================================================
class VentanaPreciosDistancia(ctk.CTkToplevel):
    def __init__(self, parent, app, id_cliente, nombre_cliente):
        super().__init__(parent)
        self.app = app
        self.id_cliente = id_cliente
        self.nombre_cliente = nombre_cliente
        self.filas = []
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"

        self.title(f"Precios por Distancia — {nombre_cliente}")
        self.geometry("680x460")
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (680 // 2)
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (460 // 2)
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        f_top = ctk.CTkFrame(self, fg_color="transparent")
        f_top.pack(fill="x", padx=15, pady=(12, 6))
        ctk.CTkLabel(f_top, text=f"📏 PRECIOS POR DISTANCIA — {nombre_cliente}",
                     font=(familia_fuente, 15, "bold"), text_color="#1f538d").pack(side="left")

        f_tbl = ctk.CTkFrame(self, corner_radius=10)
        f_tbl.pack(fill="both", expand=True, padx=15, pady=6)

        columnas = ("distancia", "pnormal", "pdom", "pfer")
        style = ttk.Style()
        if sys.platform == "darwin":
            style.theme_use("clam")
        style.configure("Treeview", background="#ffffff", foreground="#000000",
                        fieldbackground="#ffffff", rowheight=26, font=(familia_fuente, 10),
                        bordercolor="#e0e0e0", borderwidth=1)
        style.map("Treeview", background=[("selected", "#1f538d")], foreground=[("selected", "#ffffff")])
        style.configure("Treeview.Heading", background="#f0f0f0", foreground="#000000",
                        font=(familia_fuente, 10, "bold"), bordercolor="#e0e0e0", borderwidth=1, relief="flat")

        self.tabla = ttk.Treeview(f_tbl, columns=columnas, show="headings", selectmode="browse",
                                  style="Treeview")
        self.tabla.heading("distancia", text="Distancia (km)", anchor="center")
        self.tabla.heading("pnormal", text="P. Normal", anchor="center")
        self.tabla.heading("pdom", text="P. Domingo", anchor="center")
        self.tabla.heading("pfer", text="P. Feriado", anchor="center")
        self.tabla.column("distancia", width=220, anchor="center")
        self.tabla.column("pnormal", width=120, anchor="center")
        self.tabla.column("pdom", width=120, anchor="center")
        self.tabla.column("pfer", width=120, anchor="center")
        self.tabla.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        scr = ttk.Scrollbar(f_tbl, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scr.set)
        scr.pack(side="right", fill="y", pady=10, padx=(0, 10))
        self.tabla.bind("<Double-1>", lambda e: self.editar())

        f_btns = ctk.CTkFrame(self, fg_color="transparent")
        f_btns.pack(fill="x", padx=15, pady=8)
        btn_add = ctk.CTkButton(f_btns, text="➕ Agregar Rango", width=140, font=(familia_fuente, 12, "bold"),
                                fg_color="#27ae60", hover_color="#1e8449", command=self.agregar)
        btn_add.pack(side="left", padx=5)
        btn_edit = ctk.CTkButton(f_btns, text="✏️ Editar", width=110, font=(familia_fuente, 12, "bold"),
                                 fg_color="#34495e", hover_color="#2c3e50", command=self.editar)
        btn_edit.pack(side="left", padx=5)
        btn_del = ctk.CTkButton(f_btns, text="➖ Quitar", width=110, font=(familia_fuente, 12, "bold"),
                                fg_color="#e74c3c", hover_color="#c0392b", command=self.quitar)
        btn_del.pack(side="left", padx=5)
        btn_save = ctk.CTkButton(f_btns, text="💾 Guardar", width=130, font=(familia_fuente, 12, "bold"),
                                 fg_color="#1f538d", hover_color="#163b65", command=self.guardar)
        btn_save.pack(side="right", padx=5)
        btn_cerrar = ctk.CTkButton(f_btns, text="✖ Cerrar", width=100, font=(familia_fuente, 12, "bold"),
                                   fg_color="#7f8c8d", hover_color="#606b6b", command=self.destroy)
        btn_cerrar.pack(side="right", padx=5)

        self.cargar_filas()

    @con_letrero("Leyendo la base de datos…")
    def cargar_filas(self):
        self.filas = []
        conn = conectar_db(silencioso=True)
        if conn:
            try:
                cursor = conn.cursor()
                cursor.execute('''
                    SELECT id, distancia_desde, distancia_hasta, precio_normal, precio_domingo, precio_feriado
                    FROM precios_viaje_distancia WHERE id_cliente=%s ORDER BY distancia_desde
                ''', (self.id_cliente,))
                for r in cursor.fetchall():
                    self.filas.append({
                        "id": r[0], "distancia_desde": float(r[1]), "distancia_hasta": float(r[2]),
                        "precio_normal": float(r[3] or 0), "precio_domingo": float(r[4] or 0),
                        "precio_feriado": float(r[5] or 0),
                    })
                cursor.close()
            except Exception as e:
                messagebox.showerror("Error", f"No se pudieron cargar los rangos:\n{e}", parent=self)
            finally:
                liberar_conexion(conn)
        self.pintar()

    def pintar(self):
        for item in self.tabla.get_children():
            self.tabla.delete(item)
        for f in self.filas:
            self.tabla.insert("", tk.END, values=(
                f"{float(f['distancia_desde']):g} - {float(f['distancia_hasta']):g}",
                f"{float(f['precio_normal']):g}", f"{float(f['precio_domingo']):g}",
                f"{float(f['precio_feriado']):g}"))

    def agregar(self):
        dlg = DialogoRangoDistancia(self)
        if dlg.result:
            self.filas.append({"id": None, **dlg.result})
            self.pintar()

    def editar(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Seleccione un rango", "Seleccione un rango de la lista.", parent=self)
            return
        idx = self.tabla.index(sel[0])
        dlg = DialogoRangoDistancia(self, self.filas[idx])
        if dlg.result is not None:
            self.filas[idx] = {"id": self.filas[idx]["id"], **dlg.result}
            self.pintar()

    def quitar(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Seleccione un rango", "Seleccione un rango de la lista.", parent=self)
            return
        idx = self.tabla.index(sel[0])
        if messagebox.askyesno("Quitar rango", f"¿Quitar el rango de {self.filas[idx]['distancia_desde']:g} a {self.filas[idx]['distancia_hasta']:g} km?", parent=self):
            self.filas.pop(idx)
            self.pintar()

    @con_letrero("Guardando en la base de datos…")
    def guardar(self):
        conn = conectar_db()
        if not conn:
            messagebox.showwarning("Modo Lectura", "Sin conexión. No se puede guardar.", parent=self)
            return
        try:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM precios_viaje_distancia WHERE id_cliente=%s", (self.id_cliente,))
            for f in self.filas:
                cursor.execute('''
                    INSERT INTO precios_viaje_distancia
                    (id_cliente, distancia_desde, distancia_hasta, precio_normal, precio_domingo, precio_feriado)
                    VALUES (%s,%s,%s,%s,%s,%s)
                ''', (self.id_cliente, f["distancia_desde"], f["distancia_hasta"],
                      f["precio_normal"], f["precio_domingo"], f["precio_feriado"]))
            conn.commit()
            registrar_auditoria(self.app.usuario_activo, "Cobranza",
                                f"Configuró la tabla de precios por distancia del cliente '{self.nombre_cliente}'")
            messagebox.showinfo("Guardado", "Tabla de precios por distancia guardada.", parent=self)
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo guardar:\n{e}", parent=self)
        finally:
            liberar_conexion(conn)
        self.app.cargar_rangos_viaje()
        self.destroy()


# =========================================================
# 🚀 CALENDARIO AMIGABLE PARA ELEGIR FECHA
# =========================================================
class CalendarioPopup(ctk.CTkToplevel):
    def __init__(self, parent, entry, on_change=None, anio=None, mes=None, dias_resaltados=None,
                 feriados=None):
        super().__init__(parent)
        self.entry = entry
        self.on_change = on_change
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"
        self.title("Calendario")
        self.geometry("340x420")
        self.resizable(False, False)
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - 170
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - 210
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        hoy = datetime.now()
        # Abre en el mes/año seleccionado en el formulario (si se indican)
        self.anio = anio if anio else hoy.year
        self.mes = mes if mes else hoy.month
        self.dias_resaltados = dias_resaltados or {}  # {dia: categoria}
        # 🎌 Feriados conocidos: así el calendario pinta normal/domingo/feriado
        #    aunque se navegue a un mes que no esté en la tabla de días.
        self.feriados = feriados or {}

        f_nav = ctk.CTkFrame(self, fg_color="transparent")
        f_nav.pack(fill="x", padx=10, pady=(10, 2))
        ctk.CTkButton(f_nav, text="◀", width=38, command=self._mes_anterior).pack(side="left", padx=2)
        self.lbl_mes = ctk.CTkLabel(f_nav, text="", font=(familia_fuente, 14, "bold"), text_color="#1f538d")
        self.lbl_mes.pack(side="left", expand=True)
        ctk.CTkButton(f_nav, text="▶", width=38, command=self._mes_siguiente).pack(side="left", padx=2)

        self.frame_dias = ctk.CTkFrame(self, fg_color="transparent")
        self.frame_dias.pack(fill="both", expand=True, padx=10, pady=4)
        for i, nombre in enumerate(["Lu", "Ma", "Mi", "Ju", "Vi", "Sá", "Do"]):
            ctk.CTkLabel(self.frame_dias, text=nombre, font=(familia_fuente, 9, "bold"),
                         text_color="#7f8c8d").grid(row=0, column=i, padx=1, pady=2)

        # Leyenda de la quincena
        f_ley = ctk.CTkFrame(self, fg_color="transparent")
        f_ley.pack(fill="x", padx=12, pady=(0, 2))
        ctk.CTkLabel(f_ley, text="Quincena:", font=(familia_fuente, 9, "bold"),
                     text_color="#7f8c8d").pack(side="left", padx=(0, 4))
        for color, texto in (("#d0e4f7", "Lun–Sáb"), ("#fdebd0", "Domingo"), ("#f8d7da", "Feriado")):
            ctk.CTkLabel(f_ley, text="  ", width=20, height=14, fg_color=color,
                         corner_radius=2).pack(side="left", padx=(2, 2))
            ctk.CTkLabel(f_ley, text=texto, font=(familia_fuente, 9),
                         text_color="#555555").pack(side="left", padx=(0, 6))

        btn_hoy = ctk.CTkButton(self, text="Hoy", width=90, font=(familia_fuente, 11, "bold"),
                                fg_color="#34495e", hover_color="#2c3e50", command=self._ir_hoy)
        btn_hoy.pack(pady=(2, 10))
        self._pintar_mes()

    def _pintar_mes(self):
        for w in self.frame_dias.grid_slaves():
            try:
                if int(w.grid_info()["row"]) > 0:
                    w.destroy()
            except Exception:
                pass
        self.lbl_mes.configure(text=f"{NOMBRES_MESES[self.mes-1]} {self.anio}")
        primer = date(self.anio, self.mes, 1)
        ultimo = calendar.monthrange(self.anio, self.mes)[1]
        col_inicio = primer.weekday()  # 0 = lunes
        fila = 1
        for dia in range(1, ultimo + 1):
            col = (col_inicio + dia - 1) % 7
            if dia > 1 and col == 0:
                fila += 1
            # 🎨 Colorea cada día: normal (azul), domingo (naranja) o feriado (rojo)
            cat = self.dias_resaltados.get(dia)
            if not cat:
                try:
                    cat = clasificar_dia(date(self.anio, self.mes, dia), self.feriados)
                except Exception:
                    cat = None
            if cat == "festivo":
                fg_color, hover_color = "#d5f5e3", "#abebc6"
            elif cat == "feriado":
                fg_color, hover_color = "#f8d7da", "#e6b8ba"
            elif cat == "domingo":
                fg_color, hover_color = "#fdebd0", "#f2d3a3"
            elif cat == "normal":
                fg_color, hover_color = "#d0e4f7", "#b5d2ee"
            else:
                fg_color, hover_color = "#ffffff", "#d0e4f7"
            btn = ctk.CTkButton(self.frame_dias, text=str(dia), width=36, height=30,
                                font=("Helvetica" if sys.platform == "darwin" else "Arial", 10),
                                fg_color=fg_color, text_color="#000000", hover_color=hover_color,
                                command=lambda d=dia: self._elegir(d))
            btn.grid(row=fila, column=col, padx=1, pady=1)

    def _mes_anterior(self):
        if self.mes == 1:
            self.mes = 12
            self.anio -= 1
        else:
            self.mes -= 1
        self._pintar_mes()

    def _mes_siguiente(self):
        if self.mes == 12:
            self.mes = 1
            self.anio += 1
        else:
            self.mes += 1
        self._pintar_mes()

    def _ir_hoy(self):
        hoy = datetime.now()
        self.anio, self.mes = hoy.year, hoy.month
        self._pintar_mes()
        if hoy.day in self.dias_resaltados:
            self._elegir(hoy.day)

    def _elegir(self, dia):
        try:
            self.entry.delete(0, tk.END)
            self.entry.insert(0, date(self.anio, self.mes, dia).strftime("%d/%m/%Y"))
        except Exception:
            pass
        if self.on_change:
            try:
                self.on_change()
            except Exception:
                pass
        self.destroy()


# =========================================================
# 🚀 VENTANA DE REGISTROS DE QUINCENAS (Editar / Eliminar / PDF)
# =========================================================
class VentanaRegistrosCobranza(ctk.CTkToplevel):
    def __init__(self, parent, app):
        super().__init__(parent)
        self.app = app
        self.title("Registros de Cobranza Guardados")
        self.geometry("980x520")
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (980 // 2)
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (520 // 2)
            self.geometry(f"+{x}+{y}")
        except Exception:
            pass

        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"

        f_top = ctk.CTkFrame(self, fg_color="transparent")
        f_top.pack(fill="x", padx=15, pady=(12, 8))
        ctk.CTkLabel(f_top, text="📋 REGISTROS DE COBRANZA QUINCENAL",
                     font=(familia_fuente, 16, "bold"), text_color="#1f538d").pack(side="left")
        btn_ref = ctk.CTkButton(f_top, text="🔄 Actualizar", width=110,
                                font=(familia_fuente, 11, "bold"), fg_color="#7f8c8d",
                                hover_color="#606b6b", command=self.cargar_registros)
        btn_ref.pack(side="right")
        # 🔎 Filtro: todas / facturadas / por facturar
        self.filtro_facturado = ctk.CTkSegmentedButton(
            f_top, values=["Todas", "Facturadas", "Por facturar"],
            font=(familia_fuente, 10, "bold"),
            command=lambda _v: self.cargar_registros())
        self.filtro_facturado.set("Todas")
        self.filtro_facturado.pack(side="right", padx=(0, 10))

        f_tbl = ctk.CTkFrame(self, corner_radius=10)
        f_tbl.pack(fill="both", expand=True, padx=15, pady=5)

        columnas = ("id", "cliente", "ruc", "periodo", "quincena", "plan", "total", "estado", "registro")
        style = ttk.Style()
        if sys.platform == "darwin":
            style.theme_use("clam")
        style.configure("Treeview", background="#ffffff", foreground="#000000",
                        fieldbackground="#ffffff", rowheight=26, font=(familia_fuente, 10),
                        bordercolor="#e0e0e0", borderwidth=1)
        style.map("Treeview", background=[("selected", "#1f538d")],
                  foreground=[("selected", "#ffffff")])
        style.configure("Treeview.Heading", background="#f0f0f0", foreground="#000000",
                        font=(familia_fuente, 10, "bold"), bordercolor="#e0e0e0", borderwidth=1, relief="flat")

        self.tabla = ttk.Treeview(f_tbl, columns=columnas, show="headings", selectmode="browse",
                                  style="Treeview")
        self.tabla.heading("id", text="N°", anchor="center")
        self.tabla.heading("cliente", text="Cliente", anchor="center")
        self.tabla.heading("ruc", text="RUC", anchor="center")
        self.tabla.heading("periodo", text="Mes / Año", anchor="center")
        self.tabla.heading("quincena", text="Quincena", anchor="center")
        self.tabla.heading("plan", text="Plan", anchor="center")
        self.tabla.heading("total", text="Total", anchor="center")
        self.tabla.heading("estado", text="Estado", anchor="center")
        self.tabla.heading("registro", text="Registrado", anchor="center")
        self.tabla.column("id", width=45, anchor="center")
        self.tabla.column("cliente", width=200, anchor="w")
        self.tabla.column("ruc", width=105, anchor="center")
        self.tabla.column("periodo", width=105, anchor="center")
        self.tabla.column("quincena", width=85, anchor="center")
        self.tabla.column("plan", width=105, anchor="center")
        self.tabla.column("total", width=100, anchor="center")
        self.tabla.column("estado", width=100, anchor="center")
        self.tabla.column("registro", width=130, anchor="center")
        self.tabla.tag_configure("facturada", background="#d4f4dd", foreground="#14532d")
        self.tabla.tag_configure("por_facturar", background="#fde2e2", foreground="#7f1d1d")
        self.tabla.pack(side="left", fill="both", expand=True, padx=(10, 0), pady=10)
        scr = ttk.Scrollbar(f_tbl, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scr.set)
        scr.pack(side="right", fill="y", pady=10, padx=(0, 10))
        self.tabla.bind("<Double-1>", lambda e: self.editar_registro())

        # 🖱️ Al pasar el mouse por un registro se muestran las fechas de sus traslados
        self._fechas_cache = {}
        self._tip_fechas = None
        self._tip_item = None
        self.tabla.bind("<Motion>", self._mostrar_tip_fechas)
        self.tabla.bind("<Leave>", lambda _e: self._ocultar_tip_fechas())

        # 🎨 Leyenda de colores
        f_leyenda = ctk.CTkFrame(self, fg_color="transparent")
        f_leyenda.pack(fill="x", padx=15, pady=(0, 2))
        ctk.CTkLabel(f_leyenda, text="🟩 Verdes: ya facturadas",
                     font=(familia_fuente, 10, "bold"),
                     text_color="#14532d").pack(side="left")
        ctk.CTkLabel(f_leyenda, text="      🟥 Rojas: por facturar",
                     font=(familia_fuente, 10, "bold"),
                     text_color="#7f1d1d").pack(side="left")

        # 📤 Enviar el cálculo al cliente por correo o WhatsApp
        f_envio = ctk.CTkFrame(self, corner_radius=8, fg_color="#eef4f8")
        f_envio.pack(fill="x", padx=15, pady=(0, 2))
        ctk.CTkLabel(f_envio, text="📤 Enviar el registro seleccionado al cliente:",
                     font=(familia_fuente, 11, "bold"),
                     text_color="#1f538d").pack(side="left", padx=(10, 6))
        ctk.CTkButton(f_envio, text="📧 Correo electrónico", width=200, height=32,
                      font=(familia_fuente, 11, "bold"), fg_color="#2980b9",
                      hover_color="#1f618d",
                      command=self.enviar_correo).pack(side="left", padx=5, pady=6)
        ctk.CTkButton(f_envio, text="💬 WhatsApp", width=160, height=32,
                      font=(familia_fuente, 11, "bold"), fg_color="#27ae60",
                      hover_color="#1e8449",
                      command=self.enviar_whatsapp).pack(side="left", padx=5, pady=6)

        f_btns = ctk.CTkFrame(self, fg_color="transparent")
        f_btns.pack(fill="x", padx=15, pady=10)
        btn_edit = ctk.CTkButton(f_btns, text="✏️ Editar", width=140, font=(familia_fuente, 12, "bold"),
                                 fg_color="#34495e", hover_color="#2c3e50", command=self.editar_registro)
        btn_edit.pack(side="left", padx=5)
        btn_del = ctk.CTkButton(f_btns, text="❌ Eliminar", width=140, font=(familia_fuente, 12, "bold"),
                                fg_color="#e74c3c", hover_color="#c0392b", command=self.eliminar_registro)
        btn_del.pack(side="left", padx=5)
        btn_pdf = ctk.CTkButton(f_btns, text="📄 Ver / Generar PDF", width=170, font=(familia_fuente, 12, "bold"),
                                fg_color="#c0392b", hover_color="#922b21", command=self.ver_pdf)
        btn_pdf.pack(side="left", padx=5)
        btn_cerrar = ctk.CTkButton(f_btns, text="✖ Cerrar", width=110, font=(familia_fuente, 12, "bold"),
                                   fg_color="#7f8c8d", hover_color="#606b6b", command=self.destroy)
        btn_cerrar.pack(side="right", padx=5)

        self.cargar_registros()

    @con_letrero("Leyendo los registros guardados…")
    def cargar_registros(self):
        for item in self.tabla.get_children():
            self.tabla.delete(item)
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showwarning("Modo Lectura", "Sin conexión a la base de datos.", parent=self)
            return
        try:
            cursor = conn.cursor()
            filtro = getattr(self, "filtro_facturado", None)
            filtro = filtro.get() if filtro is not None else "Todas"
            condicion = ""
            if filtro == "Facturadas":
                condicion = " WHERE COALESCE(cc.facturado, FALSE) = TRUE"
            elif filtro == "Por facturar":
                condicion = " WHERE COALESCE(cc.facturado, FALSE) = FALSE"
            cursor.execute('''
                SELECT cc.id, cc.cliente_nombre, cc.cliente_ruc, cc.anio, cc.mes, cc.quincena,
                       cc.plan_cobro, cc.total, cc.fecha_registro,
                       COALESCE(cc.facturado, FALSE)
                FROM cobranza_quincenas cc
            ''' + condicion + " ORDER BY cc.id DESC")
            for r in cursor.fetchall():
                (id_rec, nom, ruc, anio, mes, quincena, plan, total,
                 fecha_reg, facturado) = r
                periodo = f"{NOMBRES_MESES[mes-1]} {anio}" if mes else ""
                # 🛣️ En el plan Por Punto o Viaje se cobra por MES: la quincena va en blanco
                if str(plan).strip() == "Por Punto o Viaje":
                    q_txt = ""
                else:
                    q_txt = "1ª (1-15)" if quincena == 1 else "2ª (16-fin)"
                es_facturada = bool(facturado)
                estado = "Facturada" if es_facturada else "Por facturar"
                tag = "facturada" if es_facturada else "por_facturar"
                self.tabla.insert("", tk.END, values=(
                    id_rec, nom, ruc, periodo, q_txt, plan, formatear_moneda(total),
                    estado, fecha_reg or ""
                ), tags=(tag,))
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron cargar los registros:\n{e}", parent=self)
        finally:
            liberar_conexion(conn)

    # =========================================================
    # 🖱️ Fechas de los traslados al pasar el mouse por un registro
    # =========================================================
    def _fechas_de_traslados(self, id_registro):
        """Devuelve [(fecha, categoria, cantidad), ...] de ese registro."""
        if id_registro in self._fechas_cache:
            return self._fechas_cache[id_registro]
        detalle = []
        conn = conectar_db(silencioso=True)
        if conn:
            try:
                with conn.cursor() as cursor:
                    cursor.execute("""
                        SELECT fecha, COALESCE(categoria, ''), COUNT(*)
                        FROM cobranza_viajes_detalle
                        WHERE id_cobranza = %s AND COALESCE(fecha, '') <> ''
                        GROUP BY fecha, COALESCE(categoria, '')
                        ORDER BY MIN(id)
                    """, (id_registro,))
                    detalle = [(str(f or "").strip(), str(c or "").strip(), int(n or 0))
                               for f, c, n in cursor.fetchall()]
            except Exception as error:
                print("[cobranza] fechas de traslados:", error)
            finally:
                liberar_conexion(conn)
        self._fechas_cache[id_registro] = detalle
        return detalle

    def _ocultar_tip_fechas(self):
        """Cierra el cuadro de fechas."""
        self._tip_item = None
        try:
            if self._tip_fechas is not None:
                self._tip_fechas.destroy()
        except Exception:
            pass
        self._tip_fechas = None

    def _mostrar_tip_fechas(self, evento):
        """Muestra un cuadro con las fechas de los traslados del registro señalado."""
        try:
            item = self.tabla.identify_row(evento.y)
        except Exception:
            item = ""
        if not item:
            self._ocultar_tip_fechas()
            return
        if item == self._tip_item and self._tip_fechas is not None:
            try:
                self._tip_fechas.geometry("+%d+%d" % (evento.x_root + 18, evento.y_root + 14))
                return
            except Exception:
                pass
        self._ocultar_tip_fechas()
        try:
            valores = self.tabla.item(item, "values")
            id_registro = int(str(valores[0]).strip())
        except Exception:
            return
        detalle = self._fechas_de_traslados(id_registro)
        if not detalle:
            return
        lineas = ["📅 Traslados del registro N° %s" % id_registro]
        total = 0
        for fecha, categoria, cantidad in detalle[:16]:
            total += cantidad
            etiqueta = "%s  (%d)" % (fecha, cantidad)
            if categoria and categoria.upper() not in ("NORMAL", "NORMALES"):
                etiqueta += "  · " + categoria
            lineas.append(etiqueta)
        if len(detalle) > 16:
            lineas.append("… y %d fecha(s) más" % (len(detalle) - 16))
        lineas.append("— %d traslado(s) en %d fecha(s)" % (total, len(detalle)))
        self._tip_item = item
        tip = tk.Toplevel(self)
        tip.overrideredirect(True)
        try:
            tip.attributes("-topmost", True)
        except Exception:
            pass
        ctk.CTkLabel(tip, text="\n".join(lineas), justify="left", anchor="w",
                     font=("Arial", 10), fg_color="#1f2937", text_color="#ffffff",
                     corner_radius=8).pack(ipadx=10, ipady=6)
        try:
            tip.geometry("+%d+%d" % (evento.x_root + 18, evento.y_root + 14))
        except Exception:
            pass
        self._tip_fechas = tip

    def _id_seleccionado(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Seleccione un registro", "Seleccione una quincena de la lista.", parent=self)
            return None
        return int(self.tabla.item(sel[0], "values")[0])

    def editar_registro(self):
        id_rec = self._id_seleccionado()
        if id_rec is None:
            return
        self.destroy()
        if self.app.cargar_registro(id_rec):
            self.app.abrir_asistente(editar=True)

    @con_letrero("Eliminando el registro…")
    def eliminar_registro(self):
        id_rec = self._id_seleccionado()
        if id_rec is None:
            return
        valores = self.tabla.item(self.tabla.selection()[0], "values")
        if not messagebox.askyesno("Confirmar Eliminación",
                                   f"¿Eliminar la quincena N° {id_rec} del cliente '{valores[1]}' ({valores[3]})?", parent=self):
            return
        conn = conectar_db()
        if not conn:
            messagebox.showwarning("Modo Lectura", "Sin conexión. No se puede eliminar.", parent=self)
            return
        pdf_ruta = ""
        try:
            cursor = conn.cursor()
            cursor.execute("SELECT pdf_ruta FROM cobranza_quincenas WHERE id=%s", (id_rec,))
            fila = cursor.fetchone()
            if fila:
                pdf_ruta = fila[0] or ""
            cursor.execute("DELETE FROM cobranza_detalle_dias WHERE id_cobranza=%s", (id_rec,))
            cursor.execute("DELETE FROM cobranza_quincena_unidades WHERE id_cobranza=%s", (id_rec,))
            cursor.execute("DELETE FROM cobranza_quincena_viajes WHERE id_cobranza=%s", (id_rec,))
            cursor.execute("DELETE FROM cobranza_viajes_detalle WHERE id_cobranza=%s", (id_rec,))
            cursor.execute("DELETE FROM cobranza_deducciones_detalle WHERE id_cobranza=%s", (id_rec,))
            cursor.execute("DELETE FROM cobranza_quincenas WHERE id=%s", (id_rec,))
            conn.commit()
            registrar_auditoria(self.app.usuario_activo, "Cobranza", f"Eliminó el cálculo de cobranza N° {id_rec}")
        except Exception as e:
            messagebox.showerror("Error", f"No se pudo eliminar:\n{e}", parent=self)
        finally:
            liberar_conexion(conn)

        from app_paths import resolver_ruta_archivo, eliminar_archivo
        pdf_ruta_real = resolver_ruta_archivo(pdf_ruta)
        if pdf_ruta_real:
            if messagebox.askyesno("Archivo PDF", "¿Eliminar también el archivo PDF del disco?", parent=self):
                try:
                    eliminar_archivo(pdf_ruta)
                except Exception:
                    pass
        self.cargar_registros()

    def ver_pdf(self):
        id_rec = self._id_seleccionado()
        if id_rec is None:
            return
        if not REPORTLAB_DISPONIBLE:
            messagebox.showerror("Falta ReportLab", "Instale las dependencias con: python instalar_dependencias.py", parent=self)
            return
        try:
            ruta = self.app._generar_pdf_desde_registro(id_rec)
        except Exception as e:
            messagebox.showerror("Error al generar el PDF", f"Ocurrió un error inesperado:\n{e}", parent=self)
            return
        if ruta:
            abrir_documento(ruta)

    # =========================================================
    # 📤 ENVIAR EL CÁLCULO POR CORREO O WHATSAPP
    # =========================================================
    def enviar_correo(self):
        """Envía el cálculo seleccionado al correo del cliente."""
        id_rec = self._id_seleccionado()
        if id_rec is None:
            return
        EnviadorCobranza(self, self.app).enviar_correo(id_rec)

    def enviar_whatsapp(self):
        """Envía el cálculo seleccionado por WhatsApp."""
        id_rec = self._id_seleccionado()
        if id_rec is None:
            return
        EnviadorCobranza(self, self.app).enviar_whatsapp(id_rec)


class EnviadorCobranza:
    """Envía un cálculo de cobranza guardado por correo o WhatsApp.

    Lo usan la ventana «Registros de Cobranza Guardados» y el paso 6 del
    asistente (después de guardar y generar el PDF).
    """

    def __init__(self, parent, app):
        self.parent = parent
        self.app = app

    # ---------- datos del registro ----------
    def datos(self, id_rec):
        """Datos del registro + contacto del cliente (correo y teléfono)."""
        datos = None
        conn = conectar_db(silencioso=True)
        if not conn:
            return None
        try:
            cursor = conn.cursor()
            cursor.execute('''
                SELECT id_cliente, COALESCE(cliente_nombre, ''), COALESCE(cliente_ruc, ''),
                       anio, mes, quincena, COALESCE(plan_cobro, ''), COALESCE(total, 0)
                FROM cobranza_quincenas WHERE id=%s
            ''', (id_rec,))
            fila = cursor.fetchone()
            if fila:
                datos = {"id_cliente": fila[0], "nombre": str(fila[1]),
                         "ruc": str(fila[2]), "anio": int(fila[3] or 0),
                         "mes": int(fila[4] or 0), "quincena": int(fila[5] or 1),
                         "plan": str(fila[6]), "total": float(fila[7] or 0)}
        except Exception as e:
            print("[cobranza] datos del registro:", e)
            datos = None
        finally:
            liberar_conexion(conn)
        if not datos:
            return None
        datos.update(_contacto_cliente(datos["id_cliente"], datos["ruc"]))
        return datos

    @staticmethod
    def periodo_texto(datos):
        """Periodo legible: 'Noviembre 2026' o 'Noviembre 2026 — 1ª quincena (1 al 15)'."""
        try:
            nombre_mes = NOMBRES_MESES[int(datos.get("mes") or 1) - 1]
        except Exception:
            nombre_mes = ""
        base = ("%s %s" % (nombre_mes, datos.get("anio", ""))).strip()
        if str(datos.get("plan") or "").strip() == "Por Punto o Viaje":
            return base
        try:
            es_primera = int(datos.get("quincena") or 1) == 1
        except Exception:
            es_primera = True
        quincena = "1ª quincena (1 al 15)" if es_primera else "2ª quincena (16 al fin)"
        return "%s — %s" % (base, quincena)

    def mensaje(self, datos):
        """Asunto y cuerpo del mensaje que se envía al cliente."""
        periodo = self.periodo_texto(datos)
        total_txt = formatear_moneda(datos.get("total") or 0)
        config = _cargar_config_local()
        empresa = str(config.get("razon_social_empresa", "") or "").strip()
        ruc_empresa = str(config.get("ruc_empresa", "") or "").strip()
        asunto = "Cálculo de cobranza — %s — %s" % (datos["nombre"], periodo)
        cuerpo = (
            "Estimado(s) %s:\n\n"
            "Le compartimos el cálculo de cobranza correspondiente a %s.\n\n"
            "Total a cobrar: %s\n\n"
            "Adjuntamos el detalle en PDF.\n\n"
            "Quedamos atentos a cualquier consulta.\n\n"
            "%s%s"
        ) % (datos["nombre"], periodo, total_txt, empresa,
             ("\nRUC: " + ruc_empresa) if ruc_empresa else "")
        return asunto, cuerpo

    def pdf(self, id_rec):
        """Genera (o reutiliza) el PDF del registro y devuelve su ruta."""
        if not REPORTLAB_DISPONIBLE:
            messagebox.showerror("Falta ReportLab",
                                 "Instale las dependencias con: python instalar_dependencias.py",
                                 parent=self.parent)
            return ""
        try:
            ruta = self.app._generar_pdf_desde_registro(id_rec)
        except Exception as e:
            messagebox.showerror("Error al generar el PDF",
                                 f"Ocurrió un error inesperado:\n{e}",
                                 parent=self.parent)
            return ""
        return ruta or ""

    # ---------- correo ----------
    def enviar_correo(self, id_rec, ruta=""):
        """Envía el cálculo al correo del cliente."""
        datos = self.datos(id_rec)
        if not datos:
            messagebox.showerror("Correo", "No se pudo leer el registro seleccionado.",
                                 parent=self.parent)
            return
        destino = str(datos.get("correo") or "").strip()
        if "@" not in destino:
            destino = simpledialog.askstring(
                "Correo del cliente",
                "El cliente «%s» no tiene un correo registrado.\n\n"
                "Escriba el correo de destino:" % datos["nombre"],
                parent=self.parent)
            destino = str(destino or "").strip()
            if not destino:
                return
            if "@" not in destino:
                messagebox.showwarning("Correo", "El correo escrito no es válido.",
                                       parent=self.parent)
                return
        ruta = ruta or self.pdf(id_rec)
        if not ruta:
            return
        asunto, cuerpo = self.mensaje(datos)
        config = _cargar_config_local()
        remitente = str(config.get("email_user", "") or "").strip()
        clave = str(config.get("email_pass", "") or "").strip()
        if remitente and clave:
            self._enviar_correo_smtp(destino, asunto, cuerpo, ruta, config, id_rec)
        else:
            self._abrir_correo_externo(
                destino, asunto, cuerpo, ruta,
                nota=("El envío directo, con el PDF ya adjunto, se activa al "
                      "configurar la cuenta de correo en «Configuración General»."))
            registrar_auditoria(self.app.usuario_activo, "Cobranza",
                                "Preparó en su gestor de correo el cálculo de cobranza N° %s para %s"
                                % (id_rec, destino))

    def _enviar_correo_smtp(self, destino, asunto, cuerpo, ruta, config, id_rec=None):
        """Envía el correo con el PDF adjunto (en segundo plano)."""
        servidor = str(config.get("email_smtp", "smtp.gmail.com") or "smtp.gmail.com").strip()
        try:
            puerto = int(str(config.get("email_port", "587") or "587"))
        except Exception:
            puerto = 587
        remitente = str(config.get("email_user", "") or "").strip()
        clave = str(config.get("email_pass", "") or "").strip()
        empresa = str(config.get("razon_social_empresa", "") or "").strip()

        def _enviar(estado):                      # 👈 hilo secundario (sin interfaz)
            try:
                msg = EmailMessage()
                msg["Subject"] = asunto
                msg["From"] = formataddr((empresa, remitente)) if empresa else remitente
                msg["To"] = destino
                msg.set_content(cuerpo)
                with open(ruta, "rb") as archivo:
                    msg.add_attachment(archivo.read(), maintype="application",
                                       subtype="pdf", filename=os.path.basename(ruta))
                if puerto == 465:
                    server = smtplib.SMTP_SSL(servidor, puerto, timeout=30)
                else:
                    server = smtplib.SMTP(servidor, puerto, timeout=30)
                try:
                    server.ehlo()
                    if puerto != 465:
                        try:
                            server.starttls()
                            server.ehlo()
                        except Exception:
                            pass
                    try:
                        server.login(remitente, clave)
                    except smtplib.SMTPAuthenticationError:
                        # Las claves de aplicación de Gmail se muestran con espacios:
                        # se prueban sin ellos antes de darse por vencido.
                        server.login(remitente, clave.replace(" ", ""))
                    server.send_message(msg)
                finally:
                    try:
                        server.quit()
                    except Exception:
                        pass
                estado["enviado"] = True
            except Exception as error:
                estado["error_envio"] = error

        def _terminar(estado):                    # 👈 hilo principal
            if estado.get("error_envio"):
                if messagebox.askyesno(
                        "No se pudo enviar",
                        "No se pudo enviar el correo:\n\n%s\n\n"
                        "¿Deseas abrir tu gestor de correo con el mensaje listo? "
                        "(el PDF se copia al portapapeles)" % estado["error_envio"],
                        parent=self.parent):
                    self._abrir_correo_externo(destino, asunto, cuerpo, ruta)
                return
            registrar_auditoria(self.app.usuario_activo, "Cobranza",
                                "Envió por correo el cálculo de cobranza N° %s a %s"
                                % (id_rec, destino))
            messagebox.showinfo("Correo enviado",
                                "El cálculo de cobranza se envió a:\n\n%s" % destino,
                                parent=self.parent)

        ejecutar_en_hilo(self.parent, _enviar, al_terminar=_terminar)

    def _abrir_correo_externo(self, destino, asunto, cuerpo, ruta, nota=""):
        """Abre el gestor de correo del equipo con el mensaje listo y el PDF copiado."""
        try:
            copiado = _copiar_archivo_portapapeles(ruta)
            if copiado:
                detalle = ("El PDF se copió al portapapeles: haz clic en el cuerpo del "
                           "correo y pégalo con Ctrl+V (Cmd+V en Mac) para adjuntarlo.")
            else:
                detalle = "Adjunta manualmente este archivo:\n%s" % ruta
            messagebox.showinfo(
                "Correo",
                "Se abrirá tu gestor de correo con el mensaje ya escrito.\n\n"
                + detalle + (("\n\n" + nota) if nota else ""),
                parent=self.parent)
            url = "mailto:%s?subject=%s&body=%s" % (
                urllib.parse.quote(destino), urllib.parse.quote(asunto),
                urllib.parse.quote(cuerpo))
            webbrowser.open(url)
        except Exception as error:
            messagebox.showerror("Correo",
                                 "No se pudo abrir el gestor de correo:\n%s" % error,
                                 parent=self.parent)

    # ---------- WhatsApp ----------
    def enviar_whatsapp(self, id_rec, ruta=""):
        """Abre WhatsApp (app o web) para elegir contacto o grupo.

        El mensaje va escrito y el PDF queda copiado al portapapeles para
        adjuntarlo con Ctrl+V. WhatsApp no permite adjuntar archivos
        automáticamente desde un enlace.
        """
        datos = self.datos(id_rec)
        if not datos:
            messagebox.showerror("WhatsApp", "No se pudo leer el registro seleccionado.",
                                 parent=self.parent)
            return
        ruta = ruta or self.pdf(id_rec)
        if not ruta:
            return
        config = _cargar_config_local()
        empresa = str(config.get("razon_social_empresa", "") or "").strip()
        saludo = str(datos.get("contacto") or "").strip()
        mensaje = (
            "%s\n\n"
            "Le compartimos el cálculo de cobranza de *%s* — *%s*.\n"
            "Total a cobrar: *%s*\n\n"
            "Le adjunto el detalle en PDF.\n\n"
            "%s"
        ) % (("Hola *%s* 👋" % saludo) if saludo else "Hola 👋",
             datos["nombre"], self.periodo_texto(datos),
             formatear_moneda(datos.get("total") or 0), empresa)
        copiado = _copiar_archivo_portapapeles(ruta)
        if copiado:
            messagebox.showinfo(
                "WhatsApp",
                "Se abrirá WhatsApp (la aplicación o la web) para que elijas "
                "el contacto o el grupo.\n\n"
                "El mensaje ya quedará escrito.\n"
                "El PDF se copió al portapapeles: en el chat haz clic en el cuadro de "
                "mensaje y pégalo con Ctrl+V (Cmd+V en Mac) para adjuntarlo.\n\n"
                "Nota: WhatsApp no permite adjuntar archivos automáticamente desde un enlace.",
                parent=self.parent)
        else:
            messagebox.showinfo(
                "WhatsApp",
                "Se abrirá WhatsApp (la aplicación o la web) para que elijas "
                "el contacto o el grupo.\n\n"
                "El mensaje ya quedará escrito.\n"
                "Adjunta manualmente este archivo:\n%s\n\n"
                "Nota: WhatsApp no permite adjuntar archivos automáticamente desde un enlace." % ruta,
                parent=self.parent)
        # Sin número de teléfono: WhatsApp abre el selector de chats para
        # elegir el contacto o el grupo de la lista.
        url = "https://wa.me/?text=%s" % urllib.parse.quote(mensaje)
        try:
            webbrowser.open(url)
        except Exception as error:
            messagebox.showerror("WhatsApp",
                                 "No se pudo abrir WhatsApp:\n%s" % error,
                                 parent=self.parent)
            return
        registrar_auditoria(self.app.usuario_activo, "Cobranza",
                            "Preparó envío por WhatsApp del cálculo de cobranza N° %s de %s "
                            "(selector de contacto/grupo)"
                            % (id_rec, datos.get("nombre") or ""))


# =========================================================
# ✏️ EDITAR UN TRASLADO O UNA DEDUCCIÓN YA REGISTRADA
# =========================================================
class DialogoEditarItem(ctk.CTkToplevel):
    """Corrige un traslado (o una deducción) ya registrado.

    Permite cambiar fecha, zona, cantidad, vehículo, motivo y el sobrecargo
    por tiempo de espera sin tener que quitarlo y volverlo a registrar.
    """

    def __init__(self, parent, app, registro, nombres_zonas, vehiculos,
                 es_viaje=True, al_guardar=None):
        super().__init__(parent)
        self.app = app
        self.registro = dict(registro or {})
        self.nombres_zonas = list(nombres_zonas or [])
        self.vehiculos = list(vehiculos or [])
        self.es_viaje = bool(es_viaje)
        self.al_guardar = al_guardar
        self.familia = "Helvetica" if sys.platform == "darwin" else "Arial"

        self.title("Editar traslado" if self.es_viaje else "Editar deducción")
        ancho, alto = (690, 345) if self.es_viaje else (690, 300)
        self.geometry("%dx%d" % (ancho, alto))
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        self.update_idletasks()
        try:
            x = parent.winfo_rootx() + (parent.winfo_width() // 2) - (ancho // 2)
            y = parent.winfo_rooty() + (parent.winfo_height() // 2) - (alto // 2)
            self.geometry("+%d+%d" % (max(0, x), max(0, y)))
        except Exception:
            pass
        try:
            self.bind("<Escape>", lambda _e: self.destroy())
        except Exception:
            pass

        f = ctk.CTkFrame(self, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f.pack(fill="both", expand=True, padx=16, pady=(16, 8))
        ctk.CTkLabel(f, text=("✏️ EDITAR TRASLADO" if self.es_viaje else "✏️ EDITAR DEDUCCIÓN"),
                     font=(self.familia, 14, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=16, pady=(12, 8))

        # ---- Fecha y zona ----
        fila = ctk.CTkFrame(f, fg_color="transparent")
        fila.pack(fill="x", padx=16, pady=(0, 8))
        ctk.CTkLabel(fila, text="Fecha:", font=(self.familia, 11, "bold")).pack(side="left")
        self.ent_fecha = ctk.CTkEntry(fila, width=120, placeholder_text="dd/mm/aaaa")
        self.ent_fecha.pack(side="left", padx=(4, 2))
        fecha = self.registro.get("fecha")
        self.ent_fecha.insert(0, fecha.strftime("%d/%m/%Y") if hasattr(fecha, "strftime")
                              else str(fecha or ""))
        self.ent_fecha.bind("<KeyRelease>", lambda _e: self._actualizar_monto())
        ctk.CTkButton(fila, text="📅", width=40, font=(self.familia, 12),
                      command=self._calendario).pack(side="left", padx=(0, 14))
        ctk.CTkLabel(fila, text="Zona:", font=(self.familia, 11, "bold")).pack(side="left")
        self.cmb_zona = ctk.CTkOptionMenu(fila, values=self.nombres_zonas or ["—"],
                                          width=230, font=(self.familia, 11),
                                          command=lambda _v: self._actualizar_monto())
        self.cmb_zona.pack(side="left", padx=(4, 0))
        zona_actual = str(self.registro.get("zona") or "").strip()
        if zona_actual in self.nombres_zonas:
            self.cmb_zona.set(zona_actual)
        elif self.nombres_zonas:
            self.cmb_zona.set(self.nombres_zonas[0])

        # ---- Cantidad / vehículo / motivo ----
        fila2 = ctk.CTkFrame(f, fg_color="transparent")
        fila2.pack(fill="x", padx=16, pady=(0, 8))
        if self.es_viaje:
            ctk.CTkLabel(fila2, text="Vehículo:",
                         font=(self.familia, 11, "bold")).pack(side="left")
            self.cmb_veh = ctk.CTkOptionMenu(
                fila2, values=self.vehiculos or ["— Sin vehículo —"],
                width=240, font=(self.familia, 11))
            self.cmb_veh.pack(side="left", padx=(4, 14))
            veh_actual = str(self.registro.get("vehiculo") or "")
            if veh_actual in self.vehiculos:
                self.cmb_veh.set(veh_actual)
            elif self.vehiculos:
                self.cmb_veh.set(self.vehiculos[0])
        ctk.CTkLabel(fila2, text="Cantidad:",
                     font=(self.familia, 11, "bold")).pack(side="left")
        self.cmb_cant = ctk.CTkComboBox(fila2, values=CANTIDADES_TRASLADO, width=90,
                                        justify="center", font=(self.familia, 11),
                                        dropdown_font=(self.familia, 11),
                                        command=lambda _v: self._actualizar_monto())
        self.cmb_cant.set("%g" % (float(self.registro.get("cantidad") or 0) or 1))
        self.cmb_cant.pack(side="left", padx=(4, 14))
        if not self.es_viaje:
            ctk.CTkLabel(fila2, text="Motivo:",
                         font=(self.familia, 11, "bold")).pack(side="left")
            self.ent_motivo = ctk.CTkEntry(fila2, width=320,
                                           placeholder_text="Ej.: servicio no realizado")
            self.ent_motivo.pack(side="left", padx=(4, 0))
            self.ent_motivo.insert(0, str(self.registro.get("motivo") or ""))

        # ---- Tiempo de espera (solo traslados) ----
        if self.es_viaje:
            fila3 = ctk.CTkFrame(f, fg_color="transparent")
            fila3.pack(fill="x", padx=16, pady=(0, 6))
            self.chk_espera = ctk.CTkCheckBox(
                fila3, text="⏱ Tiempo de espera superado",
                font=(self.familia, 11, "bold"),
                checkbox_width=18, checkbox_height=18,
                command=self._actualizar_monto)
            self.chk_espera.pack(side="left")
            if float(self.registro.get("espera_monto") or 0) > 0.005:
                self.chk_espera.select()
            ctk.CTkLabel(fila3, text="Sobrecargo:",
                         font=(self.familia, 11, "bold")).pack(side="left", padx=(14, 4))
            self.ent_pct = ctk.CTkEntry(fila3, width=60, justify="center")
            pct_actual = float(self.registro.get("espera_pct") or 0) or 10.0
            self.ent_pct.insert(0, "%g" % pct_actual)
            self.ent_pct.pack(side="left")
            self.ent_pct.bind("<KeyRelease>", lambda _e: self._actualizar_monto())
            ctk.CTkLabel(fila3, text="% del monto",
                         font=(self.familia, 10),
                         text_color="#555").pack(side="left", padx=(4, 0))

        self.lbl_monto = ctk.CTkLabel(f, text="", font=(self.familia, 12, "bold"),
                                      text_color="#27ae60")
        self.lbl_monto.pack(anchor="w", padx=16, pady=(2, 2))

        barra = ctk.CTkFrame(f, fg_color="transparent")
        barra.pack(fill="x", padx=16, pady=(4, 12))
        ctk.CTkButton(barra, text="💾 Guardar cambios", width=200, height=36,
                      font=(self.familia, 12, "bold"), fg_color="#27ae60",
                      hover_color="#1e8449",
                      command=self._guardar).pack(side="left", padx=(0, 8))
        ctk.CTkButton(barra, text="✖ Cancelar", width=130, height=36,
                      font=(self.familia, 12, "bold"), fg_color="#7f8c8d",
                      hover_color="#606b6b", command=self.destroy).pack(side="left")

        self._actualizar_monto()

    # ---------- utilidades ----------
    def _fecha(self):
        try:
            return datetime.strptime(str(self.ent_fecha.get()).strip(), "%d/%m/%Y").date()
        except Exception:
            return None

    def _calendario(self):
        try:
            try:
                anio_cal, mes_cal, _q = self.app.periodo_actual()
            except Exception:
                anio_cal, mes_cal = datetime.now().year, datetime.now().month
            CalendarioPopup(self, self.ent_fecha, self._actualizar_monto,
                            anio=anio_cal, mes=mes_cal,
                            dias_resaltados={d["fecha"].day: d["categoria"]
                                             for d in (getattr(self.app, "dias", []) or [])
                                             if d["fecha"].year == anio_cal
                                             and d["fecha"].month == mes_cal},
                            feriados=getattr(self.app, "feriados", {}) or {})
        except Exception as e:
            messagebox.showwarning("Calendario",
                                   "Escriba la fecha como dd/mm/aaaa." + chr(10) + str(e),
                                   parent=self)

    def _indice_zona(self):
        nombre = str(self.cmb_zona.get() or "").strip()
        if not nombre or nombre == "—":
            return None
        try:
            idx = self.nombres_zonas.index(nombre)
        except ValueError:
            return None
        if 0 <= idx < len(self.app.rangos_viaje):
            return idx
        return None

    def _cantidad(self):
        try:
            return float(str(self.cmb_cant.get()).replace(",", ".").strip() or 0)
        except Exception:
            return 0.0

    def _datos_calculados(self):
        """(fecha, idx, cant, categoria, rango, precio, monto) o None si falta algo."""
        fecha = self._fecha()
        idx = self._indice_zona()
        cant = self._cantidad()
        if fecha is None or idx is None or cant <= 0:
            return None
        rg = self.app.rangos_viaje[idx]
        cat = self.app._categoria_para_fecha(fecha)
        precio = float(rg.get("precio_%s" % cat) or 0)
        return fecha, idx, cant, cat, rg, precio, precio * cant

    def _actualizar_monto(self):
        datos = self._datos_calculados()
        if not datos:
            self.lbl_monto.configure(text="Monto: —", text_color="#7f8c8d")
            return
        _fecha, _idx, _cant, cat, _rg, _precio, monto = datos
        espera = 0.0
        if self.es_viaje and self.chk_espera.get():
            try:
                pct = float(str(self.ent_pct.get()).replace(",", ".").strip() or 0)
            except Exception:
                pct = 0.0
            if 0 < pct <= 100:
                espera = round(monto * pct / 100.0, 2)
        texto = "Monto: %s  ·  %s" % (formatear_moneda(monto),
                                      dict(CATEGORIAS).get(cat, cat))
        if espera > 0.005:
            texto += "  +  espera %s  =  %s" % (
                formatear_moneda(espera), formatear_moneda(monto + espera))
        self.lbl_monto.configure(text=texto, text_color="#27ae60")

    def _guardar(self):
        datos = self._datos_calculados()
        if not datos:
            if self._fecha() is None:
                return messagebox.showwarning(
                    "Fecha", "Escriba la fecha como dd/mm/aaaa.", parent=self)
            if self._indice_zona() is None:
                return messagebox.showwarning("Zona", "Elija la zona.", parent=self)
            return messagebox.showwarning(
                "Cantidad", "La cantidad debe ser mayor a 0 (puede ser 0.5).",
                parent=self)
        fecha, idx, cant, cat, rg, precio, monto = datos
        nuevos = {
            "fecha": fecha, "categoria": cat, "rango_idx": idx,
            "zona": str(rg.get("nombre") or ""),
            "precio": precio, "monto": monto, "cantidad": cant,
            "desde": rg.get("distancia_desde", 0),
            "hasta": rg.get("distancia_hasta", 0),
        }
        if self.es_viaje:
            vehiculo = str(self.cmb_veh.get() or "")
            nuevos["vehiculo"] = "" if vehiculo.startswith("—") else vehiculo
            espera_pct, espera_monto = 0.0, 0.0
            if self.chk_espera.get():
                try:
                    pct = float(str(self.ent_pct.get()).replace(",", ".").strip() or 0)
                except Exception:
                    pct = 0.0
                if not (0 < pct <= 100):
                    return messagebox.showwarning(
                        "Tiempo de espera",
                        "Escriba el porcentaje del sobrecargo (mayor a 0 y hasta 100).",
                        parent=self)
                espera_pct = pct
                espera_monto = round(monto * pct / 100.0, 2)
            nuevos["espera_pct"] = espera_pct
            nuevos["espera_monto"] = espera_monto
        else:
            nuevos["motivo"] = str(self.ent_motivo.get() or "").strip()
        if self.al_guardar:
            try:
                self.al_guardar(nuevos)
            except Exception as e:
                return messagebox.showerror(
                    "Editar", "No se pudo aplicar el cambio:\n%s" % e, parent=self)
        self.destroy()


# =========================================================
# 🧭 ASISTENTE PASO A PASO: CÁLCULO DE COBRANZA
# =========================================================
class AsistenteCobranza(ctk.CTkToplevel):
    """Guía paso a paso para generar un cálculo de cobranza.

    Reutiliza la lógica existente del módulo (clientes, unidades, días de la
    quincena, viajes, deducciones, guardado y PDF) para no duplicar cálculos.
    """

    PASOS = ("1. Cliente", "2. Configuración", "3. Periodo",
             "4. Registro", "5. Resumen", "6. Guardar y PDF")

    def _abrir_maximizado(self):
        """Abre la ventana ocupando toda la pantalla (maximizada)."""
        self.update_idletasks()
        alto_titulo = 0
        try:
            # se deja sitio para la barra de tareas / dock
            ancho = self.winfo_screenwidth()
            alto = self.winfo_screenheight() - 40
        except Exception:
            ancho, alto = 1280, 720
        logrado = False
        if sys.platform == "darwin":
            try:
                self.attributes("-zoomed", True)   # macOS
                logrado = True
            except Exception:
                logrado = False
        else:
            try:
                self.state("zoomed")               # Windows
                logrado = True
            except Exception:
                logrado = False
        if not logrado:
            try:
                self.geometry("%dx%d+0+0" % (ancho, alto))
            except Exception:
                self.geometry("1180x740")
        try:
            self.lift()
            self.focus_force()
        except Exception:
            pass
        self._maximizada = True

    def _tamano_minimo_restaurado(self):
        """Si se restaura la ventana, deja un tamaño usable."""
        try:
            if getattr(self, "_maximizada", False) and self.state() == "normal":
                self._maximizada = False
                self.geometry("1180x740")
        except Exception:
            pass

    def __init__(self, parent, app, editar=False):
        super().__init__(parent)
        self.app = app
        self.editando = bool(editar)
        self.familia = "Helvetica" if sys.platform == "darwin" else "Arial"
        self.paso = 0

        self.title("Asistente de Cálculo de Cobranza — paso a paso")
        self.minsize(860, 580)
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        # 🖥️ La ventana se abre MAXIMIZADA (Windows: zoomed · macOS: zoomed)
        self._abrir_maximizado()

        # Si el usuario la restaura, vuelve a un tamaño cómodo
        try:
            self.after(400, lambda: self._tamano_minimo_restaurado())
        except Exception:
            pass

        # ---- Encabezado ----
        f_top = ctk.CTkFrame(self, fg_color="#1f538d", corner_radius=0)
        f_top.pack(fill="x")
        ctk.CTkLabel(f_top, text="🧭 ASISTENTE DE CÁLCULO DE COBRANZA",
                     font=(self.familia, 16, "bold"),
                     text_color="white").pack(anchor="w", padx=18, pady=(12, 2))
        ctk.CTkLabel(f_top, text="Sigue los 6 pasos y el sistema calculará y generará el PDF por ti.",
                     font=(self.familia, 11),
                     text_color="#d6e4f5").pack(anchor="w", padx=18, pady=(0, 10))
        if self.editando:
            ctk.CTkLabel(
                f_top,
                text="✏️ Editando el registro N° %s — al guardar se actualiza ese cálculo."
                     % (getattr(app, "registro_editando", "") or ""),
                font=(self.familia, 12, "bold"),
                text_color="#ffe08a").pack(anchor="w", padx=18, pady=(0, 10))

        # ---- Indicador de pasos ----
        self.f_pasos = ctk.CTkFrame(self, fg_color="#ececec", corner_radius=0)
        self.f_pasos.pack(fill="x")
        self.chips = []
        for i, nombre in enumerate(self.PASOS):
            chip = ctk.CTkLabel(self.f_pasos, text=nombre, font=(self.familia, 11, "bold"),
                                corner_radius=8, width=145, height=26)
            chip.pack(side="left", padx=(8 if i == 0 else 3, 3), pady=8)
            self.chips.append(chip)

        # ---- Cuerpo ----
        self.cuerpo = ctk.CTkScrollableFrame(self, fg_color="transparent")
        self.cuerpo.pack(fill="both", expand=True, padx=10, pady=8)

        # ---- Pie de navegación ----
        f_pie = ctk.CTkFrame(self, fg_color="transparent")
        f_pie.pack(fill="x", padx=14, pady=(0, 12))
        self.btn_atras = ctk.CTkButton(f_pie, text="◀ Anterior", width=130,
                                       font=(self.familia, 12, "bold"), fg_color="#7f8c8d",
                                       hover_color="#606b6b", command=self._atras)
        self.btn_atras.pack(side="left")
        self.btn_reiniciar = ctk.CTkButton(f_pie, text="↺ Reiniciar", width=120,
                                           font=(self.familia, 12, "bold"), fg_color="#e67e22",
                                           hover_color="#d35400", command=self._reiniciar)
        self.btn_reiniciar.pack(side="left", padx=8)
        if self.editando:
            self.btn_reiniciar.pack_forget()   # editar un registro no se "reinicia"
        ctk.CTkButton(f_pie, text="✖ Cerrar", width=110,
                      font=(self.familia, 12, "bold"), fg_color="#34495e",
                      hover_color="#2c3e50", command=self.destroy).pack(side="right")
        self.btn_siguiente = ctk.CTkButton(f_pie, text="Siguiente ▶", width=180,
                                           font=(self.familia, 12, "bold"), fg_color="#27ae60",
                                           hover_color="#1e8449", command=self._siguiente)
        self.btn_siguiente.pack(side="right", padx=8)

        self._vivo = True
        self._ir_a(0)
        self._programar(1200, self._mantener_grab)
        self.protocol("WM_DELETE_WINDOW", self.destroy)

    # ---------------- Ciclo de vida ----------------
    def _programar(self, ms, funcion):
        """Programa una tarea solo si el asistente sigue abierto (evita errores al cerrar)."""
        try:
            if getattr(self, "_vivo", False) and self.winfo_exists():
                self.after(ms, funcion)
        except Exception:
            pass

    def destroy(self):
        self._vivo = False
        try:
            super().destroy()
        except Exception:
            pass

    # ---------------- Navegación ----------------
    def _mantener_grab(self):
        """Mantiene el asistente al frente sin robar el foco a sus diálogos hijos."""
        if not getattr(self, "_vivo", False):
            return
        try:
            if not self.winfo_exists():
                return
            if self.grab_current() is None:
                self.grab_set()
        except Exception:
            return
        self._programar(1200, self._mantener_grab)

    def _pintar_chips(self):
        for i, chip in enumerate(self.chips):
            if i == self.paso:
                chip.configure(fg_color="#1f538d", text_color="white")
            elif i < self.paso:
                chip.configure(fg_color="#27ae60", text_color="white")
            else:
                chip.configure(fg_color="#dcdcdc", text_color="#555555")

    def _limpiar(self):
        for w in self.cuerpo.winfo_children():
            w.destroy()

    def _scroll_arriba(self):
        """Sube el desplazamiento al inicio del paso actual.

        Sin esto, al pasar de un paso largo (p. ej. Registro) a otro más corto
        (Resumen), el marco quedaba desplazado abajo y el paso nuevo se veía en blanco.
        """
        try:
            self.cuerpo.update_idletasks()
        except Exception:
            pass
        self._scroll_inicio()
        self._programar(30, self._scroll_inicio)
        self._programar(120, self._scroll_inicio)

    def _scroll_inicio(self):
        try:
            self.cuerpo._parent_canvas.yview_moveto(0.0)
        except Exception:
            try:
                self.cuerpo.yview_moveto(0.0)
            except Exception:
                pass
        try:
            if getattr(self.cuerpo, "_scrollbar", None) is not None:
                self.cuerpo._scrollbar.set(0.0, 1.0)
        except Exception:
            pass

    def _ir_a(self, idx):
        self.paso = max(0, min(idx, len(self.PASOS) - 1))
        self._limpiar()
        [self._paso_cliente, self._paso_config, self._paso_periodo,
         self._paso_registro, self._paso_resumen, self._paso_guardar][self.paso]()
        self._pintar_chips()
        self.btn_atras.configure(state=("normal" if self.paso > 0 else "disabled"))
        if self.paso == len(self.PASOS) - 1:
            self.btn_siguiente.configure(text="✅ Finalizar", fg_color="#c0392b", hover_color="#922b21")
        else:
            self.btn_siguiente.configure(text="Siguiente ▶", fg_color="#27ae60", hover_color="#1e8449")
        # Cada paso se muestra desde el inicio (si no, el paso nuevo sale en blanco
        # cuando el anterior estaba desplazado hacia abajo).
        self._scroll_arriba()

    def _atras(self):
        self._ir_a(self.paso - 1)

    def _siguiente(self):
        if self.paso == len(self.PASOS) - 1:
            self.destroy()
            return
        if not self._validar_paso():
            return
        self._ir_a(self.paso + 1)

    def _validar_paso(self):
        if self.paso == 0 and not self.app.cliente_id:
            messagebox.showwarning("Falta el cliente",
                                   "Selecciona un cliente para continuar.", parent=self)
            return False
        if self.paso == 1:
            if self.app.plan_cobro == "Por Hora" and not self.app.unidades:
                return messagebox.askyesno(
                    "Sin unidades asignadas",
                    "Este cliente todavía no tiene unidades asignadas.\n\n¿Deseas continuar de todos modos?",
                    parent=self)
            if self.app.plan_cobro == "Por Punto o Viaje" and not getattr(self.app, "rangos_viaje", []):
                return messagebox.askyesno(
                    "Sin precios por distancia",
                    "Este cliente todavía no tiene tabla de precios por distancia.\n\n¿Deseas continuar de todos modos?",
                    parent=self)
        if self.paso == 2 and not self.app.dias:
            messagebox.showwarning("Falta la quincena",
                                   "Presiona «🔎 Buscar días de la quincena» para continuar.", parent=self)
            return False
        return True

    def _reiniciar(self):
        if messagebox.askyesno("Reiniciar asistente", "¿Empezar de nuevo desde el paso 1?", parent=self):
            try:
                self.app.limpiar_formulario()
            except Exception:
                pass
            self._ir_a(0)

    # ---------------- Utilidades de UI ----------------
    def _titulo(self, titulo, ayuda=""):
        ctk.CTkLabel(self.cuerpo, text=titulo, font=(self.familia, 15, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=8, pady=(10, 2))
        if ayuda:
            ctk.CTkLabel(self.cuerpo, text=ayuda, font=(self.familia, 11), text_color="#555555",
                         wraplength=880, justify="left").pack(anchor="w", padx=8, pady=(0, 4))

    def _tarjeta(self, titulo=""):
        f = ctk.CTkFrame(self.cuerpo, corner_radius=10, border_width=1, border_color="#e0e0e0")
        f.pack(fill="x", padx=6, pady=8)
        if titulo:
            ctk.CTkLabel(f, text=titulo, font=(self.familia, 12, "bold"),
                         text_color="#1f538d").pack(anchor="w", padx=15, pady=(12, 2))
        return f

    # ---------------- PASO 1: Cliente ----------------
    def _paso_cliente(self):
        if self.editando:
            self._titulo("Paso 1 de 6 — Cliente del registro",
                         "Estás editando un cálculo guardado: el cliente no se puede cambiar.")
        else:
            self._titulo("Paso 1 de 6 — Elige el cliente",
                         "Selecciona el cliente al que le vas a calcular la cobranza.")
        f = self._tarjeta()
        ctk.CTkLabel(f, text="👤 Cliente:", font=(self.familia, 12, "bold")).pack(
            anchor="w", padx=15, pady=(10, 4))
        try:
            valores = list(self.app.combo_cliente.cget("values"))
        except Exception:
            valores = ["— Seleccione un cliente —"]
        self.combo_cli = ctk.CTkComboBox(f, values=valores, width=680, font=(self.familia, 12),
                                         state="readonly", command=self._elegir_cliente)
        self.combo_cli.pack(anchor="w", padx=15, pady=(0, 6))
        if self.editando:
            try:
                self.combo_cli.configure(state="disabled")
            except Exception:
                pass
        try:
            self.combo_cli.set(self.app.combo_cliente.get())
        except Exception:
            pass
        self.lbl_cli = ctk.CTkLabel(f, text="", font=(self.familia, 11), justify="left",
                                    text_color="#333333", wraplength=880)
        self.lbl_cli.pack(anchor="w", padx=15, pady=(4, 12))
        self._refrescar_cliente()

    def _elegir_cliente(self, valor):
        try:
            self.app.combo_cliente.set(valor)
            self.app.on_cliente_seleccionado(valor)
        except Exception as e:
            messagebox.showerror("Error al cargar el cliente", str(e), parent=self)
        self._refrescar_cliente()

    def _refrescar_cliente(self):
        try:
            if not self.app.cliente_id:
                self.lbl_cli.configure(text="Aún no has elegido un cliente.")
                return
            datos = [f"Cliente: {self.app.cliente_nombre}", f"RUC: {self.app.cliente_ruc}",
                     f"Plan de cobro: {self.app.plan_cobro}"]
            if getattr(self.app, "cliente_direccion", ""):
                datos.append(f"Dirección: {self.app.cliente_direccion}")
            self.lbl_cli.configure(text="      ".join(datos))
        except Exception:
            pass

    # ---------------- PASO 2: Configuración ----------------
    def _paso_config(self):
        if self.app.plan_cobro == "Por Hora":
            self._titulo("Paso 2 de 6 — Unidades, precios y horas al día",
                         "Cada unidad del cliente maneja sus propios precios (normal, domingo, feriado) "
                         "y su cantidad de horas al día.")
        else:
            tiene_zonas = any(rg.get("es_zona") for rg in (getattr(self.app, "rangos_viaje", []) or []))
            if tiene_zonas:
                self._titulo("Paso 2 de 6 — Precios por ZONA",
                             "Este cliente cobra por ZONA: cada zona tiene su precio normal, domingo y feriado.")
            else:
                self._titulo("Paso 2 de 6 — Precios por ZONA o distancia",
                             "Configura las ZONAS (recomendado) o, si el cliente ya usa distancias, "
                             "mantén la tabla Distancia → Precio.")
        f = self._tarjeta()
        fx = ctk.CTkFrame(f, fg_color="transparent")
        fx.pack(fill="x", padx=15, pady=(12, 4))
        if self.app.plan_cobro == "Por Hora":
            if self.editando:
                # ✏️ Un registro guardado se edita con SUS unidades: no se recarga
                #    la configuración actual del cliente (podría haber cambiado).
                ctk.CTkLabel(fx, text="✏️ Unidad del cálculo:",
                             font=(self.familia, 11, "bold")).pack(side="left")
                nombres = [str(u.get("unidad") or "") for u in (self.app.unidades or [])]
                self.cmb_unidad_edit = ctk.CTkOptionMenu(
                    fx, values=(nombres or ["(sin unidades)"]), width=330,
                    font=(self.familia, 11))
                self.cmb_unidad_edit.set((nombres or ["(sin unidades)"])[0])
                self.cmb_unidad_edit.pack(side="left", padx=(6, 8))
                ctk.CTkButton(fx, text="✏️ Editar unidad", width=150, height=32,
                              font=(self.familia, 11, "bold"), fg_color="#e67e22",
                              hover_color="#d35400",
                              command=self._editar_unidad_editando).pack(side="left")
            else:
                ctk.CTkButton(fx, text="🚗 Configurar unidades y precios", width=420, height=38,
                              font=(self.familia, 12, "bold"), fg_color="#e67e22", hover_color="#d35400",
                              command=self._abrir_unidades).pack(side="left")
        else:
            ctk.CTkButton(fx, text="🏷️ Configurar zonas y precios", width=340, height=38,
                          font=(self.familia, 12, "bold"), fg_color="#16a085", hover_color="#11806a",
                          command=self._abrir_zonas).pack(side="left")
            ctk.CTkButton(fx, text="📏 Usar distancias", width=190, height=38,
                          font=(self.familia, 11, "bold"), fg_color="#8e44ad", hover_color="#6c3483",
                          command=self._abrir_precios).pack(side="left", padx=(8, 0))
        ctk.CTkButton(fx, text="🔄 Actualizar resumen", width=190, height=38,
                      font=(self.familia, 11, "bold"), fg_color="#7f8c8d", hover_color="#606b6b",
                      command=self._refrescar_config).pack(side="left", padx=10)
        # ⏱️ Las horas de feriado se cargan como HORAS EXTRAS con la fecha del feriado
        ctk.CTkLabel(fx, text="Las horas de feriado se registran en Horas Extras",
                     font=(self.familia, 10, "italic"), text_color="#7f8c8d").pack(
            side="left", padx=(0, 10))
        self.lbl_cfg = ctk.CTkLabel(f, text="", font=(self.familia, 11), justify="left",
                                    text_color="#333333", wraplength=880)
        self.lbl_cfg.pack(anchor="w", padx=15, pady=(6, 2))
        self.lbl_aviso_cfg = ctk.CTkLabel(f, text="", font=(self.familia, 11, "bold"),
                                          text_color="#922b21", justify="left",
                                          wraplength=880)
        self.lbl_aviso_cfg.pack(anchor="w", padx=15, pady=(0, 10))
        self._refrescar_config()

    def _editar_unidad_editando(self):
        """✏️ Edita precios/horas/deducciones de una unidad del registro cargado."""
        try:
            nombre = str(self.cmb_unidad_edit.get() or "")
        except Exception:
            nombre = ""
        for i, u in enumerate(getattr(self.app, "unidades", []) or []):
            if str(u.get("unidad") or "") != nombre:
                continue
            try:
                dlg = DialogoUnidad(self, u, self.app.plan_cobro, con_deducciones=True,
                                    app=self.app)
                if dlg.result is not None:
                    self.app.unidades[i] = dlg.result
                    self.app.pintar_unidades()
                    self.app.recalcular()
                    self._refrescar_config()
            except Exception as e:
                messagebox.showerror("Unidad", "No se pudo editar la unidad:\n%s" % e,
                                     parent=self)
            return

    def _abrir_unidades(self):
        if not self.app.cliente_id:
            messagebox.showwarning("Falta el cliente", "Primero elige un cliente (paso 1).", parent=self)
            return
        try:
            VentanaUnidadesCliente(self, self.app, self.app.cliente_id, self.app.cliente_nombre)
        except Exception as e:
            messagebox.showerror("Error", str(e), parent=self)
        self._programar(1200, self._refrescar_config)

    def _abrir_horas_feriado(self):
        """Abre la ventana de horas por feriado desde el asistente."""
        try:
            self.app.abrir_horas_feriado()
        except Exception as e:
            messagebox.showerror("Horas por feriado", str(e), parent=self)
        self._programar(800, self._refrescar_config)

    def _abrir_zonas(self):
        """🏷️ Zonas del cliente (precio normal, domingo y feriado)."""
        if not self.app.cliente_id:
            messagebox.showwarning("Falta el cliente", "Primero elige un cliente (paso 1).",
                                   parent=self)
            return
        try:
            VentanaZonasPrecio(self, self.app, self.app.cliente_id, self.app.cliente_nombre)
        except Exception as e:
            messagebox.showerror("Zonas", "No se pudo abrir las zonas:" + chr(10) + str(e),
                                 parent=self)
            return
        self._refrescar_config()

    def _abrir_precios(self):
        if not self.app.cliente_id:
            messagebox.showwarning("Falta el cliente", "Primero elige un cliente (paso 1).", parent=self)
            return
        try:
            VentanaPreciosDistancia(self, self.app, self.app.cliente_id, self.app.cliente_nombre)
        except Exception as e:
            messagebox.showerror("Error", str(e), parent=self)
        self._programar(1200, self._refrescar_config)

    @con_letrero("Leyendo la configuración del cliente…")
    def _refrescar_config(self):
        if not getattr(self, "_vivo", False):
            return
        if not self.editando:
            try:
                self.app.cargar_unidades_cliente()
                if self.app.plan_cobro == "Por Punto o Viaje":
                    self.app.cargar_rangos_viaje()
            except Exception:
                pass
        lineas = []
        if self.app.plan_cobro == "Por Hora":
            if not self.app.unidades:
                lineas.append("⚠️ Este cliente todavía NO tiene unidades asignadas.")
                lineas.append("    Usa el botón «🚗 Configurar unidades y precios».")
            else:
                lineas.append(f"✔ {len(self.app.unidades)} unidad(es) asignada(s):")
                for u in self.app.unidades:
                    lineas.append(
                        "    • " + str(u["unidad"]) + "  —  " + f"{float(u['horas_dia'] or 0):g} h/día  —  "
                        + "normal " + formatear_moneda(u["precio_normal"])
                        + ", domingo " + formatear_moneda(u["precio_domingo"])
                        + ", feriado " + formatear_moneda(u["precio_feriado"]))
        else:
            rangos = getattr(self.app, "rangos_viaje", [])
            if not rangos:
                lineas.append("⚠️ Este cliente todavía NO tiene zonas ni precios por distancia.")
                lineas.append("    Usa el botón «🏷️ Configurar zonas y precios».")
            else:
                es_zona = any(rg.get("es_zona") for rg in rangos)
                lineas.append(("✔ %d ZONA(S) con precio:" if es_zona
                               else "✔ %d rango(s) de distancia:") % len(rangos))
                for rg in rangos:
                    nombre = (rg.get("nombre") or
                              _etiqueta_rango(rg))
                    lineas.append(
                        "    • " + str(nombre)
                        + "  —  normal " + formatear_moneda(rg["precio_normal"])
                        + ", domingo " + formatear_moneda(rg["precio_domingo"])
                        + ", feriado " + formatear_moneda(rg["precio_feriado"]))
        try:
            self.lbl_cfg.configure(text="\n".join(lineas))
        except Exception:
            pass
        try:
            self.lbl_aviso_cfg.configure(
                text=texto_aviso_choferes(getattr(self.app, "unidades", None)))
        except Exception:
            pass

    # ---------------- PASO 3: Periodo ----------------
    def _paso_periodo(self):
        self._por_mes = (self.app.plan_cobro == "Por Punto o Viaje")
        if self._por_mes:
            self._titulo("Paso 3 de 6 — Elige el MES y los feriados",
                         "Cobro por punto: se toman TODOS los días del mes. Elige mes y año, "
                         "busca los días y marca o quita feriados si hace falta "
                         "(los domingos y días normales se clasifican solos).")
        else:
            self._titulo("Paso 3 de 6 — Elige el periodo y los feriados",
                         "Selecciona mes, año y quincena, busca los días y marca o quita los feriados "
                         "que necesites. Puedes seleccionar varios días a la vez (Ctrl o Shift).")
        f = self._tarjeta()
        fila = ctk.CTkFrame(f, fg_color="transparent")
        fila.pack(fill="x", padx=15, pady=(12, 6))
        ctk.CTkLabel(fila, text="📅 Mes:", font=(self.familia, 12, "bold")).pack(side="left", padx=(0, 4))
        self.cmb_mes = ctk.CTkOptionMenu(fila, values=list(self.app.combo_mes.cget("values")),
                                         width=180, font=(self.familia, 12))
        self.cmb_mes.set(self.app.combo_mes.get())
        self.cmb_mes.pack(side="left", padx=(0, 16))
        ctk.CTkLabel(fila, text="Año:", font=(self.familia, 12, "bold")).pack(side="left", padx=(0, 4))
        self.cmb_anio = ctk.CTkOptionMenu(fila, values=list(self.app.combo_anio.cget("values")),
                                          width=100, font=(self.familia, 12))
        self.cmb_anio.set(self.app.combo_anio.get())
        self.cmb_anio.pack(side="left", padx=(0, 16))
        self.cmb_quin = None
        if not self._por_mes:
            # 🕐 Plan Por Hora: se mantiene igual que siempre (con quincena)
            ctk.CTkLabel(fila, text="Quincena:", font=(self.familia, 12, "bold")).pack(side="left", padx=(0, 4))
            self.cmb_quin = ctk.CTkOptionMenu(fila, values=list(self.app.combo_quincena.cget("values")),
                                              width=200, font=(self.familia, 12))
            self.cmb_quin.set(self.app.combo_quincena.get())
            self.cmb_quin.pack(side="left")
        else:
            ctk.CTkLabel(fila, text="🗓️ Se usarán todos los días del mes",
                         font=(self.familia, 11, "bold"),
                         text_color="#1e8449").pack(side="left", padx=(8, 0))
        ctk.CTkButton(f, text=("🔎 Buscar los días del mes (internet)" if self._por_mes
                               else "🔎 Buscar días de la quincena (internet)"), width=360, height=38,
                      font=(self.familia, 12, "bold"), fg_color="#1f538d", hover_color="#163b65",
                      command=self._buscar_dias).pack(anchor="w", padx=15, pady=(8, 4))

        # ---- Tabla de días: marcar/quitar feriados a mano ----
        ctk.CTkLabel(f, text=("📆 Días del MES — selecciona uno o varios para marcar como feriado:"
                              if self._por_mes else
                              "📆 Días de la quincena — selecciona uno o varios para marcar como feriado:"),
                     font=(self.familia, 11, "bold"), text_color="#1f538d").pack(
            anchor="w", padx=15, pady=(8, 2))
        f_t = ctk.CTkFrame(f, fg_color="transparent")
        f_t.pack(fill="x", padx=15, pady=(0, 4))
        f_t.columnconfigure(0, weight=1)
        cols_dias = ("fecha", "dia", "categoria", "feriado")
        self.tabla_dias_asist = ttk.Treeview(f_t, columns=cols_dias, show="headings",
                                             selectmode="extended", style="Treeview", height=7)
        for col, txt, w, anc in (("fecha", "Fecha", 100, "center"), ("dia", "Día", 110, "center"),
                                 ("categoria", "Categoría", 190, "center"),
                                 ("feriado", "Feriado", 300, "w")):
            self.tabla_dias_asist.heading(col, text=txt, anchor="center")
            self.tabla_dias_asist.column(col, width=w, anchor=anc)
        self.tabla_dias_asist.grid(row=0, column=0, sticky="nsew")
        scr_dias = ttk.Scrollbar(f_t, orient="vertical", command=self.tabla_dias_asist.yview)
        self.tabla_dias_asist.configure(yscrollcommand=scr_dias.set)
        scr_dias.grid(row=0, column=1, sticky="ns")
        self.tabla_dias_asist.bind("<MouseWheel>", self._scroll_solo_tabla_dias_asist)
        self.tabla_dias_asist.bind("<Button-4>", self._scroll_solo_tabla_dias_asist)
        self.tabla_dias_asist.bind("<Button-5>", self._scroll_solo_tabla_dias_asist)

        # ---- Acciones de feriados ----
        f_f = ctk.CTkFrame(f, fg_color="transparent")
        f_f.pack(fill="x", padx=15, pady=(4, 4))
        ctk.CTkLabel(f_f, text="Nombre del feriado (opcional):",
                     font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.ent_nombre_feriado = ctk.CTkEntry(f_f, width=250,
                                               placeholder_text="Ej.: Aniversario de la empresa")
        self.ent_nombre_feriado.pack(side="left", padx=(0, 12))
        ctk.CTkButton(f_f, text="🎌 Marcar como feriado", width=190, height=32,
                      font=(self.familia, 11, "bold"), fg_color="#e67e22", hover_color="#d35400",
                      command=self._marcar_feriado_asist).pack(side="left", padx=(0, 6))
        ctk.CTkButton(f_f, text="↩️ Quitar feriado", width=160, height=32,
                      font=(self.familia, 11, "bold"), fg_color="#7f8c8d", hover_color="#606b6b",
                      command=self._quitar_feriado_asist).pack(side="left", padx=(0, 6))
        ctk.CTkButton(f_f, text="♻️ Restablecer (internet)", width=200, height=32,
                      font=(self.familia, 11, "bold"), fg_color="#8e44ad", hover_color="#6c3483",
                      command=self._restablecer_feriados_asist).pack(side="left")

        self.lbl_dias = ctk.CTkLabel(f, text="", font=(self.familia, 11), justify="left",
                                     text_color="#333333", wraplength=880)
        self.lbl_dias.pack(anchor="w", padx=15, pady=(8, 12))
        self._refrescar_dias()

    def _scroll_solo_tabla_dias_asist(self, event):
        """Desplaza solo la tabla de días del asistente (la rueda no mueve la ventana)."""
        try:
            if event.num == 4:
                self.tabla_dias_asist.yview_scroll(-3, "units")
            elif event.num == 5:
                self.tabla_dias_asist.yview_scroll(3, "units")
            else:
                delta = int(-1 * (event.delta / 120))
                self.tabla_dias_asist.yview_scroll(delta, "units")
        except Exception:
            pass
        return "break"

    def _refrescar_tabla_dias_asist(self):
        """Repinta la tabla de días del paso 3 conservando la selección."""
        if not hasattr(self, "tabla_dias_asist") or not getattr(self, "_vivo", False):
            return
        previas = set()
        try:
            for it in self.tabla_dias_asist.selection():
                previas.add(int(it))
        except Exception:
            previas = set()
        try:
            for it in self.tabla_dias_asist.get_children():
                self.tabla_dias_asist.delete(it)
            for i, d in enumerate(self.app.dias):
                self.tabla_dias_asist.insert("", tk.END, iid=str(i), values=(
                    d["fecha"].strftime("%d/%m/%Y"),
                    DIAS_SEMANA[d["fecha"].weekday()],
                    str(dict(CATEGORIAS).get(d["categoria"], "")),
                    str(d["feriado_nombre"] or "")))
            for i in previas:
                try:
                    self.tabla_dias_asist.selection_add(str(i))
                except Exception:
                    pass
        except Exception:
            pass

    def _cambiar_feriado_asist(self, marcar):
        """Marca o quita el feriado de los días seleccionados en el paso 3."""
        if not hasattr(self, "tabla_dias_asist"):
            return
        sel = self.tabla_dias_asist.selection()
        if not sel:
            messagebox.showinfo(
                "Selecciona días",
                "Selecciona uno o varios días de la lista (con Ctrl o Shift eliges varios) "
                "y vuelve a presionar el botón.", parent=self)
            return
        try:
            nombre = self.ent_nombre_feriado.get().strip()
        except Exception:
            nombre = ""
        try:
            for it in sel:
                idx = int(it)
                if idx < 0 or idx >= len(self.app.dias):
                    continue
                d = self.app.dias[idx]
                if marcar:
                    d["categoria"] = "feriado"
                    d["feriado_nombre"] = nombre or "Marcado manualmente"
                else:
                    d["categoria"] = clasificar_dia(d["fecha"], {})
                    d["feriado_nombre"] = ""
            self.app.pintar_dias()
        except Exception as e:
            messagebox.showerror("Error", "No se pudo cambiar el feriado: " + str(e), parent=self)
        self._refrescar_tabla_dias_asist()
        self._refrescar_dias()

    def _marcar_feriado_asist(self):
        self._cambiar_feriado_asist(True)

    def _quitar_feriado_asist(self):
        self._cambiar_feriado_asist(False)

    def _restablecer_feriados_asist(self):
        """Vuelve a traer los feriados oficiales de Perú (borra las marcas manuales)."""
        if not self.app.dias:
            messagebox.showinfo("Sin quincena", "Primero busca los días de la quincena.", parent=self)
            return
        try:
            self.app.restablecer_feriados()
        except Exception as e:
            messagebox.showerror("Error", "No se pudieron restablecer los feriados: " + str(e),
                                 parent=self)
        self._programar(700, self._refrescar_tabla_dias_asist)
        self._programar(700, self._refrescar_dias)
        self._programar(3000, self._refrescar_tabla_dias_asist)
        self._programar(3000, self._refrescar_dias)

    @con_letrero("Buscando los días de la quincena…")
    def _buscar_dias(self):
        # (Por Punto o Viaje) no se envía quincena: la app arma el mes completo
        if getattr(self, "_por_mes", False):
            try:
                self.app.combo_mes.set(self.cmb_mes.get())
                self.app.combo_anio.set(self.cmb_anio.get())
            except Exception:
                pass
        else:
            self._buscar_dias_quincena_asis()
            return
        self.app.buscar_dias_quincena()
        self._refrescar_dias()

    def _buscar_dias_quincena_asis(self):
        try:
            self.app.combo_mes.set(self.cmb_mes.get())
            self.app.combo_anio.set(self.cmb_anio.get())
            self.app.combo_quincena.set(self.cmb_quin.get())
            self.app.buscar_dias_quincena()
        except Exception as e:
            messagebox.showerror("Error", f"No se pudieron buscar los días:\n{e}", parent=self)
        self._programar(700, self._refrescar_dias)
        self._programar(3000, self._refrescar_dias)

    def _refrescar_dias(self):
        if not getattr(self, "_vivo", False):
            return
        self._refrescar_tabla_dias_asist()
        try:
            dias = self.app.dias
            if not dias:
                self.lbl_dias.configure(text="Todavía no se han cargado los días de la quincena.")
                return
            conteo = {"normal": 0, "domingo": 0, "feriado": 0}
            for d in dias:
                conteo[d["categoria"]] = conteo.get(d["categoria"], 0) + 1
            primero = dias[0]["fecha"].strftime("%d/%m/%Y")
            ultimo = dias[-1]["fecha"].strftime("%d/%m/%Y")
            texto = ("✔ Quincena cargada: del " + primero + " al " + ultimo
                     + "  —  " + str(len(dias)) + " días" + "\n"
                     + "    Días normales (Lun–Sáb): " + str(conteo["normal"])
                     + "   |   Domingos: " + str(conteo["domingo"])
                     + "   |   Feriados: " + str(conteo["feriado"]))
            feriados = [d["fecha"].strftime("%d/%m") + " (" + str(d["feriado_nombre"]) + ")"
                        for d in dias if d["categoria"] == "feriado"]
            if feriados:
                texto += "\n    Feriados: " + ", ".join(feriados)
            self.lbl_dias.configure(text=texto)
        except Exception:
            pass

    # ---------------- PASO 4: Registro ----------------
    def _paso_registro(self):
        if self.app.plan_cobro == "Por Hora":
            self._paso_registro_hora()
        else:
            self._paso_registro_viaje()

    def _paso_registro_hora(self):
        self._titulo("Paso 4 de 6 — Deducciones y horas extras por unidad",
                     "Registra las horas o minutos NO prestados (se descuentan) o las HORAS EXTRAS "
                     "(se suman al cobro). Puedes registrar un solo día o un rango de días de una vez.")

        # ---- Resumen de unidades ----
        f_res = self._tarjeta("🚗 Unidades del cliente")
        if not self.app.unidades:
            ctk.CTkLabel(f_res, text="⚠️ No hay unidades asignadas. Vuelve al paso 2 para configurarlas.",
                         font=(self.familia, 11, "bold"),
                         text_color="#c0392b").pack(anchor="w", padx=15, pady=(6, 10))
        else:
            for u in self.app.unidades:
                ded = u.get("ded") or {}
                total_h = 0.0
                for k in ("normal", "domingo", "feriado"):
                    par = ded.get(k) or [0, 0]
                    total_h += float(par[0] or 0) + float(par[1] or 0) / 60.0
                ext_h = 0.0
                fer_h = 0.0
                for a in (u.get("extras_asientos") or []):
                    h_a = horas_de_asiento(a)
                    if asiento_es_feriado(self.app, a):
                        fer_h += h_a
                    else:
                        ext_h += h_a
                texto_u = ("• " + str(u["unidad"]) + "  —  "
                           + f"{float(u['horas_dia'] or 0):g} h/día  —  deducción: "
                           + f"{total_h:g} h  |  extras: {ext_h:g} h")
                if fer_h:
                    texto_u += f"  |  feriado: {fer_h:g} h (ya en la base)"
                ctk.CTkLabel(f_res, text=texto_u,
                             font=(self.familia, 11), justify="left").pack(anchor="w", padx=15, pady=1)
        ctk.CTkButton(f_res, text="✏️ Editar precios y horas por unidad", width=320, height=34,
                      font=(self.familia, 11, "bold"), fg_color="#34495e", hover_color="#2c3e50",
                      command=self._abrir_unidades).pack(anchor="w", padx=15, pady=(8, 12))

        # ---- Registrar movimiento (deducción u horas extras) ----
        g = self._tarjeta("✍️ Registrar movimiento")
        fila = ctk.CTkFrame(g, fg_color="transparent")
        fila.pack(fill="x", padx=15, pady=(8, 4))
        ctk.CTkLabel(fila, text="Tipo:", font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.cmb_tipo_reg = ctk.CTkOptionMenu(fila, values=["➖ Deducción", "➕ Horas extras"],
                                              width=170, font=(self.familia, 11),
                                              command=lambda _v: self._refrescar_ded_uni())
        self.cmb_tipo_reg.set("➖ Deducción")
        self.cmb_tipo_reg.pack(side="left", padx=(0, 16))
        ctk.CTkLabel(fila, text="Unidad:", font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        nombres = [str(u["unidad"]) for u in self.app.unidades] or ["— Sin unidades —"]
        self.cmb_unidad_ded = ctk.CTkOptionMenu(fila, values=nombres, width=330,
                                                font=(self.familia, 11))
        previa = getattr(self, "_ultima_unidad_ded", None)
        self.cmb_unidad_ded.set(previa if previa in nombres else nombres[0])
        self.cmb_unidad_ded.pack(side="left")

        fila1 = ctk.CTkFrame(g, fg_color="transparent")
        fila1.pack(fill="x", padx=15, pady=(0, 4))
        ctk.CTkLabel(fila1, text="Desde:", font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.ent_fecha_ud = ctk.CTkEntry(fila1, width=110, placeholder_text="dd/mm/aaaa")
        self.ent_fecha_ud.pack(side="left", padx=(0, 4))
        ctk.CTkButton(fila1, text="📅", width=42, font=(self.familia, 12),
                      command=lambda: self._calendario_ded_unidad("desde")).pack(side="left", padx=(0, 16))
        ctk.CTkLabel(fila1, text="Hasta (opcional, para varios días):",
                     font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.ent_fecha_hasta = ctk.CTkEntry(fila1, width=110, placeholder_text="dd/mm/aaaa")
        self.ent_fecha_hasta.pack(side="left", padx=(0, 4))
        ctk.CTkButton(fila1, text="📅", width=42, font=(self.familia, 12),
                      command=lambda: self._calendario_ded_unidad("hasta")).pack(side="left")

        fila2 = ctk.CTkFrame(g, fg_color="transparent")
        fila2.pack(fill="x", padx=15, pady=(0, 4))
        ctk.CTkLabel(fila2, text="Tipo de día:", font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.cmb_tipo_ud = ctk.CTkOptionMenu(fila2, values=list(ETIQUETAS_CORTAS.values()),
                                             width=130, font=(self.familia, 11))
        self.cmb_tipo_ud.set(ETIQUETAS_CORTAS["normal"])
        self.cmb_tipo_ud.pack(side="left", padx=(0, 16))
        ctk.CTkLabel(fila2, text="Horas:", font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.ent_horas_ud = ctk.CTkEntry(fila2, width=70, justify="center", placeholder_text="0")
        self.ent_horas_ud.pack(side="left", padx=(0, 12))
        ctk.CTkLabel(fila2, text="Minutos:", font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.ent_min_ud = ctk.CTkEntry(fila2, width=70, justify="center", placeholder_text="0")
        self.ent_min_ud.pack(side="left", padx=(0, 12))
        ctk.CTkLabel(fila2, text="Motivo:", font=(self.familia, 11, "bold")).pack(side="left", padx=(0, 4))
        self.ent_motivo_ud = ctk.CTkEntry(fila2, width=330,
                                          placeholder_text="Ej.: unidad en mantenimiento / servicio no prestado")
        self.ent_motivo_ud.pack(side="left")

        fila3 = ctk.CTkFrame(g, fg_color="transparent")
        fila3.pack(fill="x", padx=15, pady=(0, 4))
        ctk.CTkButton(fila3, text="➕ Agregar", width=200, height=34,
                      font=(self.familia, 11, "bold"), fg_color="#e67e22", hover_color="#d35400",
                      command=self._agregar_deduccion_unidad).pack(side="left")
        ctk.CTkButton(fila3, text="🧹 Limpiar campos", width=150, height=34,
                      font=(self.familia, 11, "bold"), fg_color="#7f8c8d", hover_color="#606b6b",
                      command=self._limpiar_campos_mov).pack(side="left", padx=8)
        self.lbl_dia_ud = ctk.CTkLabel(fila3, text="", font=(self.familia, 10, "bold"),
                                       text_color="#1f538d")
        self.lbl_dia_ud.pack(side="left", padx=12)

        # ---- Tabla: deducciones ----
        ctk.CTkLabel(g, text="➖ DEDUCCIONES REGISTRADAS (se descuentan del cobro)",
                     font=(self.familia, 11, "bold"), text_color="#c0392b").pack(
            anchor="w", padx=15, pady=(8, 2))
        cols = ("unidad", "fecha", "dia", "horas", "min", "motivo", "monto")
        f_tab_du = ctk.CTkFrame(g, fg_color="transparent")
        f_tab_du.pack(fill="x", padx=15, pady=(0, 4))
        f_tab_du.columnconfigure(0, weight=1)
        self.tabla_du = ttk.Treeview(f_tab_du, columns=cols, show="headings", height=4, style="Treeview")
        for col, txt, w, anc in (("unidad", "Unidad", 220, "w"), ("fecha", "Fecha", 90, "center"),
                                 ("dia", "Día", 85, "center"), ("horas", "Horas", 55, "center"),
                                 ("min", "Min", 50, "center"), ("motivo", "Motivo", 240, "w"),
                                 ("monto", "Monto", 100, "center")):
            self.tabla_du.heading(col, text=txt, anchor="center")
            self.tabla_du.column(col, width=w, anchor=anc)
        self.tabla_du.grid(row=0, column=0, sticky="nsew")
        scr_du = ttk.Scrollbar(f_tab_du, orient="vertical", command=self.tabla_du.yview)
        self.tabla_du.configure(yscrollcommand=scr_du.set)
        scr_du.grid(row=0, column=1, sticky="ns")
        for _ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.tabla_du.bind(_ev, lambda e, tb=self.tabla_du: self._rueda_tabla(e, tb))
        f_d = ctk.CTkFrame(g, fg_color="transparent")
        f_d.pack(fill="x", padx=15, pady=(0, 6))
        ctk.CTkButton(f_d, text="➖ Quitar deducción seleccionada", width=250,
                      font=(self.familia, 11, "bold"), fg_color="#e74c3c", hover_color="#c0392b",
                      command=self._quitar_deduccion_unidad).pack(side="left")
        ctk.CTkButton(f_d, text="✏️ Modificar deducción", width=190,
                      font=(self.familia, 11, "bold"), fg_color="#34495e", hover_color="#2c3e50",
                      command=self._modificar_deduccion_unidad).pack(side="left", padx=8)
        self.lbl_tot_du = ctk.CTkLabel(f_d, text="", font=(self.familia, 12, "bold"),
                                       text_color="#c0392b")
        self.lbl_tot_du.pack(side="left", padx=15)

        # ---- Tabla: horas extras ----
        ctk.CTkLabel(g, text="➕ HORAS EXTRAS REGISTRADAS (se suman al cobro)",
                     font=(self.familia, 11, "bold"), text_color="#27ae60").pack(
            anchor="w", padx=15, pady=(6, 2))
        f_tab_ex = ctk.CTkFrame(g, fg_color="transparent")
        f_tab_ex.pack(fill="x", padx=15, pady=(0, 4))
        f_tab_ex.columnconfigure(0, weight=1)
        self.tabla_ex = ttk.Treeview(f_tab_ex, columns=cols, show="headings", height=4, style="Treeview")
        for col, txt, w, anc in (("unidad", "Unidad", 220, "w"), ("fecha", "Fecha", 90, "center"),
                                 ("dia", "Día", 85, "center"), ("horas", "Horas", 55, "center"),
                                 ("min", "Min", 50, "center"), ("motivo", "Motivo", 240, "w"),
                                 ("monto", "Monto", 100, "center")):
            self.tabla_ex.heading(col, text=txt, anchor="center")
            self.tabla_ex.column(col, width=w, anchor=anc)
        self.tabla_ex.grid(row=0, column=0, sticky="nsew")
        scr_ex = ttk.Scrollbar(f_tab_ex, orient="vertical", command=self.tabla_ex.yview)
        self.tabla_ex.configure(yscrollcommand=scr_ex.set)
        scr_ex.grid(row=0, column=1, sticky="ns")
        for _ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.tabla_ex.bind(_ev, lambda e, tb=self.tabla_ex: self._rueda_tabla(e, tb))
        f_e = ctk.CTkFrame(g, fg_color="transparent")
        f_e.pack(fill="x", padx=15, pady=(0, 10))
        ctk.CTkButton(f_e, text="➖ Quitar horas extras seleccionadas", width=270,
                      font=(self.familia, 11, "bold"), fg_color="#e74c3c", hover_color="#c0392b",
                      command=self._quitar_extra_unidad).pack(side="left")
        ctk.CTkButton(f_e, text="✏️ Modificar horas extras", width=200,
                      font=(self.familia, 11, "bold"), fg_color="#34495e", hover_color="#2c3e50",
                      command=self._modificar_extra_unidad).pack(side="left", padx=8)
        self.lbl_tot_ex = ctk.CTkLabel(f_e, text="", font=(self.familia, 12, "bold"),
                                       text_color="#27ae60")
        self.lbl_tot_ex.pack(side="left", padx=15)

        # ---- Tabla: horas de feriado (ya incluidas en la base) ----
        ctk.CTkLabel(g, text="🎌 HORAS DE FERIADO REGISTRADAS (ya incluidas en la base, NO se suman como extras)",
                     font=(self.familia, 11, "bold"), text_color="#8e44ad").pack(
            anchor="w", padx=15, pady=(6, 2))
        f_tab_fe = ctk.CTkFrame(g, fg_color="transparent")
        f_tab_fe.pack(fill="x", padx=15, pady=(0, 4))
        f_tab_fe.columnconfigure(0, weight=1)
        self.tabla_fe = ttk.Treeview(f_tab_fe, columns=cols, show="headings", height=4, style="Treeview")
        for col, txt, w, anc in (("unidad", "Unidad", 220, "w"), ("fecha", "Fecha", 90, "center"),
                                 ("dia", "Día", 85, "center"), ("horas", "Horas", 55, "center"),
                                 ("min", "Min", 50, "center"), ("motivo", "Motivo", 240, "w"),
                                 ("monto", "Monto", 100, "center")):
            self.tabla_fe.heading(col, text=txt, anchor="center")
            self.tabla_fe.column(col, width=w, anchor=anc)
        self.tabla_fe.grid(row=0, column=0, sticky="nsew")
        scr_fe = ttk.Scrollbar(f_tab_fe, orient="vertical", command=self.tabla_fe.yview)
        self.tabla_fe.configure(yscrollcommand=scr_fe.set)
        scr_fe.grid(row=0, column=1, sticky="ns")
        for _ev in ("<MouseWheel>", "<Button-4>", "<Button-5>"):
            self.tabla_fe.bind(_ev, lambda e, tb=self.tabla_fe: self._rueda_tabla(e, tb))
        f_fe = ctk.CTkFrame(g, fg_color="transparent")
        f_fe.pack(fill="x", padx=15, pady=(0, 10))
        ctk.CTkButton(f_fe, text="➖ Quitar feriado seleccionado", width=250,
                      font=(self.familia, 11, "bold"), fg_color="#e74c3c", hover_color="#c0392b",
                      command=self._quitar_feriado_unidad).pack(side="left")
        ctk.CTkButton(f_fe, text="✏️ Modificar feriado", width=190,
                      font=(self.familia, 11, "bold"), fg_color="#34495e", hover_color="#2c3e50",
                      command=self._modificar_feriado_unidad).pack(side="left", padx=8)
        self.lbl_tot_fe = ctk.CTkLabel(f_fe, text="", font=(self.familia, 12, "bold"),
                                       text_color="#8e44ad")
        self.lbl_tot_fe.pack(side="left", padx=15)

        # ---- Resumen día por día (todas las unidades) ----
        self._tarjeta_resumen_dias()

        self.ent_fecha_ud.bind("<KeyRelease>", lambda e: self._detectar_dia_ud())
        self.ent_fecha_hasta.bind("<KeyRelease>", lambda e: self._detectar_dia_ud())
        self._mapa_du = []
        self._mapa_ex = []
        self._mapa_fer = []
        self._refrescar_ded_uni()

    def _rueda_tabla(self, event, tabla):
        """Rueda del mouse sobre una tabla (Windows, macOS y Linux)."""
        try:
            num = getattr(event, "num", 0)
            if num == 4:
                tabla.yview_scroll(-3, "units")
            elif num == 5:
                tabla.yview_scroll(3, "units")
            else:
                tabla.yview_scroll(int(-1 * (event.delta / 120)), "units")
        except Exception:
            pass
        return "break"

    def _tarjeta_resumen_dias(self):
        """Crea la tabla de resumen día por día (deducciones y horas extras)."""
        f_rd = self._tarjeta("📅 RESUMEN DÍA POR DÍA — deducciones y horas extras (todas las unidades)")
        f_td = ctk.CTkFrame(f_rd, fg_color="transparent")
        f_td.pack(fill="x", padx=15, pady=(4, 10))
        f_td.columnconfigure(0, weight=1)
        cols_dia = ("fecha", "dia", "cat", "h_ded", "m_ded", "h_ex", "m_ex",
                    "h_fer", "m_fer", "neto")
        self.tabla_dia = ttk.Treeview(f_td, columns=cols_dia, show="headings", height=7,
                                      style="Treeview")
        for col, txt, w, anc in (("fecha", "Fecha", 90, "center"), ("dia", "Día", 80, "center"),
                                 ("cat", "Categoría", 130, "center"),
                                 ("h_ded", "H. deducidas", 85, "center"),
                                 ("m_ded", "Monto deducido", 105, "center"),
                                 ("h_ex", "H. extras", 75, "center"),
                                 ("m_ex", "Monto extras", 100, "center"),
                                 ("h_fer", "H. feriado", 75, "center"),
                                 ("m_fer", "Monto feriado", 100, "center"),
                                 ("neto", "Neto del día", 100, "center")):
            self.tabla_dia.heading(col, text=txt, anchor="center")
            self.tabla_dia.column(col, width=w, anchor=anc)
        self.tabla_dia.grid(row=0, column=0, sticky="nsew")
        scr_dia = ttk.Scrollbar(f_td, orient="vertical", command=self.tabla_dia.yview)
        self.tabla_dia.configure(yscrollcommand=scr_dia.set)
        scr_dia.grid(row=0, column=1, sticky="ns")
        self.tabla_dia.bind("<MouseWheel>", self._scroll_solo_tabla_dia)
        self.tabla_dia.bind("<Button-4>", self._scroll_solo_tabla_dia)
        self.tabla_dia.bind("<Button-5>", self._scroll_solo_tabla_dia)
        ctk.CTkLabel(f_rd, text="Neto del día = horas extras − deducciones. Las horas de feriado "
                                "ya están incluidas en la base (no se suman como extras). "
                                "Los totales ya están aplicados al total a cobrar del paso 5.",
                     font=(self.familia, 10), text_color="#7f8c8d").pack(
            anchor="w", padx=15, pady=(0, 10))

    def _scroll_solo_tabla_dia(self, event):
        """Desplaza solo el resumen día por día (la rueda no mueve la ventana)."""
        try:
            if event.num == 4:
                self.tabla_dia.yview_scroll(-3, "units")
            elif event.num == 5:
                self.tabla_dia.yview_scroll(3, "units")
            else:
                delta = int(-1 * (event.delta / 120))
                self.tabla_dia.yview_scroll(delta, "units")
        except Exception:
            pass
        return "break"

    def _limpiar_campos_mov(self):
        for e in (self.ent_fecha_ud, self.ent_fecha_hasta, self.ent_horas_ud,
                  self.ent_min_ud, self.ent_motivo_ud):
            try:
                e.delete(0, tk.END)
            except Exception:
                pass
        try:
            self.lbl_dia_ud.configure(text="")
        except Exception:
            pass

    def _detectar_dia_ud(self):
        """Muestra el tipo de día según la fecha escrita (o el rango)."""
        try:
            texto = self.ent_fecha_ud.get().strip()
            fecha = datetime.strptime(texto, "%d/%m/%Y").date()
            cat = self.app._categoria_para_fecha(fecha)
            self.cmb_tipo_ud.set(ETIQUETAS_CORTAS.get(cat, "Normal"))
            aviso = "Día detectado: " + str(dict(CATEGORIAS).get(cat, ""))
            try:
                hasta = datetime.strptime(self.ent_fecha_hasta.get().strip(), "%d/%m/%Y").date()
                if hasta >= fecha:
                    aviso += "  |  Rango: " + str((hasta - fecha).days + 1) + " día(s)"
            except Exception:
                pass
            self.lbl_dia_ud.configure(text=aviso)
        except Exception:
            self.lbl_dia_ud.configure(text="")

    def _calendario_ded_unidad(self, cual="desde"):
        try:
            anio, mes, _ = self.app.periodo_actual()
            dias_q = {}
            for d in self.app.dias:
                if d["fecha"].year == anio and d["fecha"].month == mes:
                    dias_q[d["fecha"].day] = d["categoria"]
            entry = self.ent_fecha_hasta if cual == "hasta" else self.ent_fecha_ud
            CalendarioPopup(self, entry, self._detectar_dia_ud,
                            anio=anio, mes=mes, dias_resaltados=dias_q)
        except Exception as e:
            messagebox.showerror("Error", "No se pudo abrir el calendario: " + str(e), parent=self)

    def _unidad_actual_ded(self):
        nombre = self.cmb_unidad_ded.get()
        for u in self.app.unidades:
            if str(u["unidad"]) == nombre:
                return u
        return None

    def _precios_unidad(self, u):
        return {"normal": float(u.get("precio_normal") or 0),
                "domingo": float(u.get("precio_domingo") or 0),
                "feriado": float(u.get("precio_feriado") or 0)}

    def _agregar_deduccion_unidad(self):
        u = self._unidad_actual_ded()
        if not u:
            messagebox.showwarning("Sin unidad", "Selecciona la unidad del movimiento.", parent=self)
            return
        es_extra = str(self.cmb_tipo_reg.get()).startswith("➕")
        try:
            horas = float((self.ent_horas_ud.get() or "0").replace(",", ".").strip() or 0)
            minutos = float((self.ent_min_ud.get() or "0").replace(",", ".").strip() or 0)
        except Exception:
            messagebox.showerror("Datos inválidos", "Revisa las horas y los minutos (usa números).",
                                 parent=self)
            return
        if horas <= 0 and minutos <= 0:
            messagebox.showwarning("Falta la cantidad",
                                   "Ingresa las horas o los minutos.", parent=self)
            return

        # --- Fechas: un solo día, o un rango de días de la quincena ---
        fechas = []
        texto_d = self.ent_fecha_ud.get().strip()
        texto_h = self.ent_fecha_hasta.get().strip()
        if texto_d:
            try:
                f1 = datetime.strptime(texto_d, "%d/%m/%Y").date()
            except Exception:
                messagebox.showwarning("Fecha inválida",
                                       "Usa el formato dd/mm/aaaa o el botón 📅 en «Desde».",
                                       parent=self)
                return
            f2 = f1
            if texto_h:
                try:
                    f2 = datetime.strptime(texto_h, "%d/%m/%Y").date()
                except Exception:
                    messagebox.showwarning("Fecha inválida",
                                           "Usa el formato dd/mm/aaaa o el botón 📅 en «Hasta».",
                                           parent=self)
                    return
            if f2 < f1:
                f1, f2 = f2, f1
            dias_q = [d["fecha"] for d in self.app.dias] if self.app.dias else []
            cursor = f1
            while cursor <= f2 and len(fechas) < 62:
                if not dias_q or cursor in dias_q:
                    fechas.append(cursor)
                cursor = cursor + timedelta(days=1)
            if not fechas:
                messagebox.showwarning("Fuera de la quincena",
                                       "Ningún día del rango pertenece a la quincena seleccionada.",
                                       parent=self)
                return
        else:
            fechas = [None]

        motivo = self.ent_motivo_ud.get().strip()
        destino = "extras_asientos" if es_extra else "ded_asientos"
        self._ultima_unidad_ded = str(u["unidad"])
        u.setdefault(destino, [])
        for f in fechas:
            if f is not None:
                cat = self.app._categoria_para_fecha(f)
            else:
                cat = ETIQUETAS_CORTAS_A_CLAVE.get(self.cmb_tipo_ud.get(), "normal")
            u[destino].append(nuevo_asiento_deduccion(f, cat, horas, minutos, 0.0, motivo))
        if not es_extra:
            u["ded"] = ded_agrupada_desde_asientos(u["ded_asientos"])
        try:
            self.app.pintar_unidades()
            self.app.recalcular()
        except Exception:
            pass
        self._limpiar_campos_mov()
        self._refrescar_ded_uni()

    def _modificar_deduccion_unidad(self):
        """Modifica la deducción seleccionada de la lista."""
        self._modificar_asiento_tabla("ded")

    def _modificar_extra_unidad(self):
        """Modifica las horas extras seleccionadas de la lista."""
        self._modificar_asiento_tabla("ext")

    def _modificar_feriado_unidad(self):
        """Modifica las horas de feriado seleccionadas de la lista."""
        self._modificar_asiento_tabla("fer")

    def aplicar_cambio_asiento(self, u, pos, cual, fecha=None, categoria=None,
                               horas=None, minutos=None, motivo=None):
        """Guarda los cambios de un asiento ya registrado. Devuelve True si pudo."""
        lista = u.get("extras_asientos" if cual in ("ext", "fer") else "ded_asientos") or []
        if not (0 <= pos < len(lista)):
            return False
        a = lista[pos]
        if fecha is not None:
            a["fecha"] = fecha
        if categoria:
            a["categoria"] = categoria
        if horas is not None:
            a["horas"] = float(horas or 0)
        if minutos is not None:
            a["minutos"] = float(minutos or 0)
        if motivo is not None:
            a["motivo"] = str(motivo)
        if cual == "ded":
            u["ded"] = ded_agrupada_desde_asientos(u.get("ded_asientos") or [])
        return True

    def _modificar_asiento_tabla(self, cual):
        """Abre una ventana para corregir el asiento (deducción, extra o feriado) seleccionado."""
        if cual == "ext":
            tabla, mapa = self.tabla_ex, self._mapa_ex
        elif cual == "fer":
            tabla, mapa = self.tabla_fe, self._mapa_fer
        else:
            tabla, mapa = self.tabla_du, self._mapa_du
        sel = tabla.selection()
        if not sel:
            messagebox.showinfo("Selecciona un registro",
                                "Selecciona una fila de la lista para modificarla.", parent=self)
            return
        idx = tabla.index(sel[0])
        if not (0 <= idx < len(mapa)):
            return
        u, pos = mapa[idx]
        lista = u.get("extras_asientos" if cual in ("ext", "fer") else "ded_asientos") or []
        if not (0 <= pos < len(lista)):
            return
        a = lista[pos]
        titulo = ("Modificar horas extras" if cual == "ext"
                  else "Modificar feriado" if cual == "fer" else "Modificar deducción")

        v = ctk.CTkToplevel(self)
        v.title(titulo)
        v.geometry("560x330")
        v.transient(self)
        try:
            v.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(v, text="✏️ " + titulo.upper(), font=(self.familia, 14, "bold"),
                     text_color="#1f538d").pack(pady=(12, 4))
        ctk.CTkLabel(v, text="Unidad: %s" % str(u.get("unidad") or ""), font=(self.familia, 11),
                     text_color="gray").pack(pady=(0, 8))
        f = ctk.CTkFrame(v, fg_color="transparent")
        f.pack(fill="x", padx=16)

        ctk.CTkLabel(f, text="Fecha (dd/mm/aaaa):", font=(self.familia, 11, "bold")).grid(
            row=0, column=0, sticky="w", pady=4)
        e_fecha = ctk.CTkEntry(f, width=120)
        e_fecha.grid(row=0, column=1, sticky="w", pady=4)
        try:
            e_fecha.insert(0, a["fecha"].strftime("%d/%m/%Y") if a.get("fecha") else "")
        except Exception:
            e_fecha.insert(0, str(a.get("fecha") or ""))
        lbl_dia = ctk.CTkLabel(f, text="", font=(self.familia, 11, "bold"), text_color="#1f538d")
        lbl_dia.grid(row=0, column=2, sticky="w", padx=10)

        def _detectar():
            try:
                fecha = datetime.strptime(e_fecha.get().strip(), "%d/%m/%Y").date()
                cat = self.app.categoria_de_fecha(fecha) if hasattr(self.app, "categoria_de_fecha") else "normal"
                lbl_dia.configure(text="Tipo de día: " + str(ETIQUETAS_CORTAS.get(cat, "Normal")) + " (automático)")
            except Exception:
                lbl_dia.configure(text="")
        e_fecha.bind("<KeyRelease>", lambda _e: _detectar())

        ctk.CTkLabel(f, text="Horas:", font=(self.familia, 11, "bold")).grid(row=1, column=0, sticky="w", pady=4)
        e_h = ctk.CTkEntry(f, width=90, justify="center")
        e_h.grid(row=1, column=1, sticky="w", pady=4)
        e_h.insert(0, "%g" % float(a.get("horas") or 0))
        ctk.CTkLabel(f, text="Minutos:", font=(self.familia, 11, "bold")).grid(row=2, column=0, sticky="w", pady=4)
        e_m = ctk.CTkEntry(f, width=90, justify="center")
        e_m.grid(row=2, column=1, sticky="w", pady=4)
        e_m.insert(0, "%g" % float(a.get("minutos") or 0))
        ctk.CTkLabel(f, text="Motivo:", font=(self.familia, 11, "bold")).grid(row=3, column=0, sticky="w", pady=4)
        e_mot = ctk.CTkEntry(f, width=330)
        e_mot.grid(row=3, column=1, columnspan=2, sticky="w", pady=4)
        e_mot.insert(0, str(a.get("motivo") or ""))
        _detectar()

        def guardar():
            try:
                fecha = datetime.strptime(e_fecha.get().strip(), "%d/%m/%Y").date()
            except Exception:
                return messagebox.showerror("Fecha inválida", "Escriba la fecha como dd/mm/aaaa.", parent=v)
            try:
                horas = float(e_h.get().strip() or 0)
                minutos = float(e_m.get().strip() or 0)
            except Exception:
                return messagebox.showerror("Datos inválidos", "Horas y minutos deben ser números.", parent=v)
            cat = self.app.categoria_de_fecha(fecha) if hasattr(self.app, "categoria_de_fecha") else "normal"
            if not self.aplicar_cambio_asiento(u, pos, cual, fecha=fecha, categoria=cat,
                                               horas=horas, minutos=minutos, motivo=e_mot.get().strip()):
                return messagebox.showerror("Error", "No se pudo guardar el cambio.", parent=v)
            try:
                v.destroy()
            except Exception:
                pass
            self.app.pintar_unidades()
            self.app.recalcular()
            self._refrescar_ded_uni()
            messagebox.showinfo("Listo", "Registro modificado correctamente.", parent=self)

        barra = ctk.CTkFrame(v, fg_color="transparent")
        barra.pack(fill="x", padx=16, pady=(10, 12))
        ctk.CTkButton(barra, text="💾 Guardar cambio", height=38, font=(self.familia, 12, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449", command=guardar).pack(
            side="left", expand=True, fill="x", padx=(0, 6))
        ctk.CTkButton(barra, text="❌ Cancelar", height=38, font=(self.familia, 12, "bold"),
                      fg_color="#7f8c8d", hover_color="#606b6b", command=v.destroy).pack(
            side="left", expand=True, fill="x", padx=(6, 0))
        return v

    def _quitar_deduccion_unidad(self):
        self._quitar_asiento_tabla("ded")

    def _quitar_extra_unidad(self):
        self._quitar_asiento_tabla("ext")

    def _quitar_feriado_unidad(self):
        self._quitar_asiento_tabla("fer")

    def _quitar_asiento_tabla(self, cual):
        if cual == "ext":
            tabla, mapa = self.tabla_ex, self._mapa_ex
        elif cual == "fer":
            tabla, mapa = self.tabla_fe, self._mapa_fer
        else:
            tabla, mapa = self.tabla_du, self._mapa_du
        sel = tabla.selection()
        if not sel:
            messagebox.showinfo("Selecciona un registro",
                                "Selecciona una fila de la lista para quitarla.", parent=self)
            return
        idx = tabla.index(sel[0])
        try:
            u, pos = mapa[idx]
            lista = u.get("extras_asientos" if cual in ("ext", "fer") else "ded_asientos") or []
            if 0 <= pos < len(lista):
                lista.pop(pos)
            if cual == "ded":
                u["ded"] = ded_agrupada_desde_asientos(u.get("ded_asientos") or [])
            self.app.pintar_unidades()
            self.app.recalcular()
        except Exception as e:
            messagebox.showerror("Error", "No se pudo quitar el registro: " + str(e), parent=self)
        self._refrescar_ded_uni()

    def _refrescar_ded_uni(self):
        if not getattr(self, "_vivo", False):
            return
        if not (hasattr(self, "tabla_du") and hasattr(self, "tabla_ex")
                and hasattr(self, "tabla_fe")):
            return
        for it in self.tabla_du.get_children():
            self.tabla_du.delete(it)
        for it in self.tabla_ex.get_children():
            self.tabla_ex.delete(it)
        for it in self.tabla_fe.get_children():
            self.tabla_fe.delete(it)
        self._mapa_du = []
        self._mapa_ex = []
        self._mapa_fer = []
        total_ded = 0.0
        total_ex = 0.0
        total_fer = 0.0
        filas_du, filas_ex, filas_fer = [], [], []
        for u in self.app.unidades:
            precios = self._precios_unidad(u)
            for pos, a in enumerate(u.get("ded_asientos") or []):
                horas_a = horas_de_asiento(a)
                if horas_a <= 0:
                    continue
                cat = a.get("categoria") if a.get("categoria") in precios else "normal"
                monto = monto_asiento_por_hora(a.get("horas"), a.get("minutos"), precios[cat])
                total_ded += monto
                filas_du.append((u, pos, a, cat, monto))
            for pos, a in enumerate(u.get("extras_asientos") or []):
                horas_a = horas_de_asiento(a)
                if horas_a <= 0:
                    continue
                cat = a.get("categoria") if a.get("categoria") in precios else "normal"
                if asiento_es_feriado(self.app, a):
                    # 🎌 Horas de feriado: YA se cobran en la base (precio feriado);
                    #    no se suman como horas extras (el PDF las muestra aparte).
                    monto = monto_asiento_por_hora(a.get("horas"), a.get("minutos"),
                                                   precios["feriado"])
                    total_fer += monto
                    filas_fer.append((u, pos, a, "feriado", monto))
                else:
                    monto = monto_asiento_por_hora(a.get("horas"), a.get("minutos"),
                                                   precios[cat])
                    total_ex += monto
                    filas_ex.append((u, pos, a, cat, monto))
        # Las listas se muestran ORDENADAS POR FECHA (de menor a mayor); los
        # asientos sin fecha van al final. El orden es estable, así que en una
        # misma fecha se mantiene el orden en que se registraron.
        for tabla, filas, mapa in ((self.tabla_du, filas_du, self._mapa_du),
                                   (self.tabla_ex, filas_ex, self._mapa_ex),
                                   (self.tabla_fe, filas_fer, self._mapa_fer)):
            for u, pos, a, cat, monto in sorted(
                    filas, key=lambda f: clave_orden_fecha(f[2].get("fecha"))):
                tabla.insert("", tk.END, values=(
                    str(u["unidad"]), etiqueta_fecha_hora(a.get("fecha")),
                    ETIQUETAS_CORTAS.get(cat, cat), numero_2_decimales(a.get("horas")),
                    numero_2_decimales(a.get("minutos")), str(a.get("motivo") or ""),
                    formatear_moneda(monto)))
                mapa.append((u, pos))
        try:
            self.lbl_tot_du.configure(
                text="TOTAL DEDUCCIONES: " + formatear_moneda(total_ded))
            self.lbl_tot_ex.configure(
                text="TOTAL HORAS EXTRAS: " + formatear_moneda(total_ex))
            if hasattr(self, "lbl_tot_fe"):
                self.lbl_tot_fe.configure(
                    text="TOTAL HORAS DE FERIADO (ya en la base): "
                         + formatear_moneda(total_fer))
        except Exception:
            pass
        self._pintar_resumen_dias()

    def _pintar_resumen_dias(self):
        """Llena la tabla de resumen día por día (deducciones, extras y feriado)."""
        if not hasattr(self, "tabla_dia"):
            return
        for it in self.tabla_dia.get_children():
            self.tabla_dia.delete(it)

        vacio = {"h_ded": 0.0, "m_ded": 0.0, "h_ex": 0.0, "m_ex": 0.0,
                 "h_fer": 0.0, "m_fer": 0.0}
        acum = {}
        sin_fecha = dict(vacio)

        def _dia(fecha):
            d = acum.get(fecha)
            if d is None:
                d = dict(vacio)
                acum[fecha] = d
            return d

        for u in self.app.unidades:
            precios = self._precios_unidad(u)
            for a in (u.get("ded_asientos") or []):
                h = horas_de_asiento(a)
                if h <= 0:
                    continue
                cat = a.get("categoria") if a.get("categoria") in precios else "normal"
                m = monto_asiento_por_hora(a.get("horas"), a.get("minutos"), precios[cat])
                f = a.get("fecha")
                d = sin_fecha if f is None else _dia(f)
                d["h_ded"] += h
                d["m_ded"] += m
            for a in (u.get("extras_asientos") or []):
                h = horas_de_asiento(a)
                if h <= 0:
                    continue
                cat = a.get("categoria") if a.get("categoria") in precios else "normal"
                es_fer = asiento_es_feriado(self.app, a)
                precio_a = precios["feriado"] if es_fer else precios[cat]
                m = monto_asiento_por_hora(a.get("horas"), a.get("minutos"), precio_a)
                f = a.get("fecha")
                d = sin_fecha if f is None else _dia(f)
                if es_fer:
                    d["h_fer"] += h
                    d["m_fer"] += m
                else:
                    d["h_ex"] += h
                    d["m_ex"] += m

        tot = dict(vacio)
        for dia in self.app.dias:
            f = dia["fecha"]
            d = acum.get(f) or dict(vacio)
            for k in tot:
                tot[k] += d[k]
            self.tabla_dia.insert("", tk.END, values=(
                f.strftime("%d/%m/%Y"), DIAS_SEMANA[f.weekday()],
                str(dict(CATEGORIAS).get(dia["categoria"], "")),
                f'{d["h_ded"]:g}', formatear_moneda(d["m_ded"]),
                f'{d["h_ex"]:g}', formatear_moneda(d["m_ex"]),
                f'{d["h_fer"]:g}', formatear_moneda(d["m_fer"]),
                formatear_moneda(d["m_ex"] - d["m_ded"])))
        if sin_fecha["h_ded"] or sin_fecha["h_ex"] or sin_fecha["h_fer"]:
            for k in tot:
                tot[k] += sin_fecha[k]
            self.tabla_dia.insert("", tk.END, values=(
                "(sin fecha)", "—", "—",
                f'{sin_fecha["h_ded"]:g}', formatear_moneda(sin_fecha["m_ded"]),
                f'{sin_fecha["h_ex"]:g}', formatear_moneda(sin_fecha["m_ex"]),
                f'{sin_fecha["h_fer"]:g}', formatear_moneda(sin_fecha["m_fer"]),
                formatear_moneda(sin_fecha["m_ex"] - sin_fecha["m_ded"])))
        self.tabla_dia.insert("", tk.END, values=(
            "TOTAL", "", "",
            f'{tot["h_ded"]:g}', formatear_moneda(tot["m_ded"]),
            f'{tot["h_ex"]:g}', formatear_moneda(tot["m_ex"]),
            f'{tot["h_fer"]:g}', formatear_moneda(tot["m_fer"]),
            formatear_moneda(tot["m_ex"] - tot["m_ded"])))

    # ---------------- PASO 5: Resumen ----------------
    def _paso_registro_viaje(self):
        """Paso 4 (plan Por Punto o Viaje): traslados y deducciones por ZONA, con su fecha."""
        self._titulo("Paso 4 de 6 — Traslados y deducciones por ZONA",
                     "Cada traslado lleva su FECHA (puede ser cualquier día). El precio sale de la "
                     "ZONA elegida según el día: normal, domingo o feriado. Puedes poner la cantidad "
                     "de viajes de esa fecha. Doble clic en una fila (o el botón ✏️) para editarla.")
        rangos = getattr(self.app, "rangos_viaje", []) or []
        if not rangos:
            f = self._tarjeta("🛣️ Traslados")
            ctk.CTkLabel(f, text="⚠️ Este cliente no tiene ZONAS ni precios configurados.\n"
                                 "Vuelve al paso 2 y configura las zonas.",
                         font=(self.familia, 11, "bold"), text_color="#c0392b",
                         justify="left").pack(anchor="w", padx=15, pady=10)
            return

        nombres = []
        for rg in rangos:
            nombres.append(rg.get("nombre") or
                           _etiqueta_rango(rg))
        self._nombres_zonas_asis = nombres
        vehiculos = ["— Sin vehículo —"]
        try:
            valores = list(self.app.combo_vehiculo_viaje.cget("values"))
            vehiculos += [v for v in valores if v and not str(v).startswith("—")]
        except Exception:
            pass

        # ---------------- TRASLADOS REGISTRADOS ----------------
        f_reg = self._tarjeta("🛣️ Traslados registrados")
        self.tabla_traslados = ttk.Treeview(
            f_reg, columns=("fecha", "zona", "cat", "cant", "vehiculo", "monto", "espera"),
            show="headings", height=6, selectmode="browse")
        for col, titulo, ancho in (("fecha", "Fecha", 90), ("zona", "Zona", 190),
                                   ("cat", "Día", 80), ("cant", "Cant.", 50),
                                   ("vehiculo", "Vehículo", 150), ("monto", "Monto", 90),
                                   ("espera", "Tiempo de espera", 150)):
            self.tabla_traslados.heading(col, text=titulo, anchor="center")
            self.tabla_traslados.column(col, width=ancho,
                                        anchor="w" if col in ("zona", "vehiculo") else "center")
        self.tabla_traslados.pack(fill="x", padx=15, pady=(6, 4))
        self.tabla_traslados.bind("<Double-1>", self._doble_clic_traslado)
        f_acc = ctk.CTkFrame(f_reg, fg_color="transparent")
        f_acc.pack(fill="x", padx=15, pady=(0, 10))
        ctk.CTkButton(f_acc, text="✏️ Editar traslado seleccionado", width=250, height=30,
                      font=(self.familia, 11, "bold"), fg_color="#2980b9",
                      hover_color="#1f618d",
                      command=self._editar_traslado_asistente).pack(side="left", padx=(0, 8))
        ctk.CTkButton(f_acc, text="➖ Quitar traslado seleccionado", width=240, height=30,
                      font=(self.familia, 11, "bold"), fg_color="#e74c3c",
                      hover_color="#c0392b",
                      command=self._quitar_traslado_asistente).pack(side="left")

        # ---------------- ALTA DE TRASLADO ----------------
        f_alta = self._tarjeta("➕ Registrar traslado")
        fila = ctk.CTkFrame(f_alta, fg_color="transparent")
        fila.pack(fill="x", padx=15, pady=(6, 8))
        ctk.CTkLabel(fila, text="Fecha:", font=(self.familia, 11, "bold")).pack(side="left")
        self.ent_fecha_asis = ctk.CTkEntry(fila, width=110, placeholder_text="dd/mm/aaaa")
        self.ent_fecha_asis.pack(side="left", padx=(4, 2))
        ctk.CTkButton(fila, text="📅", width=40, font=(self.familia, 12),
                      command=self._calendario_asis).pack(side="left", padx=(0, 10))
        ctk.CTkLabel(fila, text="Zona:", font=(self.familia, 11, "bold")).pack(side="left")
        self.combo_zona_asis = ctk.CTkOptionMenu(fila, values=nombres, width=200,
                                                 font=(self.familia, 11))
        self.combo_zona_asis.pack(side="left", padx=(4, 10))
        ctk.CTkLabel(fila, text="Vehículo:", font=(self.familia, 11, "bold")).pack(side="left")
        self.combo_veh_asis = ctk.CTkOptionMenu(fila, values=vehiculos, width=170,
                                                font=(self.familia, 11))
        self.combo_veh_asis.pack(side="left", padx=(4, 10))
        ctk.CTkLabel(fila, text="Cantidad:", font=(self.familia, 11, "bold")).pack(side="left")
        # 🚚 Desplegable de cantidades (editable: también admite 0.5 = medio viaje)
        self.ent_cant_asis = ctk.CTkComboBox(fila, values=CANTIDADES_TRASLADO,
                                             width=85, font=(self.familia, 11),
                                             justify="center",
                                             dropdown_font=(self.familia, 11))
        self.ent_cant_asis.set("1")
        self.ent_cant_asis.pack(side="left", padx=(4, 10))
        ctk.CTkButton(fila, text="➕ Agregar traslado", width=170, height=32,
                      font=(self.familia, 11, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=self._agregar_traslado_asistente).pack(side="left")

        # ⏱️ Sobrecargo por tiempo de espera superado (porcentaje variable por traslado)
        fila_esp = ctk.CTkFrame(f_alta, fg_color="transparent")
        fila_esp.pack(fill="x", padx=15, pady=(0, 6))
        self.chk_espera_asis = ctk.CTkCheckBox(
            fila_esp, text="⏱ Tiempo de espera superado", font=(self.familia, 11, "bold"),
            checkbox_width=18, checkbox_height=18)
        self.chk_espera_asis.pack(side="left")
        ctk.CTkLabel(fila_esp, text="Sobrecargo:", font=(self.familia, 11, "bold")).pack(
            side="left", padx=(15, 4))
        self.ent_espera_pct_asis = ctk.CTkEntry(fila_esp, width=60, justify="center")
        self.ent_espera_pct_asis.insert(0, "10")
        self.ent_espera_pct_asis.pack(side="left")
        ctk.CTkLabel(fila_esp, text="% del monto del traslado", font=(self.familia, 10),
                     text_color="#555").pack(side="left", padx=(4, 0))

        self.lbl_cat_asis = ctk.CTkLabel(f_alta, text="",
                                         font=(self.familia, 10, "bold"), text_color="#1f538d")
        self.lbl_cat_asis.pack(anchor="w", padx=15, pady=(0, 8))
        self.ent_fecha_asis.bind("<KeyRelease>", lambda e: self._actualizar_cat_asis())

        # ---------------- DEDUCCIONES ----------------
        f_ded = self._tarjeta("➖ Deducciones (traslados NO realizados)")
        fila2 = ctk.CTkFrame(f_ded, fg_color="transparent")
        fila2.pack(fill="x", padx=15, pady=(6, 8))
        ctk.CTkLabel(fila2, text="Fecha:", font=(self.familia, 11, "bold")).pack(side="left")
        self.ent_fecha_ded_asis = ctk.CTkEntry(fila2, width=110, placeholder_text="dd/mm/aaaa")
        self.ent_fecha_ded_asis.pack(side="left", padx=(4, 2))
        ctk.CTkButton(fila2, text="📅", width=40, font=(self.familia, 12),
                      command=lambda: self._calendario_asis(deduccion=True)).pack(side="left", padx=(0, 10))
        ctk.CTkLabel(fila2, text="Zona:", font=(self.familia, 11, "bold")).pack(side="left")
        self.combo_zona_ded_asis = ctk.CTkOptionMenu(fila2, values=nombres, width=200,
                                                     font=(self.familia, 11))
        self.combo_zona_ded_asis.pack(side="left", padx=(4, 10))
        ctk.CTkLabel(fila2, text="Cantidad:", font=(self.familia, 11, "bold")).pack(side="left")
        self.ent_cant_ded_asis = ctk.CTkComboBox(fila2, values=CANTIDADES_TRASLADO,
                                                 width=85, font=(self.familia, 11),
                                                 justify="center",
                                                 dropdown_font=(self.familia, 11))
        self.ent_cant_ded_asis.set("1")
        self.ent_cant_ded_asis.pack(side="left", padx=(4, 10))
        ctk.CTkLabel(fila2, text="Motivo:", font=(self.familia, 11, "bold")).pack(side="left")
        self.ent_motivo_ded_asis = ctk.CTkEntry(fila2, width=200,
                                                placeholder_text="Ej.: servicio no realizado")
        self.ent_motivo_ded_asis.pack(side="left", padx=(4, 10))
        ctk.CTkButton(fila2, text="➕ Agregar deducción", width=170, height=32,
                      font=(self.familia, 11, "bold"), fg_color="#e67e22", hover_color="#d35400",
                      command=self._agregar_ded_asistente).pack(side="left")

        self.tabla_ded_asis = ttk.Treeview(
            f_ded, columns=("fecha", "zona", "cat", "cant", "motivo", "monto"),
            show="headings", height=4, selectmode="browse")
        for col, titulo, ancho in (("fecha", "Fecha", 90), ("zona", "Zona", 190),
                                   ("cat", "Día", 90), ("cant", "Cant.", 55),
                                   ("motivo", "Motivo", 220), ("monto", "Monto", 100)):
            self.tabla_ded_asis.heading(col, text=titulo, anchor="center")
            self.tabla_ded_asis.column(col, width=ancho,
                                       anchor="w" if col in ("zona", "motivo") else "center")
        self.tabla_ded_asis.pack(fill="x", padx=15, pady=(4, 4))
        self.tabla_ded_asis.bind("<Double-1>", self._doble_clic_ded)
        f_acc_ded = ctk.CTkFrame(f_ded, fg_color="transparent")
        f_acc_ded.pack(fill="x", padx=15, pady=(0, 10))
        ctk.CTkButton(f_acc_ded, text="✏️ Editar deducción seleccionada", width=250, height=30,
                      font=(self.familia, 11, "bold"), fg_color="#2980b9",
                      hover_color="#1f618d",
                      command=self._editar_ded_asistente).pack(side="left", padx=(0, 8))
        ctk.CTkButton(f_acc_ded, text="➖ Quitar deducción seleccionada", width=240, height=30,
                      font=(self.familia, 11, "bold"), fg_color="#e74c3c",
                      hover_color="#c0392b",
                      command=self._quitar_ded_asistente).pack(side="left")

        self._pintar_traslados_asistente()
        self._actualizar_cat_asis()

    # ---------- utilidades del paso 4 ----------
    @staticmethod
    def _fecha_texto_asis(texto):
        try:
            return datetime.strptime(str(texto or "").strip(), "%d/%m/%Y").date()
        except Exception:
            return None

    def _calendario_asis(self, deduccion=False):
        entrada = self.ent_fecha_ded_asis if deduccion else self.ent_fecha_asis
        try:
            hoy = datetime.now()
            # Se abre en el mes/año del periodo elegido y con los feriados del cliente
            try:
                anio_cal, mes_cal, _q = self.app.periodo_actual()
            except Exception:
                anio_cal, mes_cal = hoy.year, hoy.month
            CalendarioPopup(self, entrada,
                            (lambda: self._actualizar_cat_asis()) if not deduccion else (lambda: None),
                            anio=anio_cal, mes=mes_cal,
                            dias_resaltados={d["fecha"].day: d["categoria"]
                                             for d in (getattr(self.app, "dias", []) or [])
                                             if d["fecha"].year == anio_cal and d["fecha"].month == mes_cal},
                            feriados=getattr(self.app, "feriados", {}) or {})
        except Exception as e:
            messagebox.showwarning("Calendario", "Escriba la fecha como dd/mm/aaaa." + chr(10) + str(e),
                                   parent=self)

    def _categoria_fecha_asis(self, fecha):
        try:
            return self.app._categoria_para_fecha(fecha)
        except Exception:
            return "normal"

    def _actualizar_cat_asis(self):
        fecha = self._fecha_texto_asis(self.ent_fecha_asis.get())
        if not fecha:
            self.lbl_cat_asis.configure(text="Escriba la fecha (dd/mm/aaaa).")
            return
        cat = self._categoria_fecha_asis(fecha)
        etiquetas = dict(CATEGORIAS)
        self.lbl_cat_asis.configure(
            text="Ese día es %s  →  se cobrará el precio de %s."
                 % (etiquetas.get(cat, cat), etiquetas.get(cat, cat)))

    def _indice_zona_asis(self, nombre, combo):
        valores = list(combo.cget("values"))
        if nombre in valores and valores.index(nombre) < len(self.app.rangos_viaje):
            return valores.index(nombre)
        return None

    def _agregar_traslado_asistente(self):
        fecha = self._fecha_texto_asis(self.ent_fecha_asis.get())
        if not fecha:
            return messagebox.showwarning("Fecha", "Escriba la fecha (dd/mm/aaaa).", parent=self)
        idx = self._indice_zona_asis(self.combo_zona_asis.get(), self.combo_zona_asis)
        if idx is None:
            return messagebox.showwarning("Zona", "Elija la zona del traslado.", parent=self)
        try:
            cant = float(str(self.ent_cant_asis.get()).replace(",", ".") or 0)
        except Exception:
            cant = 0.0
        if cant <= 0:
            return messagebox.showwarning(
                "Cantidad", "La cantidad de viajes debe ser mayor a 0 (puede ser 0.5).", parent=self)
        rg = self.app.rangos_viaje[idx]
        cat = self._categoria_fecha_asis(fecha)
        precio = float(rg.get("precio_%s" % cat, 0) or 0)
        vehiculo = self.combo_veh_asis.get()
        if str(vehiculo).startswith("—"):
            vehiculo = ""
        monto_base = precio * cant
        espera = self.app._leer_sobrecargo_espera(
            self.chk_espera_asis, self.ent_espera_pct_asis, monto_base)
        if espera is None:
            return
        espera_pct, espera_monto = espera
        rg["viajes"][cat] = float(rg["viajes"].get(cat, 0) or 0) + cant
        self.app.viajes_registrados.append({
            "fecha": fecha, "categoria": cat, "rango_idx": idx, "cantidad": cant,
            "vehiculo": vehiculo, "precio": precio, "monto": monto_base,
            "espera_pct": espera_pct, "espera_monto": espera_monto,
            "desde": rg.get("distancia_desde", 0), "hasta": rg.get("distancia_hasta", 0),
            "zona": rg.get("nombre", ""),
        })
        self._refrescar_totales_asis()

    def _quitar_traslado_asistente(self):
        sel = self.tabla_traslados.selection()
        if not sel:
            return messagebox.showwarning("Traslados", "Elija el traslado que quiere quitar.",
                                          parent=self)
        posicion = int(sel[0])
        if not (0 <= posicion < len(self.app.viajes_registrados)):
            return
        registro = self.app.viajes_registrados.pop(posicion)
        self._ajustar_viajes_zona(registro.get("rango_idx"), registro.get("categoria"),
                                  -float(registro.get("cantidad") or 1))
        self._refrescar_totales_asis()

    # ---------- editar traslados / deducciones ya registrados ----------
    def _vehiculos_asis(self):
        try:
            valores = list(self.combo_veh_asis.cget("values"))
        except Exception:
            valores = []
        return [v for v in valores if str(v or "").strip()] or ["— Sin vehículo —"]

    def _doble_clic_traslado(self, evento):
        """Doble clic sobre una fila de traslados: abre el editor."""
        try:
            if not self.tabla_traslados.identify_row(evento.y):
                return
        except Exception:
            return
        self._editar_traslado_asistente()

    def _doble_clic_ded(self, evento):
        """Doble clic sobre una fila de deducciones: abre el editor."""
        try:
            if not self.tabla_ded_asis.identify_row(evento.y):
                return
        except Exception:
            return
        self._editar_ded_asistente()

    def _editar_traslado_asistente(self):
        sel = self.tabla_traslados.selection()
        if not sel:
            return messagebox.showwarning("Traslados", "Elija el traslado que quiere editar.",
                                          parent=self)
        posicion = int(sel[0])
        if not (0 <= posicion < len(self.app.viajes_registrados)):
            return
        DialogoEditarItem(
            self, self.app, self.app.viajes_registrados[posicion],
            getattr(self, "_nombres_zonas_asis", []) or [], self._vehiculos_asis(),
            es_viaje=True,
            al_guardar=lambda nuevos: self._aplicar_edicion_traslado(posicion, nuevos))

    def _ajustar_viajes_zona(self, rango_idx, categoria, delta):
        """Suma/resta viajes al conteo de la zona indicada."""
        try:
            rg = self.app.rangos_viaje[rango_idx]
            cat = categoria if categoria in ("normal", "domingo", "feriado") else "normal"
            rg["viajes"][cat] = max(0.0, float(rg["viajes"].get(cat, 0) or 0) + float(delta))
        except Exception:
            pass

    def _aplicar_edicion_traslado(self, posicion, nuevos):
        """Aplica los cambios de un traslado y actualiza los conteos por zona."""
        if not (0 <= posicion < len(self.app.viajes_registrados)):
            return
        anterior = self.app.viajes_registrados[posicion]
        self._ajustar_viajes_zona(anterior.get("rango_idx"), anterior.get("categoria"),
                                  -float(anterior.get("cantidad") or 0))
        anterior.update(nuevos)
        self._ajustar_viajes_zona(nuevos.get("rango_idx"), nuevos.get("categoria"),
                                  float(nuevos.get("cantidad") or 0))
        self._refrescar_totales_asis()

    def _editar_ded_asistente(self):
        sel = self.tabla_ded_asis.selection()
        if not sel:
            return messagebox.showwarning("Deducciones", "Elija la deducción que quiere editar.",
                                          parent=self)
        posicion = int(sel[0])
        if not (0 <= posicion < len(self.app.deducciones_registradas)):
            return
        DialogoEditarItem(
            self, self.app, self.app.deducciones_registradas[posicion],
            getattr(self, "_nombres_zonas_asis", []) or [], [],
            es_viaje=False,
            al_guardar=lambda nuevos: self._aplicar_edicion_ded(posicion, nuevos))

    def _aplicar_edicion_ded(self, posicion, nuevos):
        if not (0 <= posicion < len(self.app.deducciones_registradas)):
            return
        self.app.deducciones_registradas[posicion].update(nuevos)
        self._refrescar_totales_asis()

    def _agregar_ded_asistente(self):
        fecha = self._fecha_texto_asis(self.ent_fecha_ded_asis.get())
        if not fecha:
            return messagebox.showwarning("Fecha", "Escriba la fecha de la deducción (dd/mm/aaaa).",
                                          parent=self)
        idx = self._indice_zona_asis(self.combo_zona_ded_asis.get(), self.combo_zona_ded_asis)
        if idx is None:
            return messagebox.showwarning("Zona", "Elija la zona de la deducción.", parent=self)
        try:
            cant = float(str(self.ent_cant_ded_asis.get()).replace(",", ".") or 0)
        except Exception:
            cant = 0.0
        if cant <= 0:
            return messagebox.showwarning(
                "Cantidad", "La cantidad debe ser mayor a 0 (puede ser 0.5).", parent=self)
        rg = self.app.rangos_viaje[idx]
        cat = self._categoria_fecha_asis(fecha)
        precio = float(rg.get("precio_%s" % cat, 0) or 0)
        self.app.deducciones_registradas.append({
            "fecha": fecha, "categoria": cat, "rango_idx": idx, "cantidad": cant,
            "motivo": self.ent_motivo_ded_asis.get().strip(),
            "precio": precio, "monto": precio * cant,
            "desde": rg.get("distancia_desde", 0), "hasta": rg.get("distancia_hasta", 0),
            "zona": rg.get("nombre", ""),
        })
        self._refrescar_totales_asis()

    def _quitar_ded_asistente(self):
        sel = self.tabla_ded_asis.selection()
        if not sel:
            return messagebox.showwarning("Deducciones", "Elija la deducción que quiere quitar.",
                                          parent=self)
        posicion = int(sel[0])
        if 0 <= posicion < len(self.app.deducciones_registradas):
            self.app.deducciones_registradas.pop(posicion)
        self._refrescar_totales_asis()

    def _refrescar_totales_asis(self):
        """Repinta las tablas del paso 4 y recalcula el cobro en la ventana principal."""
        self._pintar_traslados_asistente()
        try:
            self.app.pintar_viajes()          # deja las cantidades en la tabla principal
        except Exception:
            pass
        try:
            self.app._pintar_deducciones_registradas()
        except Exception:
            pass
        try:
            self.app.recalcular()
        except Exception as e:
            print("[Asistente] recalcular:", e)

    def _pintar_traslados_asistente(self):
        for tabla, origen in ((self.tabla_traslados, "viajes"),
                              (self.tabla_ded_asis, "deducciones")):
            try:
                tabla.delete(*tabla.get_children())
            except Exception:
                continue
            lista = (self.app.viajes_registrados if origen == "viajes"
                     else self.app.deducciones_registradas)
            for posicion, registro in enumerate(lista):
                idx = registro.get("rango_idx")
                zona_guardada = str(registro.get("zona") or "").strip()
                try:
                    rg = self.app.rangos_viaje[idx]
                    zona = (zona_guardada or rg.get("nombre")
                            or _etiqueta_rango(rg))
                except Exception:
                    zona = zona_guardada or "—"
                fecha = registro.get("fecha")
                fecha_txt = fecha.strftime("%d/%m/%Y") if hasattr(fecha, "strftime") else str(fecha)
                cat = str(registro.get("categoria") or "")
                etiqueta_cat = dict(CATEGORIAS).get(cat, cat)
                if origen == "viajes":
                    espera_pct = float(registro.get("espera_pct") or 0)
                    espera_monto = float(registro.get("espera_monto") or 0)
                    espera_txt = (f"{espera_pct:g}% · {formatear_moneda(espera_monto)}"
                                  if espera_monto > 0.005 else "—")
                    valores = (fecha_txt, zona, etiqueta_cat,
                               ("%g" % float(registro.get("cantidad", 1) or 0)),
                               registro.get("vehiculo", ""),
                               formatear_moneda(registro.get("monto", 0)),
                               espera_txt)
                else:
                    valores = (fecha_txt, zona, etiqueta_cat,
                               ("%g" % float(registro.get("cantidad", 1) or 0)),
                               registro.get("motivo", ""),
                               formatear_moneda(registro.get("monto", 0)))
                tabla.insert("", tk.END, iid=str(posicion), values=valores)


    def _paso_resumen(self):
        self._titulo("Paso 5 de 6 — Revisa el resumen",
                     "Este es el resultado del cálculo. Si algo no cuadra, puedes volver atrás.")
        self._recalcular_mostrando()
        f = self._tarjeta("📊 Resumen del cálculo")
        detalle = ""
        try:
            detalle = self.app.lbl_resumen.cget("text") or ""
        except Exception:
            pass
        ctk.CTkLabel(f, text=detalle or "Aún no hay datos para mostrar.", font=(self.familia, 11),
                     justify="left", wraplength=880, text_color="#333333").pack(
            anchor="w", padx=15, pady=(8, 4))
        try:
            total = self.app.lbl_total.cget("text") or ""
        except Exception:
            total = ""
        ctk.CTkLabel(f, text=total or "TOTAL A COBRAR: —", font=(self.familia, 18, "bold"),
                     text_color="#27ae60").pack(anchor="w", padx=15, pady=(6, 12))
        ctk.CTkButton(f, text="🔄 Recalcular", width=190, height=36, font=(self.familia, 11, "bold"),
                      fg_color="#7f8c8d", hover_color="#606b6b",
                      command=self._ir_a_resumen).pack(anchor="w", padx=15, pady=(0, 12))

    def _ir_a_resumen(self):
        self._ir_a(self.paso)

    @con_letrero("Calculando el cobro de la quincena…")
    def _recalcular_mostrando(self):
        """Recalcula mostrando el letrero centrado."""
        self.app.recalcular()

    # ---------------- PASO 6: Guardar y PDF ----------------
    def _paso_guardar(self):
        self._titulo("Paso 6 de 6 — Guarda y genera el PDF",
                     "Agrega una nota si lo deseas y guarda la quincena. "
                     "El PDF se guarda en la carpeta configurada en «Configuración del Sistema».")
        f = self._tarjeta("📝 Notas y acciones")
        fila = ctk.CTkFrame(f, fg_color="transparent")
        fila.pack(fill="x", padx=15, pady=(10, 6))
        ctk.CTkLabel(fila, text="📝 Notas:", font=(self.familia, 12, "bold")).pack(side="left", padx=(0, 6))
        self.ent_notas_a = ctk.CTkEntry(fila, width=620,
                                        placeholder_text="Comentarios adicionales del cobro...")
        self.ent_notas_a.pack(side="left")
        try:
            self.ent_notas_a.insert(0, self.app.ent_notas.get())
        except Exception:
            pass
        btns = ctk.CTkFrame(f, fg_color="transparent")
        btns.pack(fill="x", padx=15, pady=(8, 4))
        ctk.CTkButton(btns, text="💾 Guardar", width=220, height=40,
                      font=(self.familia, 13, "bold"), fg_color="#27ae60", hover_color="#1e8449",
                      command=self._guardar).pack(side="left", padx=(0, 10))
        ctk.CTkButton(btns, text="📄 Guardar y generar PDF", width=270, height=40,
                      font=(self.familia, 13, "bold"), fg_color="#c0392b", hover_color="#922b21",
                      command=self._guardar_y_pdf).pack(side="left")

        # 📤 Guardar + generar el PDF + enviarlo al cliente en un solo paso
        btns_envio = ctk.CTkFrame(f, fg_color="transparent")
        btns_envio.pack(fill="x", padx=15, pady=(2, 10))
        ctk.CTkLabel(btns_envio, text="📤 Guardar, generar el PDF y enviarlo:",
                     font=(self.familia, 11, "bold"),
                     text_color="#1f538d").pack(side="left", padx=(0, 8))
        ctk.CTkButton(btns_envio, text="📧 Enviar por correo", width=230, height=40,
                      font=(self.familia, 12, "bold"), fg_color="#2980b9",
                      hover_color="#1f618d",
                      command=lambda: self._guardar_pdf_y_enviar("correo")).pack(
            side="left", padx=(0, 10))
        ctk.CTkButton(btns_envio, text="💬 Enviar por WhatsApp", width=230, height=40,
                      font=(self.familia, 12, "bold"), fg_color="#27ae60",
                      hover_color="#1e8449",
                      command=lambda: self._guardar_pdf_y_enviar("whatsapp")).pack(side="left")
        ctk.CTkLabel(f, text="Sugerencia: si el PDF no se abre, ciérralo en tu visor y vuelve a generarlo.",
                     font=(self.familia, 10), text_color="#7f8c8d").pack(anchor="w", padx=15, pady=(0, 12))

    def _sincronizar_notas(self):
        try:
            self.app.ent_notas.delete(0, tk.END)
            self.app.ent_notas.insert(0, self.ent_notas_a.get().strip())
        except Exception:
            pass

    def _guardar(self):
        self._sincronizar_notas()
        try:
            if self.app.guardar_quincena():
                messagebox.showinfo("Listo", "La quincena se guardó correctamente.", parent=self)
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e), parent=self)

    def _guardar_y_pdf(self):
        self._sincronizar_notas()
        try:
            if not self.app.guardar_quincena():
                return
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e), parent=self)
            return
        try:
            ruta = self.app._generar_pdf_desde_registro(self.app.registro_editando)
            if ruta:
                abrir_documento(ruta)
        except Exception as e:
            messagebox.showerror("Error al generar el PDF", str(e), parent=self)

    def _guardar_pdf_y_enviar(self, canal):
        """Guarda la quincena, genera el PDF y lo envía por correo o WhatsApp."""
        self._sincronizar_notas()
        try:
            if not self.app.guardar_quincena():
                return
        except Exception as e:
            messagebox.showerror("Error al guardar", str(e), parent=self)
            return
        id_rec = self.app.registro_editando
        try:
            ruta = self.app._generar_pdf_desde_registro(id_rec)
        except Exception as e:
            messagebox.showerror("Error al generar el PDF", str(e), parent=self)
            return
        if not ruta:
            return
        enviador = EnviadorCobranza(self, self.app)
        if canal == "correo":
            enviador.enviar_correo(id_rec, ruta=ruta)
        else:
            enviador.enviar_whatsapp(id_rec, ruta=ruta)


if __name__ == "__main__":
    root = ctk.CTk()
    root.geometry("1000x760")
    app = CalculoCobranzaApp(root)
    root.mainloop()


# =========================================================
# 🏷️ VENTANA: ZONAS DEL CLIENTE CON SUS PRECIOS
# =========================================================
class VentanaZonasPrecio(ctk.CTkToplevel):
    """Precios por ZONA: cada zona con precio normal, domingo y feriado."""

    def __init__(self, parent, app, id_cliente, nombre_cliente):
        super().__init__(parent)
        self.app = app
        self.id_cliente = id_cliente
        self.nombre_cliente = nombre_cliente
        familia_fuente = "Helvetica" if sys.platform == "darwin" else "Arial"
        self.title("Zonas y precios — %s" % nombre_cliente)
        self.geometry("920x520")
        self.transient(parent)
        try:
            self.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(self, text="🏷️ ZONAS DEL CLIENTE  (normal / domingo / feriado / festivo)",
                     font=(familia_fuente, 14, "bold"), text_color="#0e6655").pack(
            anchor="w", padx=15, pady=(12, 2))
        ctk.CTkLabel(self, text="Cada viaje se cobra según la ZONA de destino.",
                     font=(familia_fuente, 10), text_color="gray").pack(anchor="w", padx=15)
        f_tabla = ctk.CTkFrame(self, fg_color="transparent")
        f_tabla.pack(fill="both", expand=True, padx=15, pady=8)
        self.tabla = ttk.Treeview(f_tabla, columns=("nombre", "normal", "domingo", "feriado", "festivo"),
                                  show="headings", selectmode="browse", height=8)
        for col, titulo, ancho in (("nombre", "Zona", 280), ("normal", "P. Normal", 110),
                                   ("domingo", "P. Domingo", 110), ("feriado", "P. Feriado", 110),
                                   ("festivo", "P. Festivo", 110)):
            self.tabla.heading(col, text=titulo, anchor="center")
            self.tabla.column(col, width=ancho, anchor="w" if col == "nombre" else "center")
        self.tabla.pack(side="left", fill="both", expand=True)
        barra = ttk.Scrollbar(f_tabla, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=barra.set)
        barra.pack(side="right", fill="y")
        f_edit = ctk.CTkFrame(self, corner_radius=8)
        f_edit.pack(fill="x", padx=15, pady=(0, 6))
        ctk.CTkLabel(f_edit, text="Zona:", font=(familia_fuente, 11, "bold")).grid(
            row=0, column=0, sticky="w", padx=(10, 4), pady=8)
        self.ent_nombre = ctk.CTkEntry(f_edit, width=210,
                                       placeholder_text="Ej.: Centro / Sur / Aeropuerto")
        self.ent_nombre.grid(row=0, column=1, sticky="w", padx=4, pady=8)
        ctk.CTkLabel(f_edit, text="Normal:", font=(familia_fuente, 11, "bold")).grid(
            row=0, column=2, sticky="w", padx=(12, 4))
        self.ent_normal = ctk.CTkEntry(f_edit, width=85, justify="center", placeholder_text="0.00")
        self.ent_normal.grid(row=0, column=3, sticky="w", padx=4)
        ctk.CTkLabel(f_edit, text="Domingo:", font=(familia_fuente, 11, "bold")).grid(
            row=0, column=4, sticky="w", padx=(12, 4))
        self.ent_domingo = ctk.CTkEntry(f_edit, width=85, justify="center", placeholder_text="0.00")
        self.ent_domingo.grid(row=0, column=5, sticky="w", padx=4)
        ctk.CTkLabel(f_edit, text="Feriado:", font=(familia_fuente, 11, "bold")).grid(
            row=0, column=6, sticky="w", padx=(12, 4))
        self.ent_feriado = ctk.CTkEntry(f_edit, width=78, justify="center", placeholder_text="0.00")
        self.ent_feriado.grid(row=0, column=7, sticky="w", padx=4)
        ctk.CTkLabel(f_edit, text="Festivo:", font=(familia_fuente, 11, "bold")).grid(
            row=0, column=8, sticky="w", padx=(10, 4))
        self.ent_festivo = ctk.CTkEntry(f_edit, width=78, justify="center", placeholder_text="0.00")
        self.ent_festivo.grid(row=0, column=9, sticky="w", padx=(4, 10))
        f_btn = ctk.CTkFrame(self, fg_color="transparent")
        f_btn.pack(fill="x", padx=15, pady=(0, 12))
        ctk.CTkButton(f_btn, text="➕ Agregar zona", width=150, font=(familia_fuente, 11, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=self.agregar).pack(side="left", padx=3)
        ctk.CTkButton(f_btn, text="✏️ Modificar", width=130, font=(familia_fuente, 11, "bold"),
                      fg_color="#2980b9", hover_color="#1f618d",
                      command=self.modificar).pack(side="left", padx=3)
        ctk.CTkButton(f_btn, text="🗑️ Eliminar", width=120, font=(familia_fuente, 11, "bold"),
                      fg_color="#c0392b", hover_color="#922b21",
                      command=self.eliminar).pack(side="left", padx=3)
        ctk.CTkButton(f_btn, text="✅ Guardar y cerrar", width=190,
                      font=(familia_fuente, 11, "bold"), fg_color="#1f538d",
                      hover_color="#154360",
                      command=self.guardar_cerrar).pack(side="right", padx=3)
        self.tabla.bind("<<TreeviewSelect>>", self._al_seleccionar)
        self.cargar()

    def cargar(self):
        for fila in self.tabla.get_children():
            self.tabla.delete(fila)
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            cursor = conn.cursor()
            cursor.execute("""
                SELECT id, nombre, precio_normal, precio_domingo, precio_feriado, precio_festivo
                FROM precios_viaje_zona WHERE id_cliente = %s ORDER BY nombre ASC
            """, (self.id_cliente,))
            for z in cursor.fetchall():
                self.tabla.insert("", tk.END, iid=str(z[0]),
                                  values=(z[1], "%.2f" % float(z[2] or 0),
                                          "%.2f" % float(z[3] or 0),
                                          "%.2f" % float(z[4] or 0),
                                          "%.2f" % float(z[5] or 0)))
            cursor.close()
        except Exception as e:
            messagebox.showerror("Zonas", "No se pudieron cargar las zonas:" + chr(10) + str(e),
                                 parent=self)
        finally:
            liberar_conexion(conn)

    def _al_seleccionar(self, _evento=None):
        sel = self.tabla.selection()
        if not sel:
            return
        valores = self.tabla.item(sel[0], "values")
        self.ent_nombre.delete(0, "end")
        self.ent_nombre.insert(0, valores[0])
        for entrada, valor in ((self.ent_normal, valores[1]),
                               (self.ent_domingo, valores[2]),
                               (self.ent_feriado, valores[3]),
                               (self.ent_festivo, valores[4])):
            entrada.delete(0, "end")
            entrada.insert(0, valor)

    @staticmethod
    def _numero(entrada):
        try:
            return float(str(entrada.get()).replace(",", ".").strip() or 0)
        except Exception:
            return 0.0

    def _datos(self):
        nombre = self.ent_nombre.get().strip()
        if not nombre:
            messagebox.showwarning("Zona", "Escriba el nombre de la zona.", parent=self)
            return None
        return (nombre, self._numero(self.ent_normal), self._numero(self.ent_domingo),
                self._numero(self.ent_feriado), self._numero(self.ent_festivo))

    def _guardar_fila(self, datos, id_zona=None):
        conn = conectar_db(silencioso=True)
        if not conn:
            return False
        try:
            cursor = conn.cursor()
            if id_zona:
                cursor.execute("""
                    UPDATE precios_viaje_zona
                    SET nombre=%s, precio_normal=%s, precio_domingo=%s, precio_feriado=%s,
                        precio_festivo=%s
                    WHERE id=%s
                """, datos + (id_zona,))
            else:
                cursor.execute("""
                    INSERT INTO precios_viaje_zona
                        (id_cliente, nombre, precio_normal, precio_domingo, precio_feriado,
                         precio_festivo)
                    VALUES (%s, %s, %s, %s, %s, %s)
                """, (self.id_cliente,) + datos)
            conn.commit()
            return True
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Zonas", "No se pudo guardar:" + chr(10) + str(e), parent=self)
            return False
        finally:
            liberar_conexion(conn)

    def agregar(self):
        datos = self._datos()
        if datos and self._guardar_fila(datos):
            self.cargar()
            self.ent_nombre.delete(0, "end")

    def modificar(self):
        sel = self.tabla.selection()
        if not sel:
            return messagebox.showwarning("Zonas", "Elija la zona a modificar.", parent=self)
        datos = self._datos()
        if datos and self._guardar_fila(datos, int(sel[0])):
            self.cargar()

    def eliminar(self):
        sel = self.tabla.selection()
        if not sel:
            return messagebox.showwarning("Zonas", "Elija la zona a eliminar.", parent=self)
        nombre = self.tabla.item(sel[0], "values")[0]
        if not messagebox.askyesno("Eliminar zona", "¿Eliminar la zona «%s»?" % nombre, parent=self):
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            cursor = conn.cursor()
            cursor.execute("DELETE FROM precios_viaje_zona WHERE id=%s", (int(sel[0]),))
            conn.commit()
        except Exception as e:
            messagebox.showerror("Zonas", "No se pudo eliminar:" + chr(10) + str(e), parent=self)
        finally:
            liberar_conexion(conn)
        self.cargar()

    def guardar_cerrar(self):
        try:
            if hasattr(self.app, "cargar_rangos_viaje"):
                self.app.cargar_rangos_viaje()
        except Exception:
            pass
        self.destroy()
