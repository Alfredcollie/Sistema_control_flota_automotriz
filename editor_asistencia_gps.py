# -*- coding: utf-8 -*-
"""Editor de una marca de Asistencia GPS (solo Administrador / Super Administrador).

Permite corregir una marca del día: fecha y hora (hora Perú), placa, actividad,
GPS/ubicación y selfie. El borrado de todas las marcas del día está en
modulo_asistencia_gps.py.

Si se reemplaza o quita la selfie, la marca queda como NO verificada facialmente
(similitud vacía): la selfie original era la evidencia del reconocimiento.
"""
from __future__ import annotations

import base64
import io
import unicodedata
from datetime import date, datetime, timedelta, timezone

from tkinter import messagebox, ttk

import customtkinter as ctk

from conexion import conectar_db, liberar_conexion, registrar_auditoria
from dialogos_seguros import seleccionar_archivo_dialogo
import asistencia_gps_core as core


SIN_ACTIVIDAD = "(sin actividad)"
SIN_UBICACION = "(sin ubicación)"
OTRA_UBICACION = "(otra / no configurada)"
ACTIVIDADES = ("Despacho", "Producción")

_ETIQUETAS = {
    "fecha_hora": "hora",
    "placa": "placa",
    "actividad": "actividad",
    "latitud": "latitud",
    "longitud": "longitud",
    "precision_gps": "precisión GPS",
    "ubicacion_id": "ID de ubicación",
    "ubicacion_nombre": "ubicación",
    "distancia_metros": "distancia",
    "radio_metros": "radio",
}


# ---------------------------------------------------------------------------
# Validación (sin interfaz, para poder probarla por separado)
# ---------------------------------------------------------------------------
def _parsear_fecha(texto):
    texto = str(texto or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except Exception:
            continue
    raise ValueError("La fecha debe escribirse como dd/mm/aaaa (ejemplo: 28/12/2026).")


def _parsear_hora(texto):
    texto = str(texto or "").strip()
    for formato in ("%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(texto, formato).time()
        except Exception:
            continue
    raise ValueError("La hora debe escribirse como HH:MM o HH:MM:SS (ejemplo: 08:15:00).")


def _parsear_float(texto, etiqueta, minimo=None, maximo=None, obligatorio=False):
    texto = str(texto or "").strip().replace(",", ".")
    if texto == "":
        if obligatorio:
            raise ValueError("Indica %s." % etiqueta)
        return None
    try:
        valor = float(texto)
    except Exception:
        raise ValueError("%s debe ser un número (ejemplo: -12.046374)." % etiqueta)
    if valor != valor or valor in (float("inf"), float("-inf")):
        raise ValueError("%s debe ser un número válido." % etiqueta)
    if minimo is not None and valor < minimo:
        raise ValueError("%s no puede ser menor que %s." % (etiqueta, minimo))
    if maximo is not None and valor > maximo:
        raise ValueError("%s no puede ser mayor que %s." % (etiqueta, maximo))
    return valor


def _parsear_entero(texto, etiqueta):
    texto = str(texto or "").strip()
    if texto == "":
        return None
    try:
        valor = int(texto)
    except Exception:
        raise ValueError("%s debe ser un número entero." % etiqueta)
    if valor <= 0:
        raise ValueError("%s debe ser un entero positivo." % etiqueta)
    return valor


def _normalizar_actividad(valor):
    texto = str(valor or "").strip()
    if texto in ("", SIN_ACTIVIDAD):
        return ""
    normal = "".join(
        c for c in unicodedata.normalize("NFKD", texto.lower())
        if not unicodedata.combining(c)
    )
    if normal == "despacho":
        return "Despacho"
    if normal == "produccion":
        return "Producción"
    raise ValueError("La actividad debe ser Despacho, Producción o (sin actividad).")


def validar_campos_marca(campos, ahora=None, permitir_sin_gps=False):
    """Valida el formulario y devuelve las columnas listas para guardar.

    `campos` usa las claves: fecha, hora, placa, actividad, latitud, longitud,
    precision_gps, ubicacion_id, ubicacion_nombre, distancia_metros,
    radio_metros, selfie_cambiada y selfie_base64.

    `permitir_sin_gps` se usa con las marcas manuales por contingencia: si la
    latitud y la longitud están vacías, se guardan como NULL (sin GPS).
    """
    if ahora is None:
        ahora = datetime.now(core.TZ_LIMA)
    elif ahora.tzinfo is None:
        ahora = ahora.replace(tzinfo=core.TZ_LIMA)

    fecha = _parsear_fecha(campos.get("fecha"))
    hora = _parsear_hora(campos.get("hora"))
    fecha_hora = datetime.combine(fecha, hora, tzinfo=core.TZ_LIMA)
    if fecha_hora > ahora + timedelta(minutes=2):
        raise ValueError("La fecha y hora de la marca no puede ser futura.")

    lat_txt = str(campos.get("latitud") or "").strip()
    lon_txt = str(campos.get("longitud") or "").strip()
    if permitir_sin_gps and not lat_txt and not lon_txt:
        latitud = None
        longitud = None
    else:
        latitud = _parsear_float(lat_txt, "La latitud", -90.0, 90.0, obligatorio=True)
        longitud = _parsear_float(lon_txt, "La longitud", -180.0, 180.0, obligatorio=True)
    precision = _parsear_float(campos.get("precision_gps"), "La precisión GPS", 0.0, 99999.0)
    distancia = _parsear_float(campos.get("distancia_metros"), "La distancia", 0.0, None)
    radio = _parsear_float(campos.get("radio_metros"), "El radio", 0.0, None)
    if radio is not None and radio <= 0:
        raise ValueError("El radio debe ser mayor que 0 metros (o dejarse vacío).")
    ubicacion_id = _parsear_entero(campos.get("ubicacion_id"), "El ID de ubicación")
    ubicacion_nombre = str(campos.get("ubicacion_nombre") or "").strip()
    if len(ubicacion_nombre) > 150:
        raise ValueError("El nombre de la ubicación no puede superar 150 caracteres.")
    placa = str(campos.get("placa") or "").strip().upper()
    if len(placa) > 30:
        raise ValueError("La placa no puede superar 30 caracteres.")
    actividad = _normalizar_actividad(campos.get("actividad"))

    valores = {
        "fecha_hora": fecha_hora,
        "latitud": latitud,
        "longitud": longitud,
        "precision_gps": precision,
        "ubicacion_id": ubicacion_id,
        "ubicacion_nombre": ubicacion_nombre or None,
        "distancia_metros": distancia,
        "radio_metros": radio,
        "placa": placa or None,
        "actividad": actividad or None,
    }
    if campos.get("selfie_cambiada"):
        b64 = str(campos.get("selfie_base64") or "").strip()
        valores["selfie_base64"] = b64 or None
        valores["selfie_mime"] = "image/jpeg"
        valores["verificado_facial"] = False
        valores["similitud_facial"] = None
    return valores


def _mismo_valor(columna, anterior, nuevo):
    if columna in ("latitud", "longitud", "precision_gps", "distancia_metros",
                   "radio_metros", "similitud_facial"):
        if anterior is None and nuevo is None:
            return True
        if anterior is None or nuevo is None:
            return False
        try:
            return abs(float(anterior) - float(nuevo)) < 1e-9
        except Exception:
            return False
    if columna == "ubicacion_id":
        try:
            a = int(anterior) if anterior is not None else None
            b = int(nuevo) if nuevo is not None else None
        except Exception:
            return anterior == nuevo
        return a == b
    if columna == "verificado_facial":
        return bool(anterior) == bool(nuevo)
    if columna == "fecha_hora":
        if not isinstance(anterior, datetime) or not isinstance(nuevo, datetime):
            return anterior == nuevo
        if anterior.tzinfo is None:
            anterior = anterior.replace(tzinfo=timezone.utc)
        if nuevo.tzinfo is None:
            nuevo = nuevo.replace(tzinfo=timezone.utc)
        return abs((anterior - nuevo).total_seconds()) < 1.0
    return str(anterior or "").strip() == str(nuevo or "").strip()


def cambios_respecto(actual, valores):
    """Devuelve solo las columnas cuyo valor realmente cambia."""
    cambios = {}
    for columna, nuevo in valores.items():
        if _mismo_valor(columna, actual.get(columna), nuevo):
            continue
        cambios[columna] = nuevo
    return cambios


def _a_lima(valor):
    if not isinstance(valor, datetime):
        return None
    if valor.tzinfo is None:
        valor = valor.replace(tzinfo=timezone.utc)
    return valor.astimezone(core.TZ_LIMA)


def _num_texto(valor):
    if valor is None:
        return ""
    try:
        texto = ("%.8f" % float(valor)).rstrip("0").rstrip(".")
    except Exception:
        return str(valor)
    return texto or "0"


def _texto_valor(columna, valor):
    if columna == "fecha_hora":
        v = _a_lima(valor)
        return v.strftime("%d/%m/%Y %H:%M:%S") if v else "(vacío)"
    if valor is None or (isinstance(valor, str) and not valor.strip()):
        return "(vacío)"
    if isinstance(valor, float):
        return _num_texto(valor)
    return str(valor)


def describir_cambios(actual, cambios):
    """Resumen legible de los cambios para la bitácora de auditoría."""
    partes = []
    for columna, etiqueta in _ETIQUETAS.items():
        if columna not in cambios:
            continue
        partes.append("%s %s → %s" % (
            etiqueta, _texto_valor(columna, actual.get(columna)),
            _texto_valor(columna, cambios.get(columna))))
    if "selfie_base64" in cambios:
        partes.append("selfie reemplazada" if cambios.get("selfie_base64") else "selfie eliminada")
        partes.append("verificación facial reiniciada (no verificada)")
    return "; ".join(partes) or "sin detalle"


def procesar_selfie_archivo(ruta):
    """Convierte una imagen en la selfie JPEG que guarda la app (480 px, calidad 82)."""
    try:
        from PIL import Image, ImageOps
    except Exception:
        raise ValueError("No se pudo importar Pillow para procesar la selfie.")
    try:
        with open(ruta, "rb") as fh:
            datos = fh.read()
        imagen = Image.open(io.BytesIO(datos))
        imagen.verify()
        imagen = Image.open(io.BytesIO(datos))
        imagen = ImageOps.exif_transpose(imagen).convert("RGB")
        imagen.thumbnail((480, 480))
        salida = io.BytesIO()
        imagen.save(salida, format="JPEG", quality=82, optimize=True)
        datos = salida.getvalue()
    except Exception:
        raise ValueError("El archivo elegido no es una imagen válida.")
    if len(datos) < 800:
        raise ValueError("La imagen resultante es demasiado pequeña para guardarse como selfie.")
    return base64.b64encode(datos).decode("ascii"), datos


# ---------------------------------------------------------------------------
# Ventana
# ---------------------------------------------------------------------------
class EditorMarcaDia(ctk.CTkToplevel):
    """Ventana modal para corregir las marcas de un chofer en un día."""

    def __init__(self, padre, resumen, usuario="Sistema", rol="", al_guardar=None):
        super().__init__(padre)
        self._usuario = usuario
        self._rol = str(rol or "").strip()
        self._al_guardar = al_guardar
        self._dni = str(resumen.get("dni") or "").strip()
        self._nombre = str(resumen.get("nombre") or "Chofer").strip() or "Chofer"
        dia = resumen.get("fecha")
        if not isinstance(dia, date):
            try:
                dia = datetime.strptime(str(resumen.get("fecha_texto") or ""), "%d/%m/%Y").date()
            except Exception:
                dia = None
        self._dia = dia
        self._fecha_texto = resumen.get("fecha_texto") or (dia.strftime("%d/%m/%Y") if dia else "")
        self._marcas = []
        self._mapa_iid = {}
        self._ubicaciones = []
        self._mapa_ubicaciones = {}
        self._seleccionada = None
        self._selfie_cambio = None
        self._imagen_selfie = None
        self._firma_cargada = None
        self._guardando = False
        self._cerrando = False
        self.title("Editar marcaciones · %s · %s" % (self._nombre, self._fecha_texto))
        self.minsize(960, 600)
        try:
            self.transient(padre)
            self.grab_set()
            self.after(120, self.focus_force)
        except Exception:
            pass
        self.protocol("WM_DELETE_WINDOW", self._cerrar)
        self._construir()
        self._posicionar(padre)
        self.after(60, self._recargar)

    def _posicionar(self, padre):
        """Tamaño y posición visibles incluso en pantallas de 1366x768."""
        ancho, alto = 1080, 660
        try:
            self.geometry("%dx%d" % (ancho, alto))
            self.update_idletasks()
            pantalla_w = self.winfo_screenwidth()
            pantalla_h = self.winfo_screenheight()
            x = padre.winfo_rootx() + max(0, (padre.winfo_width() - ancho) // 2)
            y = padre.winfo_rooty() + max(0, (padre.winfo_height() - alto) // 2)
            x = max(0, min(x, max(0, pantalla_w - ancho - 8)))
            y = max(0, min(y, max(0, pantalla_h - alto - 80)))
            self.geometry("+%d+%d" % (x, y))
        except Exception:
            pass

    # ------------------------------------------------------------------ UI
    def _construir(self):
        cab = ctk.CTkFrame(self, fg_color="#1f538d", corner_radius=0)
        cab.pack(fill="x")
        ctk.CTkButton(cab, text="✖ Cerrar", width=85, height=28,
                      fg_color="#c0392b", hover_color="#922b21",
                      command=self._cerrar).pack(side="right", padx=10, pady=10)
        textos = ctk.CTkFrame(cab, fg_color="transparent")
        textos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(textos, text="✏️ Editar marca del día",
                     font=("Arial", 17, "bold"), text_color="white").pack(anchor="w", padx=15, pady=(10, 0))
        ctk.CTkLabel(textos, text="%s  ·  DNI %s  ·  %s  ·  Solo Administrador / Super Administrador" % (
            self._nombre, self._dni or "—", self._fecha_texto),
            font=("Arial", 11), text_color="#d6eaf8").pack(anchor="w", padx=15, pady=(0, 10))

        pie = ctk.CTkFrame(self, fg_color="transparent")
        pie.pack(side="bottom", fill="x", padx=12, pady=(0, 10))
        self.lbl_estado = ctk.CTkLabel(pie, text="", font=("Arial", 10),
                                       text_color="#5d6d7e", anchor="w", justify="left")
        self.lbl_estado.pack(side="left", padx=(0, 8))
        self.btn_guardar = ctk.CTkButton(pie, text="💾 Guardar cambios", width=160, height=34,
                                         font=("Arial", 11, "bold"), fg_color="#27ae60",
                                         hover_color="#1e8449", command=self._guardar)
        self.btn_guardar.pack(side="right")
        ctk.CTkButton(pie, text="↩️ Descartar cambios", width=170, height=34,
                      fg_color="#5d6d7e", hover_color="#465563",
                      command=self._descartar).pack(side="right", padx=(0, 6))

        cuerpo = ctk.CTkFrame(self, fg_color="transparent")
        cuerpo.pack(fill="both", expand=True, padx=12, pady=10)

        # Izquierda: las marcas del día.
        f_izq = ctk.CTkFrame(cuerpo, corner_radius=8, fg_color="#ffffff",
                             border_width=1, border_color="#d5dfe9")
        f_izq.pack(side="left", fill="y", padx=(0, 8))
        ctk.CTkLabel(f_izq, text="Marcas del día", font=("Arial", 12, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=10, pady=(8, 0))
        self.lbl_marcas = ctk.CTkLabel(f_izq, text="—", font=("Arial", 9), text_color="#5d6d7e")
        self.lbl_marcas.pack(anchor="w", padx=10, pady=(0, 4))
        estilo = ttk.Style()
        try:
            estilo.configure("EditorMarcas.Treeview", font=("Arial", 10), rowheight=26,
                             background="#ffffff", fieldbackground="#ffffff")
            estilo.configure("EditorMarcas.Treeview.Heading", font=("Arial", 9, "bold"),
                             foreground="#1b2631", background="#dfeaf5", relief="flat",
                             padding=(4, 4))
            estilo.map("EditorMarcas.Treeview.Heading",
                       foreground=[("active", "#1b2631")],
                       background=[("active", "#c9dbed")])
            estilo.map("EditorMarcas.Treeview",
                       background=[("selected", "#d6eaf8")],
                       foreground=[("selected", "#1b2631")])
        except Exception:
            pass
        columnas = ("pos", "hora", "placa", "actividad")
        self.tabla = ttk.Treeview(f_izq, columns=columnas, show="headings",
                                  selectmode="browse", style="EditorMarcas.Treeview", height=16)
        for col, titulo, ancho in (("pos", "#", 30), ("hora", "Hora", 78),
                                   ("placa", "Placa", 88), ("actividad", "Actividad", 100)):
            self.tabla.heading(col, text=titulo)
            self.tabla.column(col, width=ancho, minwidth=ancho, anchor="center", stretch=False)
        self.tabla.pack(fill="both", expand=True, padx=8, pady=(0, 4))
        self.tabla.bind("<<TreeviewSelect>>", self._al_seleccionar)
        ctk.CTkLabel(f_izq, text="Seleccione la marca que desea corregir.",
                     font=("Arial", 9), text_color="#7f8c8d").pack(anchor="w", padx=10, pady=(0, 8))

        # Derecha: formulario con todos los campos de la marca.
        f_der = ctk.CTkFrame(cuerpo, fg_color="transparent")
        f_der.pack(side="left", fill="both", expand=True)
        self.form = ctk.CTkScrollableFrame(f_der, fg_color="#ffffff", border_width=1,
                                           border_color="#d5dfe9", corner_radius=8)
        self.form.pack(fill="both", expand=True)

        self._seccion("📅 Fecha y hora (hora Perú)")
        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Fecha", width=150, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.ent_fecha = ctk.CTkEntry(fila, width=120, placeholder_text="dd/mm/aaaa")
        self.ent_fecha.pack(side="left")
        ctk.CTkLabel(fila, text="Hora", width=50, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(20, 0))
        self.ent_hora = ctk.CTkEntry(fila, width=110, placeholder_text="HH:MM:SS")
        self.ent_hora.pack(side="left")

        self._seccion("🚚 Unidad y actividad")
        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Placa", width=150, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.cmb_placa = ctk.CTkComboBox(fila, values=[""], width=170)
        self.cmb_placa.pack(side="left")
        ctk.CTkLabel(fila, text="Actividad", width=80, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(20, 0))
        self.cmb_actividad = ctk.CTkComboBox(
            fila, values=[SIN_ACTIVIDAD] + list(ACTIVIDADES), width=150, state="readonly")
        self.cmb_actividad.pack(side="left")
        ctk.CTkLabel(self.form,
                     text="Se ofrecen las placas de las unidades operativas de Flota; también puede "
                          "escribir otra. La placa se guarda en mayúsculas.",
                     font=("Arial", 9), text_color="#7f8c8d", justify="left",
                     wraplength=620).pack(anchor="w", padx=10, pady=(0, 4))

        self._seccion("📍 GPS y ubicación")
        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Ubicación", width=150, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.cmb_ubicacion = ctk.CTkComboBox(
            fila, values=[SIN_UBICACION, OTRA_UBICACION], width=330,
            state="readonly", command=self._al_elegir_ubicacion)
        self.cmb_ubicacion.pack(side="left")

        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Latitud", width=150, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.ent_lat = ctk.CTkEntry(fila, width=130)
        self.ent_lat.pack(side="left")
        ctk.CTkLabel(fila, text="Longitud", width=80, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(20, 0))
        self.ent_lon = ctk.CTkEntry(fila, width=130)
        self.ent_lon.pack(side="left")

        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Precisión GPS (m)", width=150, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.ent_precision = ctk.CTkEntry(fila, width=110)
        self.ent_precision.pack(side="left")
        ctk.CTkLabel(fila, text="Distancia (m)", width=95, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(14, 0))
        self.ent_distancia = ctk.CTkEntry(fila, width=100)
        self.ent_distancia.pack(side="left")
        ctk.CTkLabel(fila, text="Radio (m)", width=70, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(14, 0))
        self.ent_radio = ctk.CTkEntry(fila, width=80)
        self.ent_radio.pack(side="left")

        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Ubicación ID", width=150, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.ent_ubic_id = ctk.CTkEntry(fila, width=80)
        self.ent_ubic_id.pack(side="left")
        ctk.CTkLabel(fila, text="Nombre", width=70, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(20, 0))
        self.ent_ubic_nombre = ctk.CTkEntry(fila, width=300)
        self.ent_ubic_nombre.pack(side="left")
        ctk.CTkLabel(self.form,
                     text="Al elegir una ubicación configurada se completan su ID, nombre, latitud, "
                          "longitud y radio. Si corrige la latitud o la longitud y la ubicación está "
                          "configurada, la distancia se recalcula al salir del campo.",
                     font=("Arial", 9), text_color="#7f8c8d", justify="left",
                     wraplength=620).pack(anchor="w", padx=10, pady=(0, 4))
        self.ent_lat.bind("<FocusOut>", self._recalcular_distancia)
        self.ent_lon.bind("<FocusOut>", self._recalcular_distancia)
        self.ent_ubic_id.bind("<FocusOut>", self._recalcular_distancia)

        self._seccion("🤳 Selfie")
        f_selfie = ctk.CTkFrame(self.form, fg_color="transparent")
        f_selfie.pack(fill="x", padx=10, pady=(0, 4))
        self.lbl_selfie = ctk.CTkLabel(f_selfie, text="Sin selfie", width=160, height=160,
                                       fg_color="#eef3f8", corner_radius=8,
                                       font=("Arial", 10), text_color="#5d6d7e")
        self.lbl_selfie.pack(side="left")
        botones = ctk.CTkFrame(f_selfie, fg_color="transparent")
        botones.pack(side="left", fill="y", padx=(12, 0))
        ctk.CTkButton(botones, text="📷 Cambiar selfie…", width=170, height=30,
                      fg_color="#2980b9", hover_color="#1f6392",
                      command=self._elegir_selfie).pack(anchor="w")
        ctk.CTkButton(botones, text="🗑️ Quitar selfie", width=170, height=30,
                      fg_color="#c0392b", hover_color="#922b21",
                      command=self._quitar_selfie).pack(anchor="w", pady=(6, 0))
        self.lbl_selfie_info = ctk.CTkLabel(botones, text="", font=("Arial", 9),
                                            text_color="#5d6d7e")
        self.lbl_selfie_info.pack(anchor="w", pady=(6, 0))
        ctk.CTkLabel(self.form,
                     text="La selfie se guarda como JPEG de hasta 480 px (igual que la app). "
                          "⚠ Si la cambia o la quita, la marca quedará como NO verificada facialmente "
                          "(similitud vacía), porque la selfie es la evidencia del reconocimiento.",
                     font=("Arial", 9), text_color="#7f8c8d", justify="left",
                     wraplength=640).pack(anchor="w", padx=10, pady=(0, 10))

    def _seccion(self, titulo):
        ctk.CTkLabel(self.form, text=titulo, font=("Arial", 12, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=10, pady=(10, 2))
        ctk.CTkLabel(self.form, text="─" * 110, font=("Arial", 6),
                     text_color="#d5dfe9").pack(anchor="w", padx=10, pady=(0, 4))

    # ------------------------------------------------------------- utilidades
    def _estado(self, texto, error=False):
        try:
            self.lbl_estado.configure(text=texto, text_color="#c0392b" if error else "#5d6d7e")
        except Exception:
            pass

    @staticmethod
    def _poner(widget, valor):
        widget.delete(0, "end")
        widget.insert(0, "" if valor is None else str(valor))

    def _firma_formulario(self):
        try:
            valores = (
                self.ent_fecha.get(), self.ent_hora.get(), self.cmb_placa.get(),
                self.cmb_actividad.get(), self.cmb_ubicacion.get(), self.ent_lat.get(),
                self.ent_lon.get(), self.ent_precision.get(), self.ent_distancia.get(),
                self.ent_radio.get(), self.ent_ubic_id.get(), self.ent_ubic_nombre.get(),
                self._selfie_cambio or "",
            )
            return tuple(str(v) for v in valores)
        except Exception:
            return ()

    def _hay_cambios_sin_guardar(self):
        if self._seleccionada is None:
            return False
        if self._selfie_cambio is not None:
            return True
        return self._firma_formulario() != self._firma_cargada

    # -------------------------------------------------------------- carga
    def _consultar_placas(self, conn):
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT DISTINCT BTRIM(placa) FROM flota_vehiculos "
                    "WHERE BTRIM(COALESCE(placa, '')) <> '' "
                    "  AND LOWER(BTRIM(COALESCE(estado, ''))) = 'operativo' "
                    "ORDER BY 1")
                return [str(r[0]).strip() for r in cur.fetchall() if str(r[0] or "").strip()]
        except Exception:
            return []

    def _recargar(self, seleccionar_id=None):
        self._selfie_cambio = None
        if self._dia is None:
            self._estado("No se pudo determinar la fecha del día.", error=True)
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            self._estado("Sin conexión con Supabase.", error=True)
            return
        try:
            resumenes = core.listar_resumenes(conn, self._dia, self._dia, self._dni)
            ubicaciones = core.listar_ubicaciones(conn, solo_activas=False)
        except Exception as e:
            self._estado("No se pudieron leer las marcas: %s" % e, error=True)
            return
        finally:
            liberar_conexion(conn)

        self._ubicaciones = ubicaciones
        self._mapa_ubicaciones = {}
        valores_ubic = [SIN_UBICACION, OTRA_UBICACION]
        for u in ubicaciones:
            etiqueta = "%s · ID %s" % (u["nombre"], u["id"])
            self._mapa_ubicaciones[etiqueta] = u
            valores_ubic.append(etiqueta)
        try:
            self.cmb_ubicacion.configure(values=valores_ubic)
        except Exception:
            pass

        conn = conectar_db(silencioso=True)
        if conn:
            try:
                placas = self._consultar_placas(conn)
            except Exception:
                placas = []
            finally:
                liberar_conexion(conn)
        else:
            placas = []
        try:
            self.cmb_placa.configure(values=[""] + placas)
        except Exception:
            pass

        self._marcas = []
        for r in resumenes:
            self._marcas.extend(r.get("marcas") or [])
        self._pintar_tabla(seleccionar_id)

    def _pintar_tabla(self, seleccionar_id=None):
        for iid in self.tabla.get_children():
            self.tabla.delete(iid)
        self._mapa_iid = {}
        for idx, m in enumerate(self._marcas):
            iid = self.tabla.insert("", "end", values=(
                idx + 1,
                core.hora_texto(m.get("fecha_hora")) or "—",
                m.get("placa") or "—",
                m.get("actividad") or "—",
            ))
            self._mapa_iid[iid] = idx
        self.lbl_marcas.configure(text="%d marca(s) · %s" % (len(self._marcas), self._fecha_texto))
        if not self._marcas:
            self._seleccionada = None
            self._limpiar_formulario()
            self._estado("Este día ya no tiene marcas.", error=True)
            return
        destino = None
        if seleccionar_id is not None:
            for iid, idx in self._mapa_iid.items():
                if int(self._marcas[idx].get("id") or 0) == int(seleccionar_id):
                    destino = iid
                    break
        if destino is None:
            destino = next(iter(self._mapa_iid))
        self.tabla.selection_set(destino)
        self.tabla.focus(destino)
        self.tabla.see(destino)
        self._cargar_marca(self._mapa_iid[destino])

    def _al_seleccionar(self, evento=None):
        sel = self.tabla.selection()
        if not sel:
            return
        idx = self._mapa_iid.get(sel[0])
        if idx is None:
            return
        if self._seleccionada is not None and self._seleccionada is self._marcas[idx]:
            return
        self._cargar_marca(idx)

    def _poner_valores_actividad(self, actividad):
        valores = [SIN_ACTIVIDAD] + list(ACTIVIDADES)
        if actividad and actividad not in ACTIVIDADES:
            valores.append(actividad)
        try:
            self.cmb_actividad.configure(values=valores)
        except Exception:
            pass

    def _poner_combo_ubicacion(self, uid, nombre):
        etiqueta = None
        if uid is not None:
            try:
                for lab, u in self._mapa_ubicaciones.items():
                    if int(u["id"]) == int(uid):
                        etiqueta = lab
                        break
            except Exception:
                etiqueta = None
        if etiqueta is None:
            etiqueta = OTRA_UBICACION if (uid is not None or str(nombre or "").strip()) else SIN_UBICACION
        try:
            self.cmb_ubicacion.set(etiqueta)
        except Exception:
            pass

    def _cargar_marca(self, idx):
        if idx < 0 or idx >= len(self._marcas):
            return
        m = self._marcas[idx]
        self._seleccionada = m
        self._selfie_cambio = None
        fh = _a_lima(m.get("fecha_hora"))
        self._poner(self.ent_fecha, fh.strftime("%d/%m/%Y") if fh else "")
        self._poner(self.ent_hora, fh.strftime("%H:%M:%S") if fh else "")
        self.cmb_placa.set(str(m.get("placa") or ""))
        actividad = str(m.get("actividad") or "").strip()
        self._poner_valores_actividad(actividad)
        self.cmb_actividad.set(actividad or SIN_ACTIVIDAD)
        self._poner(self.ent_lat, _num_texto(m.get("latitud")))
        self._poner(self.ent_lon, _num_texto(m.get("longitud")))
        self._poner(self.ent_precision, _num_texto(m.get("precision_gps")))
        self._poner(self.ent_distancia, _num_texto(m.get("distancia_metros")))
        self._poner(self.ent_radio, _num_texto(m.get("radio_metros")))
        uid = m.get("ubicacion_id")
        self._poner(self.ent_ubic_id, "" if uid is None else str(int(uid)))
        self._poner(self.ent_ubic_nombre, str(m.get("ubicacion_nombre") or ""))
        self._poner_combo_ubicacion(uid, str(m.get("ubicacion_nombre") or ""))
        self._actualizar_vista_selfie()
        try:
            self.btn_guardar.configure(state="normal")
        except Exception:
            pass
        self._firma_cargada = self._firma_formulario()
        self._estado("Marca #%s · %s · %s" % (m.get("id"), self._nombre, self._fecha_texto))

    def _limpiar_formulario(self):
        for w in (self.ent_fecha, self.ent_hora, self.ent_lat, self.ent_lon,
                  self.ent_precision, self.ent_distancia, self.ent_radio,
                  self.ent_ubic_id, self.ent_ubic_nombre):
            self._poner(w, "")
        self.cmb_placa.set("")
        self.cmb_actividad.set(SIN_ACTIVIDAD)
        self.cmb_ubicacion.set(SIN_UBICACION)
        self._selfie_cambio = None
        self._actualizar_vista_selfie()
        try:
            self.btn_guardar.configure(state="disabled")
        except Exception:
            pass
        self._firma_cargada = self._firma_formulario()

    # ------------------------------------------------------------ ubicación
    def _al_elegir_ubicacion(self, valor=None):
        if self._seleccionada is None:
            return
        texto = valor if valor is not None else self.cmb_ubicacion.get()
        if texto == SIN_UBICACION:
            self._poner(self.ent_ubic_id, "")
            self._poner(self.ent_ubic_nombre, "")
        elif texto == OTRA_UBICACION:
            pass
        else:
            u = self._mapa_ubicaciones.get(texto)
            if not u:
                return
            self._poner(self.ent_ubic_id, u["id"])
            self._poner(self.ent_ubic_nombre, u["nombre"])
            self._poner(self.ent_lat, _num_texto(u["latitud"]))
            self._poner(self.ent_lon, _num_texto(u["longitud"]))
            self._poner(self.ent_radio, _num_texto(u["radio_metros"]))
            self._recalcular_distancia()
        self._estado("Ubicación actualizada en el formulario (sin guardar).")

    def _recalcular_distancia(self, evento=None):
        try:
            uid = int(str(self.ent_ubic_id.get()).strip())
        except Exception:
            return
        ubicacion = None
        for u in self._ubicaciones:
            try:
                if int(u["id"]) == uid:
                    ubicacion = u
                    break
            except Exception:
                continue
        if not ubicacion:
            return
        try:
            lat = float(str(self.ent_lat.get()).replace(",", "."))
            lon = float(str(self.ent_lon.get()).replace(",", "."))
        except Exception:
            return
        try:
            dist = core.distancia_metros(lat, lon, float(ubicacion["latitud"]), float(ubicacion["longitud"]))
        except Exception:
            return
        self._poner(self.ent_distancia, "%.2f" % dist)

    # --------------------------------------------------------------- selfie
    def _actualizar_vista_selfie(self):
        if self._seleccionada is None:
            b64 = ""
        elif self._selfie_cambio is None:
            b64 = str(self._seleccionada.get("selfie_base64") or "")
        else:
            b64 = str(self._selfie_cambio or "")
        if not b64:
            self._imagen_selfie = None
            try:
                self.lbl_selfie.configure(image=None, text="Sin selfie")
            except Exception:
                pass
            estado = ""
            if self._seleccionada is not None and self._selfie_cambio == "":
                estado = "La selfie se quitará al guardar"
            try:
                self.lbl_selfie_info.configure(text=estado)
            except Exception:
                pass
            return
        try:
            crudo = base64.b64decode(b64)
            from PIL import Image, ImageOps
            im = ImageOps.exif_transpose(Image.open(io.BytesIO(crudo))).convert("RGB")
            miniatura = im.copy()
            miniatura.thumbnail((150, 150))
            foto = ctk.CTkImage(light_image=miniatura, dark_image=miniatura, size=miniatura.size)
            self._imagen_selfie = foto
            self.lbl_selfie.configure(image=foto, text="")
            self.lbl_selfie_info.configure(
                text="Selfie actual" if self._selfie_cambio is None else "Selfie nueva (sin guardar)")
        except Exception:
            self._imagen_selfie = None
            try:
                self.lbl_selfie.configure(image=None, text="Selfie no disponible")
                self.lbl_selfie_info.configure(text="")
            except Exception:
                pass

    def _elegir_selfie(self):
        if self._seleccionada is None:
            messagebox.showinfo("Selfie", "Seleccione primero una marca.", parent=self)
            return
        ruta = seleccionar_archivo_dialogo(
            titulo="Seleccionar la selfie de la marca",
            tipos=[("Imágenes", "*.jpg *.jpeg *.png *.webp *.bmp")],
            parent=self,
        )
        if not ruta:
            return
        try:
            b64, _datos = procesar_selfie_archivo(ruta)
        except ValueError as e:
            messagebox.showwarning("Selfie", str(e), parent=self)
            return
        except Exception as e:
            messagebox.showerror("Selfie", "No se pudo leer la imagen:\n%s" % e, parent=self)
            return
        self._selfie_cambio = b64
        self._actualizar_vista_selfie()
        self._estado("Selfie seleccionada (sin guardar). Al guardar se reinicia la verificación facial.")

    def _quitar_selfie(self):
        if self._seleccionada is None:
            return
        if not messagebox.askyesno(
                "Quitar selfie",
                "¿Quitar la selfie de la marca #%s?\n\nSi guarda los cambios, la marca quedará como "
                "NO verificada facialmente." % self._seleccionada.get("id"),
                parent=self, icon="warning", default="no"):
            return
        self._selfie_cambio = ""
        self._actualizar_vista_selfie()
        self._estado("Selfie marcada para quitar (sin guardar).")

    # --------------------------------------------------------------- guardar
    def _descartar(self):
        if self._seleccionada is None:
            return
        if not self._hay_cambios_sin_guardar():
            self._estado("No hay cambios sin guardar.")
            return
        if not messagebox.askyesno("Descartar cambios",
                                   "¿Descartar los cambios no guardados de esta marca?", parent=self):
            return
        self._recargar(seleccionar_id=self._seleccionada.get("id"))
        self._estado("Cambios descartados.")

    def _guardar(self):
        if self._guardando or self._seleccionada is None:
            return
        if not core.puede_editar_marcas(self._rol):
            messagebox.showwarning("Permiso",
                                   "Solo un Administrador o Super Administrador puede editar marcas.",
                                   parent=self)
            return
        campos = {
            "fecha": self.ent_fecha.get(),
            "hora": self.ent_hora.get(),
            "placa": self.cmb_placa.get(),
            "actividad": self.cmb_actividad.get(),
            "latitud": self.ent_lat.get(),
            "longitud": self.ent_lon.get(),
            "precision_gps": self.ent_precision.get(),
            "ubicacion_id": self.ent_ubic_id.get(),
            "ubicacion_nombre": self.ent_ubic_nombre.get(),
            "distancia_metros": self.ent_distancia.get(),
            "radio_metros": self.ent_radio.get(),
            "selfie_cambiada": self._selfie_cambio is not None,
            "selfie_base64": self._selfie_cambio if isinstance(self._selfie_cambio, str) else "",
        }
        sin_gps = bool(
            self._seleccionada is not None
            and (self._seleccionada.get("latitud") is None
                 or self._seleccionada.get("longitud") is None))
        try:
            valores = validar_campos_marca(campos, permitir_sin_gps=sin_gps)
        except ValueError as e:
            messagebox.showwarning("Revisar datos", str(e), parent=self)
            return
        self._guardando = True
        try:
            try:
                self.btn_guardar.configure(state="disabled")
            except Exception:
                pass
            self._estado("Guardando…")
            self.update_idletasks()
            self._persistir(valores)
        finally:
            self._guardando = False
            try:
                self.btn_guardar.configure(
                    state="normal" if self._seleccionada is not None else "disabled")
            except Exception:
                pass

    def _persistir(self, valores):
        marca_id = int(self._seleccionada.get("id") or 0)
        if not marca_id:
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showerror("Sin conexión", "No se pudo conectar con Supabase.", parent=self)
            return
        actual = None
        cambios = {}
        detalle = ""
        try:
            actual = core.obtener_marca(conn, marca_id)
            if not actual:
                messagebox.showwarning(
                    "Asistencia GPS",
                    "La marca ya no existe; puede que otro usuario la haya borrado.",
                    parent=self)
                liberar_conexion(conn)
                conn = None
                self._recargar()
                self._estado("La marca ya no existe.", error=True)
                return
            cambios = cambios_respecto(actual, valores)
            if not cambios:
                messagebox.showinfo("Asistencia GPS", "No hay cambios que guardar.", parent=self)
                self._estado("Sin cambios.")
                return
            core.actualizar_marca(conn, marca_id, cambios)
            detalle = describir_cambios(actual, cambios)
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Asistencia GPS",
                                 "No se pudieron guardar los cambios:\n%s" % e, parent=self)
            self._estado("Error al guardar.", error=True)
            return
        finally:
            if conn is not None:
                liberar_conexion(conn)

        registrar_auditoria(
            self._usuario, "Asistencia GPS",
            "Editó la marca #%s del chofer %s (DNI %s) del %s: %s" % (
                marca_id, actual.get("nombre") or self._nombre, actual.get("dni") or self._dni,
                self._fecha_texto, detalle))

        movida = core.fecha_lima(valores["fecha_hora"]) != self._dia
        if callable(self._al_guardar):
            try:
                self._al_guardar()
            except Exception:
                pass
        self._recargar(seleccionar_id=marca_id)
        aviso = "Cambios guardados.\n\n%s" % detalle
        if movida:
            aviso += ("\n\nLa marca ahora pertenece al %s y ya no aparece en este día."
                      % valores["fecha_hora"].strftime("%d/%m/%Y"))
        messagebox.showinfo("Asistencia GPS", aviso, parent=self)
        self._estado("Cambios guardados.")

    def _cerrar(self):
        if self._cerrando:
            return
        if self._hay_cambios_sin_guardar():
            if not messagebox.askyesno("Cerrar editor",
                                       "Hay cambios sin guardar.\n¿Cerrar de todos modos?",
                                       parent=self, default="no"):
                return
        self._cerrando = True
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass


def abrir_editor_marcas_dia(padre, resumen, usuario="Sistema", rol="", al_guardar=None):
    """Abre el editor modal. Devuelve la ventana o None si no hay permiso."""
    if not core.puede_editar_marcas(rol):
        messagebox.showwarning(
            "Permiso",
            "Solo un Administrador o Super Administrador puede editar marcas.",
            parent=padre)
        return None
    return EditorMarcaDia(padre, resumen, usuario=usuario, rol=rol, al_guardar=al_guardar)
