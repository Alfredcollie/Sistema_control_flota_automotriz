# -*- coding: utf-8 -*-
"""Registro manual de una marca de Asistencia GPS (contingencia).

Botón del módulo «Asistencia GPS» de Flota, solo para Administrador y Super
Administrador. Permite registrar una llegada o salida de cualquier chofer
cuando no se pudo marcar desde la app.

Reglas:
  * La fecha y hora son editables (por defecto, la hora actual de Perú); no se
    permiten fechas futuras.
  * La placa, la actividad, el lugar, la selfie y la foto del tablero son
    opcionales. Las fotos se adjuntan desde archivo y no se verifican.
  * La marca no lleva GPS (latitud y longitud quedan nulas), no tiene
    verificación facial y no bloquea a la app por foto pendiente.
  * El reporte sigue la regla de siempre: primera marca = llegada; última
    marca = salida (solo si hay dos o más).
"""
from __future__ import annotations

import base64
import io
import unicodedata
from datetime import date, datetime, timedelta

import customtkinter as ctk
from tkinter import messagebox

from conexion import conectar_db, liberar_conexion, registrar_auditoria
from dialogos_seguros import seleccionar_archivo_dialogo
import asistencia_gps_core as core


SIN_ACTIVIDAD = "(sin actividad)"
SIN_SELECCION = "— Seleccione un chofer —"
TIPOS = ("Llegada", "Salida")
ROLES_PREVIA = {
    "unica": "llegada (única marca del día, sin salida)",
    "llegada": "llegada (primera marca del día)",
    "salida": "salida (última marca del día)",
    "intermedia": "marca intermedia",
}


# ---------------------------------------------------------------------------
# Validación y previsualización (sin interfaz, para poder probar)
# ---------------------------------------------------------------------------
def _sin_acentos(texto):
    normal = unicodedata.normalize("NFKD", str(texto or ""))
    return "".join(c for c in normal if not unicodedata.combining(c))


def _parsear_fecha(texto):
    texto = str(texto or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except Exception:
            continue
    raise ValueError("La fecha debe escribirse como dd/mm/aaaa (ejemplo: 02/01/2027).")


def _parsear_hora(texto):
    texto = str(texto or "").strip()
    for formato in ("%H:%M:%S", "%H:%M"):
        try:
            return datetime.strptime(texto, formato).time()
        except Exception:
            continue
    raise ValueError("La hora debe escribirse como HH:MM o HH:MM:SS (ejemplo: 08:15:00).")


def _normalizar_actividad(valor):
    texto = str(valor or "").strip()
    if texto in ("", SIN_ACTIVIDAD):
        return ""
    normal = _sin_acentos(texto.lower())
    if normal == "despacho":
        return "Despacho"
    if normal == "produccion":
        return "Producción"
    raise ValueError("La actividad debe ser Despacho, Producción o (sin actividad).")


def validar_campos_contingencia(campos, ahora=None):
    """Valida el formulario del registro manual y devuelve los datos listos.

    Claves de `campos`: fecha, hora, tipo, placa, actividad, lugar,
    selfie_base64, foto_tablero_base64.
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

    tipo_txt = _sin_acentos(str(campos.get("tipo") or "").strip().lower())
    if tipo_txt == "llegada":
        tipo = "Llegada"
    elif tipo_txt == "salida":
        tipo = "Salida"
    else:
        raise ValueError("Elige el tipo de marca: Llegada o Salida.")

    placa = str(campos.get("placa") or "").strip().upper()
    if len(placa) > 30:
        raise ValueError("La placa no puede superar 30 caracteres.")
    actividad = _normalizar_actividad(campos.get("actividad"))
    lugar = str(campos.get("lugar") or "").strip()
    if len(lugar) > 150:
        raise ValueError("El lugar no puede superar 150 caracteres.")
    selfie = str(campos.get("selfie_base64") or "").strip() or None
    tablero = str(campos.get("foto_tablero_base64") or "").strip() or None
    return {
        "fecha_hora": fecha_hora,
        "tipo": tipo,
        "placa": placa or None,
        "actividad": actividad or None,
        "ubicacion_nombre": lugar or None,
        "selfie_base64": selfie,
        "foto_tablero_base64": tablero,
    }


def _hora_texto(valor):
    return core.hora_texto(valor) or "—"


def texto_previsualizacion(preview, tipo):
    """Devuelve (texto, aviso) para explicar cómo quedará la marca nueva."""
    rol = str((preview or {}).get("rol") or "")
    base = {
        "unica": "Con esa fecha y hora, será la única marca del día: el reporte la mostrará como LLEGADA (sin salida).",
        "llegada": "Con esa fecha y hora, quedará como LLEGADA (primera marca del día).",
        "salida": "Con esa fecha y hora, quedará como SALIDA (última marca del día).",
        "intermedia": "Con esa fecha y hora, quedará como marca INTERMEDIA: la llegada y la salida del día no cambian.",
    }.get(rol, "Se guardará una marca nueva en la jornada.")
    lineas = [base]
    aviso = False
    if rol in ("unica", "llegada", "salida"):
        la, ld = preview.get("llegada_antes"), preview.get("llegada_despues")
        if la is None and ld is not None:
            lineas.append("La llegada del día será %s." % _hora_texto(ld))
        elif la is not None and ld is not None and _hora_texto(la) != _hora_texto(ld):
            lineas.append("La llegada del día cambiará de %s a %s." % (
                _hora_texto(la), _hora_texto(ld)))
        elif la is not None and ld is None:
            lineas.append("El día quedará sin llegada.")
        sa, sd = preview.get("salida_antes"), preview.get("salida_despues")
        if sa is None and sd is not None:
            lineas.append("La salida del día será %s." % _hora_texto(sd))
        elif sa is not None and sd is not None and _hora_texto(sa) != _hora_texto(sd):
            lineas.append("La salida del día cambiará de %s a %s." % (
                _hora_texto(sa), _hora_texto(sd)))
        elif sa is not None and sd is None:
            lineas.append("El día quedará sin salida.")
    esperado = preview.get("tipo_esperado")
    if rol == "intermedia":
        aviso = True
        lineas.append("⚠ La llegada y la salida actuales se mantienen; esta marca será intermedia.")
    elif esperado and str(tipo or "").strip() != esperado:
        aviso = True
        corto = "LLEGADA" if esperado == "Llegada" else "SALIDA"
        lineas.append("⚠ Elegiste %s, pero con esa hora la marca quedará como %s." % (
            str(tipo or "").strip() or "(sin tipo)", corto))
    return "\n".join(lineas), aviso


def procesar_imagen_archivo(ruta, max_lado, calidad):
    """Convierte un archivo de imagen en JPEG base64 (no guarda la foto aún)."""
    try:
        from PIL import Image, ImageOps
        with open(ruta, "rb") as fh:
            datos = fh.read()
        imagen = Image.open(io.BytesIO(datos))
        imagen.verify()
        imagen = Image.open(io.BytesIO(datos))
        imagen = ImageOps.exif_transpose(imagen).convert("RGB")
        imagen.thumbnail((int(max_lado), int(max_lado)))
        salida = io.BytesIO()
        imagen.save(salida, format="JPEG", quality=int(calidad), optimize=True)
        datos = salida.getvalue()
    except Exception:
        raise ValueError("El archivo elegido no es una imagen válida.")
    if not datos:
        raise ValueError("La imagen está vacía.")
    return base64.b64encode(datos).decode("ascii"), datos


# ---------------------------------------------------------------------------
# Ventana
# ---------------------------------------------------------------------------
class RegistroContingencia(ctk.CTkToplevel):
    """Ventana modal para registrar una marca manual (contingencia)."""

    def __init__(self, padre, usuario="Sistema", rol="", al_guardar=None, dni_inicial=""):
        super().__init__(padre)
        self._usuario = usuario
        self._rol = str(rol or "").strip()
        self._al_guardar = al_guardar
        self._dni_inicial = str(dni_inicial or "").strip()
        self._guardando = False
        self._cerrando = False
        self._aviso_job = None
        self._choferes = []          # [(etiqueta, dni, nombre)]
        self._mapa_chofer = {}       # etiqueta -> (dni, nombre)
        self._placas = []
        self._lugares = []
        self._error_catalogo = ""
        self._selfie_b64 = None
        self._tablero_b64 = None
        self._selfie_img = None
        self._tablero_img = None
        self.title("Registrar llegada/salida por contingencia")
        self.minsize(840, 600)
        try:
            self.transient(padre)
            self.grab_set()
            self.after(120, self.focus_force)
        except Exception:
            pass
        self.protocol("WM_DELETE_WINDOW", self._cerrar)
        self._cargar_catalogos()
        self._construir()
        self._posicionar(padre)
        if self._dni_inicial:
            self._preseleccionar_chofer(self._dni_inicial)
        self.after(80, self._actualizar_aviso)

    # ------------------------------------------------------------------ datos
    def _cargar_catalogos(self):
        conn = conectar_db(silencioso=True)
        if not conn:
            self._error_catalogo = "No se pudo conectar con Supabase."
            return
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT BTRIM(dni), COALESCE(nombres, ''), COALESCE(estado, '') "
                    "FROM choferes WHERE BTRIM(COALESCE(dni, '')) <> '' "
                    "ORDER BY CASE WHEN LOWER(BTRIM(COALESCE(estado, ''))) = 'activo' "
                    "              THEN 0 ELSE 1 END, COALESCE(nombres, ''), BTRIM(dni)"
                )
                filas = cur.fetchall()
                cur.execute(
                    "SELECT DISTINCT BTRIM(placa) FROM flota_vehiculos "
                    "WHERE BTRIM(COALESCE(placa, '')) <> '' "
                    "  AND LOWER(BTRIM(COALESCE(estado, ''))) = 'operativo' "
                    "ORDER BY 1"
                )
                placas = cur.fetchall()
                cur.execute(
                    "SELECT COALESCE(nombre, '') FROM configuracion_geocerca "
                    "WHERE BTRIM(COALESCE(nombre, '')) <> '' ORDER BY 1"
                )
                lugares = cur.fetchall()
        except Exception as e:
            self._error_catalogo = "No se pudieron leer los choferes/unidades: %s" % e
            return
        finally:
            liberar_conexion(conn)
        for r in filas:
            dni = str(r[0] or "").strip()
            nombre = str(r[1] or "").strip() or dni
            estado = str(r[2] or "").strip() or "—"
            etiqueta = "%s · DNI %s · %s" % (nombre, dni, estado)
            self._choferes.append((etiqueta, dni, nombre))
            self._mapa_chofer[etiqueta] = (dni, nombre)
        self._placas = [str(r[0]).strip() for r in placas if str(r[0] or "").strip()]
        self._lugares = [str(r[0]).strip() for r in lugares if str(r[0] or "").strip()]

    def _preseleccionar_chofer(self, dni):
        for etiqueta, dni_c, _nombre in self._choferes:
            if dni_c == dni:
                try:
                    self.cmb_chofer.set(etiqueta)
                except Exception:
                    pass
                return

    # ------------------------------------------------------------------ UI
    def _construir(self):
        cab = ctk.CTkFrame(self, fg_color="#b9770e", corner_radius=0)
        cab.pack(fill="x")
        ctk.CTkButton(cab, text="✖ Cerrar", width=85, height=28,
                      fg_color="#5d4037", hover_color="#3e2723",
                      command=self._cerrar).pack(side="right", padx=10, pady=10)
        textos = ctk.CTkFrame(cab, fg_color="transparent")
        textos.pack(side="left", fill="x", expand=True)
        ctk.CTkLabel(textos, text="🛠️ Registrar marca por contingencia",
                     font=("Arial", 17, "bold"), text_color="white").pack(
            anchor="w", padx=15, pady=(10, 0))
        ctk.CTkLabel(textos,
                     text="Registro manual desde Flota · Solo Administrador y Super Administrador · "
                          "Fotos opcionales",
                     font=("Arial", 11), text_color="#fdebd0").pack(
            anchor="w", padx=15, pady=(0, 10))

        pie = ctk.CTkFrame(self, fg_color="transparent")
        pie.pack(side="bottom", fill="x", padx=12, pady=(0, 10))
        self.lbl_estado = ctk.CTkLabel(pie, text="", font=("Arial", 10),
                                       text_color="#5d6d7e", anchor="w", justify="left")
        self.lbl_estado.pack(side="left", padx=(0, 8))
        self.btn_guardar = ctk.CTkButton(pie, text="💾 Guardar marca", width=170, height=34,
                                         font=("Arial", 11, "bold"), fg_color="#27ae60",
                                         hover_color="#1e8449", command=self._guardar)
        self.btn_guardar.pack(side="right")

        self.form = ctk.CTkScrollableFrame(self, fg_color="#ffffff", border_width=1,
                                           border_color="#d5dfe9", corner_radius=8)
        self.form.pack(fill="both", expand=True, padx=12, pady=10)

        ctk.CTkLabel(
            self.form,
            text="Registra una llegada o salida que no se pudo marcar desde la app. "
                 "La marca no lleva GPS ni verificación facial; las fotos son opcionales. "
                 "Solo el chofer, el tipo y la fecha/hora son obligatorios.",
            font=("Arial", 10), text_color="#7e5109", justify="left",
            wraplength=790).pack(anchor="w", padx=10, pady=(8, 6))

        # --- Chofer, tipo, fecha y hora
        self._seccion("🧑‍✈️ Chofer y momento de la marca")
        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Chofer", width=130, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        etiquetas = [SIN_SELECCION] + [c[0] for c in self._choferes]
        self.cmb_chofer = ctk.CTkComboBox(
            fila, values=etiquetas, width=540, state="readonly",
            command=lambda _v: self._programar_aviso())
        self.cmb_chofer.pack(side="left")
        self.cmb_chofer.set(SIN_SELECCION)

        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Tipo", width=130, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.cmb_tipo = ctk.CTkComboBox(
            fila, values=list(TIPOS), width=150, state="readonly",
            command=lambda _v: self._programar_aviso())
        self.cmb_tipo.pack(side="left")
        self.cmb_tipo.set("Llegada")
        ctk.CTkLabel(fila, text="Fecha", width=70, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(20, 0))
        ahora = datetime.now(core.TZ_LIMA)
        self.ent_fecha = ctk.CTkEntry(fila, width=115, placeholder_text="dd/mm/aaaa")
        self.ent_fecha.pack(side="left")
        self.ent_fecha.insert(0, ahora.strftime("%d/%m/%Y"))
        ctk.CTkLabel(fila, text="Hora", width=50, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(12, 0))
        self.ent_hora = ctk.CTkEntry(fila, width=105, placeholder_text="HH:MM:SS")
        self.ent_hora.pack(side="left")
        self.ent_hora.insert(0, ahora.strftime("%H:%M:%S"))
        for widget in (self.ent_fecha, self.ent_hora):
            widget.bind("<KeyRelease>", self._programar_aviso)
            widget.bind("<FocusOut>", self._programar_aviso)

        self.lbl_aviso = ctk.CTkLabel(
            self.form, text="", font=("Arial", 10, "bold"), text_color="#1f538d",
            anchor="w", justify="left", wraplength=790)
        self.lbl_aviso.pack(fill="x", padx=10, pady=(2, 6))

        # --- Placa, actividad y lugar (opcionales)
        self._seccion("🚚 Unidad, actividad y lugar (opcionales)")
        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Placa", width=130, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.cmb_placa = ctk.CTkComboBox(fila, values=[""] + self._placas, width=200)
        self.cmb_placa.pack(side="left")
        self.cmb_placa.set("")
        ctk.CTkLabel(fila, text="Actividad", width=90, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(20, 0))
        self.cmb_actividad = ctk.CTkComboBox(
            fila, values=[SIN_ACTIVIDAD, "Despacho", "Producción"],
            width=160, state="readonly")
        self.cmb_actividad.pack(side="left")
        self.cmb_actividad.set(SIN_ACTIVIDAD)

        fila = ctk.CTkFrame(self.form, fg_color="transparent")
        fila.pack(fill="x", padx=10, pady=(0, 4))
        ctk.CTkLabel(fila, text="Lugar", width=130, anchor="w",
                     font=("Arial", 10, "bold")).pack(side="left")
        self.cmb_lugar = ctk.CTkComboBox(fila, values=[""] + self._lugares, width=420)
        self.cmb_lugar.pack(side="left")
        self.cmb_lugar.set("")
        ctk.CTkLabel(
            self.form,
            text="Se ofrecen las placas de las unidades operativas y los lugares configurados; "
                 "también puede escribir otro. Si quedan vacíos, la placa y/o el lugar del "
                 "reporte quedan pendientes.",
            font=("Arial", 9), text_color="#7f8c8d", justify="left",
            wraplength=790).pack(anchor="w", padx=10, pady=(0, 6))

        # --- Fotos opcionales
        self._seccion("📷 Fotos (opcionales)")
        f_fotos = ctk.CTkFrame(self.form, fg_color="transparent")
        f_fotos.pack(fill="x", padx=10, pady=(0, 6))

        bloque_s = ctk.CTkFrame(f_fotos, fg_color="#f8f9fa", corner_radius=8,
                                border_width=1, border_color="#e0e0e0")
        bloque_s.pack(side="left", fill="y", padx=(0, 10))
        ctk.CTkLabel(bloque_s, text="Selfie (opcional)", font=("Arial", 11, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=10, pady=(8, 4))
        self.lbl_selfie = ctk.CTkLabel(bloque_s, text="Sin selfie", width=150, height=150,
                                       fg_color="#eef3f8", corner_radius=8,
                                       font=("Arial", 10), text_color="#5d6d7e")
        self.lbl_selfie.pack(padx=10)
        self.lbl_selfie_info = ctk.CTkLabel(bloque_s, text="", font=("Arial", 9),
                                            text_color="#5d6d7e")
        self.lbl_selfie_info.pack(anchor="w", padx=10, pady=(4, 0))
        f_btn_s = ctk.CTkFrame(bloque_s, fg_color="transparent")
        f_btn_s.pack(padx=10, pady=(2, 8))
        ctk.CTkButton(f_btn_s, text="📷 Elegir selfie…", width=140, height=28,
                      fg_color="#2980b9", hover_color="#1f6392",
                      command=self._elegir_selfie).pack(side="left")
        ctk.CTkButton(f_btn_s, text="Quitar", width=60, height=28,
                      fg_color="#c0392b", hover_color="#922b21",
                      command=self._quitar_selfie).pack(side="left", padx=(6, 0))

        bloque_t = ctk.CTkFrame(f_fotos, fg_color="#f8f9fa", corner_radius=8,
                                border_width=1, border_color="#e0e0e0")
        bloque_t.pack(side="left", fill="y")
        ctk.CTkLabel(bloque_t, text="Foto del tablero (opcional)", font=("Arial", 11, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=10, pady=(8, 4))
        self.lbl_tablero = ctk.CTkLabel(bloque_t, text="Sin foto", width=200, height=150,
                                        fg_color="#eef3f8", corner_radius=8,
                                        font=("Arial", 10), text_color="#5d6d7e")
        self.lbl_tablero.pack(padx=10)
        self.lbl_tablero_info = ctk.CTkLabel(bloque_t, text="", font=("Arial", 9),
                                             text_color="#5d6d7e")
        self.lbl_tablero_info.pack(anchor="w", padx=10, pady=(4, 0))
        f_btn_t = ctk.CTkFrame(bloque_t, fg_color="transparent")
        f_btn_t.pack(padx=10, pady=(2, 8))
        ctk.CTkButton(f_btn_t, text="🖼️ Elegir foto…", width=140, height=28,
                      fg_color="#2980b9", hover_color="#1f6392",
                      command=self._elegir_tablero).pack(side="left")
        ctk.CTkButton(f_btn_t, text="Quitar", width=60, height=28,
                      fg_color="#c0392b", hover_color="#922b21",
                      command=self._quitar_tablero).pack(side="left", padx=(6, 0))

        ctk.CTkLabel(
            self.form,
            text="Las fotos se adjuntan desde archivo y no son obligatorias. No habrá verificación "
                 "facial y la marca no bloqueará a la app por foto pendiente. La foto del tablero "
                 "se guarda como evidencia (JPEG hasta 1600 px); la selfie hasta 480 px.",
            font=("Arial", 9), text_color="#7f8c8d", justify="left",
            wraplength=790).pack(anchor="w", padx=10, pady=(0, 12))

        if self._error_catalogo:
            self._estado(self._error_catalogo, error=True)

    def _seccion(self, titulo):
        ctk.CTkLabel(self.form, text=titulo, font=("Arial", 12, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=10, pady=(10, 2))
        ctk.CTkLabel(self.form, text="─" * 110, font=("Arial", 6),
                     text_color="#d5dfe9").pack(anchor="w", padx=10, pady=(0, 4))

    def _posicionar(self, padre):
        """Tamaño y posición visibles incluso en pantallas de 1366x768."""
        ancho, alto = 880, 660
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

    # ------------------------------------------------------------- utilidades
    def _estado(self, texto, error=False):
        try:
            self.lbl_estado.configure(text=texto, text_color="#c0392b" if error else "#5d6d7e")
        except Exception:
            pass

    def _chofer_seleccionado(self):
        etiqueta = self.cmb_chofer.get() if hasattr(self, "cmb_chofer") else ""
        return self._mapa_chofer.get(etiqueta)

    def _programar_aviso(self, *_args):
        try:
            if self._aviso_job is not None:
                self.after_cancel(self._aviso_job)
                self._aviso_job = None
        except Exception:
            pass
        try:
            self._aviso_job = self.after(250, self._actualizar_aviso)
        except Exception:
            pass

    def _mostrar_aviso(self, texto, aviso=False):
        try:
            self.lbl_aviso.configure(
                text=texto, text_color="#b9770e" if aviso else "#1f538d")
        except Exception:
            pass

    def _actualizar_aviso(self):
        self._aviso_job = None
        try:
            if not self.winfo_exists():
                return
        except Exception:
            return
        chofer = self._chofer_seleccionado()
        if not chofer:
            self._mostrar_aviso(
                "Selecciona un chofer, la fecha y la hora para ver cómo quedará la marca.")
            return
        try:
            fecha = _parsear_fecha(self.ent_fecha.get())
            hora = _parsear_hora(self.ent_hora.get())
        except ValueError as e:
            self._mostrar_aviso(str(e), True)
            return
        fecha_hora = datetime.combine(fecha, hora, tzinfo=core.TZ_LIMA)
        ahora = datetime.now(core.TZ_LIMA)
        if fecha_hora > ahora + timedelta(minutes=2):
            self._mostrar_aviso("La fecha y hora de la marca no puede ser futura.", True)
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            self._mostrar_aviso("No se pudo conectar con Supabase para revisar las marcas del día.", True)
            return
        try:
            horarios = core.listar_horarios_dia(conn, chofer[0], fecha)
        except Exception as e:
            self._mostrar_aviso("No se pudieron leer las marcas del día: %s" % e, True)
            return
        finally:
            liberar_conexion(conn)
        preview = core.previsualizar_marca_del_dia(horarios, fecha_hora)
        texto, aviso = texto_previsualizacion(preview, self.cmb_tipo.get())
        self._mostrar_aviso(texto, aviso)

    # ---------------------------------------------------------------- fotos
    def _actualizar_vista(self, b64, label, info, tamano, es_selfie):
        if not b64:
            if es_selfie:
                self._selfie_img = None
            else:
                self._tablero_img = None
            try:
                label.configure(image=None, text="Sin selfie" if es_selfie else "Sin foto")
                info.configure(text="")
            except Exception:
                pass
            return
        try:
            from PIL import Image, ImageOps
            crudo = base64.b64decode(b64)
            im = ImageOps.exif_transpose(Image.open(io.BytesIO(crudo))).convert("RGB")
            miniatura = im.copy()
            miniatura.thumbnail((tamano, tamano))
            foto = ctk.CTkImage(light_image=miniatura, dark_image=miniatura, size=miniatura.size)
            if es_selfie:
                self._selfie_img = foto
            else:
                self._tablero_img = foto
            label.configure(image=foto, text="")
            info.configure(text="Selfie seleccionada (sin verificar)" if es_selfie
                           else "Foto del tablero seleccionada")
        except Exception:
            if es_selfie:
                self._selfie_img = None
            else:
                self._tablero_img = None
            try:
                label.configure(image=None, text="Imagen no disponible")
                info.configure(text="")
            except Exception:
                pass

    def _procesar_selfie(self, ruta):
        b64, _datos = procesar_imagen_archivo(ruta, 480, 82)
        self._selfie_b64 = b64
        self._actualizar_vista(self._selfie_b64, self.lbl_selfie, self.lbl_selfie_info, 150, True)
        self._estado("Selfie seleccionada (opcional, sin verificación facial).")

    def _procesar_tablero(self, ruta):
        b64, _datos = procesar_imagen_archivo(ruta, 1600, 80)
        self._tablero_b64 = b64
        self._actualizar_vista(self._tablero_b64, self.lbl_tablero, self.lbl_tablero_info, 200, False)
        self._estado("Foto del tablero seleccionada (opcional).")

    def _elegir_selfie(self):
        ruta = seleccionar_archivo_dialogo(
            titulo="Seleccionar selfie (opcional)",
            tipos=[("Imágenes", "*.jpg *.jpeg *.png *.webp *.bmp")],
            parent=self)
        if not ruta:
            return
        try:
            self._procesar_selfie(ruta)
        except ValueError as e:
            messagebox.showwarning("Selfie", str(e), parent=self)
        except Exception as e:
            messagebox.showerror("Selfie", "No se pudo leer la imagen:\n%s" % e, parent=self)

    def _elegir_tablero(self):
        ruta = seleccionar_archivo_dialogo(
            titulo="Seleccionar foto del tablero (opcional)",
            tipos=[("Imágenes", "*.jpg *.jpeg *.png *.webp *.bmp")],
            parent=self)
        if not ruta:
            return
        try:
            self._procesar_tablero(ruta)
        except ValueError as e:
            messagebox.showwarning("Foto del tablero", str(e), parent=self)
        except Exception as e:
            messagebox.showerror("Foto del tablero", "No se pudo leer la imagen:\n%s" % e, parent=self)

    def _quitar_selfie(self):
        self._selfie_b64 = None
        self._actualizar_vista(None, self.lbl_selfie, self.lbl_selfie_info, 150, True)
        self._estado("Selfie quitada.")

    def _quitar_tablero(self):
        self._tablero_b64 = None
        self._actualizar_vista(None, self.lbl_tablero, self.lbl_tablero_info, 200, False)
        self._estado("Foto del tablero quitada.")

    # ---------------------------------------------------------------- guardar
    def _guardar(self):
        if self._guardando:
            return
        if not core.puede_editar_marcas(self._rol):
            messagebox.showwarning(
                "Permiso",
                "Solo un Administrador o Super Administrador puede registrar marcas por contingencia.",
                parent=self)
            return
        chofer = self._chofer_seleccionado()
        if not chofer:
            messagebox.showwarning("Falta el chofer", "Selecciona un chofer para la marca.", parent=self)
            return
        campos = {
            "fecha": self.ent_fecha.get(),
            "hora": self.ent_hora.get(),
            "tipo": self.cmb_tipo.get(),
            "placa": self.cmb_placa.get(),
            "actividad": self.cmb_actividad.get(),
            "lugar": self.cmb_lugar.get(),
            "selfie_base64": self._selfie_b64 or "",
            "foto_tablero_base64": self._tablero_b64 or "",
        }
        try:
            valores = validar_campos_contingencia(campos)
        except ValueError as e:
            messagebox.showwarning("Revisar datos", str(e), parent=self)
            return
        dni, nombre = chofer
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showerror("Sin conexión", "No se pudo conectar con Supabase.", parent=self)
            return
        preview = None
        try:
            horarios = core.listar_horarios_dia(conn, dni, valores["fecha_hora"].date())
            preview = core.previsualizar_marca_del_dia(horarios, valores["fecha_hora"])
            _texto, aviso = texto_previsualizacion(preview, valores["tipo"])
            if aviso:
                confirmar = messagebox.askyesno(
                    "Confirmar marca",
                    "%s\n\n¿Guardar esta marca de todos modos?" % _texto,
                    parent=self, icon="warning", default="no")
                if not confirmar:
                    return
            self._guardando = True
            try:
                self.btn_guardar.configure(state="disabled")
            except Exception:
                pass
            self._estado("Guardando marca…")
            self.update_idletasks()
            nuevo_id = core.crear_marca_contingencia(
                conn,
                dni=dni,
                chofer_nombre=nombre,
                fecha_hora=valores["fecha_hora"],
                placa=valores["placa"],
                actividad=valores["actividad"],
                ubicacion_nombre=valores["ubicacion_nombre"],
                selfie_base64=valores["selfie_base64"],
                foto_tablero_base64=valores["foto_tablero_base64"],
            )
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror(
                "Asistencia GPS",
                "No se pudo guardar la marca por contingencia:\n%s" % e,
                parent=self)
            self._estado("Error al guardar.", error=True)
            return
        finally:
            liberar_conexion(conn)
            self._guardando = False
            try:
                self.btn_guardar.configure(state="normal")
            except Exception:
                pass

        rol = (preview or {}).get("rol") or ""
        rol_txt = ROLES_PREVIA.get(rol, "marca registrada")
        fecha_txt = valores["fecha_hora"].strftime("%d/%m/%Y")
        hora_txt = valores["fecha_hora"].strftime("%H:%M:%S")
        detalle = (
            "Registró marca por contingencia: %s de %s (DNI %s) el %s a las %s. "
            "Marca #%s; quedó como %s. Placa: %s; actividad: %s; selfie: %s; foto tablero: %s."
        ) % (
            valores["tipo"], nombre, dni, fecha_txt, hora_txt, nuevo_id, rol_txt,
            valores["placa"] or "—", valores["actividad"] or "—",
            "sí" if valores["selfie_base64"] else "no",
            "sí" if valores["foto_tablero_base64"] else "no")
        registrar_auditoria(self._usuario, "Asistencia GPS", detalle)

        if callable(self._al_guardar):
            try:
                self._al_guardar()
            except Exception:
                pass
        messagebox.showinfo(
            "Asistencia GPS",
            "Marca registrada por contingencia.\n\n"
            "%s (DNI %s)\n%s · %s\nQuedó como %s.\n"
            "Placa: %s · Actividad: %s\nSelfie: %s · Foto del tablero: %s"
            % (
                nombre, dni, fecha_txt, hora_txt, rol_txt,
                valores["placa"] or "—", valores["actividad"] or "—",
                "sí" if valores["selfie_base64"] else "no",
                "sí" if valores["foto_tablero_base64"] else "no",
            ),
            parent=self)
        self._cerrar()

    def _cerrar(self):
        if self._cerrando:
            return
        self._cerrando = True
        try:
            if self._aviso_job is not None:
                self.after_cancel(self._aviso_job)
        except Exception:
            pass
        try:
            self.grab_release()
        except Exception:
            pass
        try:
            self.destroy()
        except Exception:
            pass


def abrir_registro_contingencia(padre, usuario="Sistema", rol="", al_guardar=None, dni_inicial=""):
    """Abre la ventanita. Devuelve la ventana o None si no hay permiso."""
    if not core.puede_editar_marcas(rol):
        messagebox.showwarning(
            "Permiso",
            "Solo un Administrador o Super Administrador puede registrar marcas por contingencia.",
            parent=padre)
        return None
    return RegistroContingencia(
        padre, usuario=usuario, rol=rol, al_guardar=al_guardar, dni_inicial=dni_inicial)
