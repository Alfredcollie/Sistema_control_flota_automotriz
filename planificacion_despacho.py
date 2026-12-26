# -*- coding: utf-8 -*-
"""PLANIFICACIÓN DE DESPACHO — módulo de escritorio (fase de importación).

Fase 1:
- Carga de REPORTE PEDIDOS.xlsx.
- Agrupación de filas por Nro Pedido.
- Vista previa con validaciones y corrección de cabecera/productos.
- Detección de pedidos ya importados y de cambios.
- Persistencia en Supabase en tablas propias, sin tocar flota/clientes/usuarios
  existentes ni asignaciones ya guardadas.
"""
from __future__ import annotations

import base64
import copy
import io
import json
import os
import sys
import tkinter as tk
import unicodedata
from datetime import datetime, timedelta, timezone
from tkinter import ttk, messagebox, simpledialog

import customtkinter as ctk
from PIL import Image, ImageOps

try:
    from zoneinfo import ZoneInfo
except Exception:
    ZoneInfo = None

from conexion import registrar_auditoria
from dialogos_seguros import seleccionar_archivo_dialogo
from tareas_seguras import ejecutar_en_hilo
import despacho_excel as excel
import despacho_db as db
import despacho_maps as google_maps
import despacho_rutas as rutas
import despacho_autoasignacion as autoasig
import despacho_geoia as geoia
import despacho_recorrido_maps as recorrido_maps
import despacho_quitar_pedido as quitar_pedido
import despacho_recalcular_ruta as recalcular_ruta


def _texto(valor):
    return excel.texto(valor)


def _fecha_visible(valor):
    if not valor:
        return ""
    try:
        if isinstance(valor, datetime):
            return valor.strftime("%d/%m/%Y")
        if hasattr(valor, "strftime"):
            return valor.strftime("%d/%m/%Y")
        return excel.fecha_visible(valor)
    except Exception:
        return str(valor)


def _hora_visible(valor):
    if not valor:
        return ""
    try:
        if isinstance(valor, datetime):
            return valor.strftime("%H:%M")
        if hasattr(valor, "strftime"):
            return valor.strftime("%H:%M")
        return excel.hora_visible(valor)
    except Exception:
        return str(valor)


def _normalizar_texto_busqueda(valor):
    texto = unicodedata.normalize("NFKD", str(valor or ""))
    texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
    return " ".join(texto.casefold().split())


def _direccion_completada_pedido(pedido):
    pedido = pedido or {}
    ub = pedido.get("ubicacion") or {}
    return str(
        pedido.get("direccion_completada")
        or ub.get("direccion_completada") or "").strip()


def _direccion_visible_pedido(pedido):
    return (_direccion_completada_pedido(pedido)
            or str((pedido or {}).get("direccion") or "").strip())


def _direccion_es_complementada(pedido):
    original = str((pedido or {}).get("direccion") or "").strip()
    completada = _direccion_completada_pedido(pedido)
    return bool(
        original and completada
        and google_maps.normalizar_texto(original)
        != google_maps.normalizar_texto(completada))


FILTROS_ENTREGA_PRINCIPAL = (
    "Todos", "Entregados", "Por entregar", "Asignados sin entregar",
)
FILTROS_UBICACION_PRINCIPAL = (
    "Todas", "Por revisar", "Sin resultado / pendiente",
    "Aproximada", "Validada",
)
FILTROS_ASIGNACION_PRINCIPAL = (
    "Todas", "Con móvil asignado", "Sin móvil asignado",
)


def _fecha_hora_lima(valor):
    """Muestra una marca de tiempo de Supabase en hora de Lima."""
    if not valor:
        return ""
    try:
        if isinstance(valor, str):
            valor = datetime.fromisoformat(valor.replace("Z", "+00:00"))
        if isinstance(valor, datetime):
            if valor.tzinfo is not None:
                if ZoneInfo is not None:
                    try:
                        valor = valor.astimezone(ZoneInfo("America/Lima"))
                    except Exception:
                        # Lima no tiene horario de verano: el respaldo fijo es
                        # correcto si el equipo no trae la base tzdata.
                        valor = valor.astimezone(timezone(timedelta(hours=-5)))
                else:
                    valor = valor.astimezone(timezone(timedelta(hours=-5)))
            return valor.strftime("%d/%m/%Y %H:%M")
    except Exception:
        pass
    return str(valor)


def _contacto(pedido):
    nombre = _texto(pedido.get("contacto_nombre"))
    telefono = _texto(pedido.get("contacto_telefono"))
    if nombre and telefono:
        return nombre + " / " + telefono
    return nombre or telefono


class PlanificacionDespachoApp:
    """Ventana del módulo. Se construye dentro del marco que entrega el menú."""

    def winfo_toplevel(self):
        try:
            return self.parent_frame.winfo_toplevel()
        except Exception:
            return None

    def __init__(self, parent_frame, usuario_activo="No autenticado"):
        self.parent_frame = parent_frame
        self.usuario_activo = usuario_activo
        self._analisis_preview = None
        self._preview_win = None
        self._preview_tree = None
        self._preview_metricas = {}
        self._preview_indice = {}
        self._var_actualizar = None
        self._btn_confirmar = None
        self._btn_cancelar_preview = None
        self._btn_productos_preview = None
        self._btn_editar_preview = None
        self._chk_actualizar = None
        self._preview_marco = None
        self._progreso_import_frame = None
        self._progreso_import_lbl = None
        self._progreso_import_bar = None
        self._importando = False
        self._geocodificando = False
        self._calculando_ruta = False
        self._distancias_principales = {}
        self._calculando_distancias = False
        self._orden_principal_columna = None
        self._orden_principal_desc = False
        self._ruta_win = None
        self._asig_win = None
        self._auto_win = None
        self._manual_win = None
        self._bultos_post_win = None
        self._ruta_resultados = None
        self._ruta_btn_calcular = None
        self._ruta_lbl_estado = None
        self._aviso_previo = ""
        self._seg_win = None
        self._seg_tree = None
        self._seg_eventos = {}
        self._seg_after = None
        self._filas_por_iid = {}
        self._moviles_despacho = []
        self._foto_evento_por_pedido = {}
        self._auto_refresh_id = None
        self._label_movil_a_id = {"Sin asignar": None}
        self._id_movil_a_label = {None: "Sin asignar"}
        self._mapa_filtro_movil = {"Todas": None, "Sin asignar": 0}
        self._valores_movil_inline = ["Sin asignar"]
        self._valores_movil_bulk = ["— Seleccionar móvil —"]
        self._filtro_fecha_iso = datetime.now().date().isoformat()
        self._filtro_fecha_opciones = {}
        self._pedidos_cache_sin_texto = None
        self._cache_filtros_clave = None
        self._fechas_orden_auto_cache = set()
        self._busqueda_after_id = None
        self._combo_inline = None
        self._schema_ok = True
        self._schema_error = ""

        ok, error = db.asegurar_esquema()
        self._schema_ok = bool(ok)
        self._schema_error = error or ""
        self.crear_interfaz()
        self.cargar_datos()
        self._programar_actualizacion()

    # ------------------------------------------------------------------
    # Interfaz principal
    # ------------------------------------------------------------------
    def crear_interfaz(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except Exception:
            pass
        style.configure("Despacho.Treeview",
                        background="#ffffff", foreground="#000000",
                        rowheight=27, font=("Arial", 9))
        style.map("Despacho.Treeview",
                  background=[("selected", "#1f538d")],
                  foreground=[("selected", "#ffffff")])
        style.configure("Despacho.Treeview.Heading",
                        background="#f0f0f0", font=("Arial", 9, "bold"))

        ctk.CTkLabel(
            self.parent_frame, text="🚚 PLANIFICACIÓN DE DESPACHO",
            font=("Arial", 18, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=20, pady=(15, 2))
        ctk.CTkLabel(
            self.parent_frame,
            text="Importación, asignación manual de móviles (Moto/Auto) y control de duplicidad",
            font=("Arial", 10), text_color="#6c757d"
        ).pack(anchor="w", padx=20, pady=(0, 10))

        barra = ctk.CTkFrame(self.parent_frame, fg_color="transparent")
        barra.pack(fill="x", padx=15, pady=(0, 8))

        self.btn_importar = ctk.CTkButton(
            barra, text="📥 Importar Excel", width=155, height=32,
            font=("Arial", 11, "bold"), fg_color="#27ae60",
            hover_color="#1e8449", command=self.importar_excel
        )
        self.btn_importar.pack(side="left", padx=(0, 8))

        self.btn_nuevo_pedido = ctk.CTkButton(
            barra, text="➕ Nuevo pedido", width=145, height=32,
            font=("Arial", 11, "bold"), fg_color="#16a085",
            hover_color="#117a65", command=self._abrir_nuevo_pedido_manual
        )
        self.btn_nuevo_pedido.pack(side="left", padx=(0, 8))

        self.btn_historial = ctk.CTkButton(
            barra, text="🕘 Historial", width=110, height=32,
            font=("Arial", 11, "bold"), fg_color="#8e44ad",
            hover_color="#732d91", command=self.mostrar_historial
        )
        self.btn_historial.pack(side="left", padx=(0, 8))

        self.btn_actualizar = ctk.CTkButton(
            barra, text="🔄 Actualizar", width=115, height=32,
            font=("Arial", 11, "bold"), fg_color="#1f538d",
            hover_color="#163b65", command=self.cargar_datos
        )
        self.btn_actualizar.pack(side="left", padx=(0, 12))

        self.ent_buscar = ctk.CTkEntry(
            barra, width=210, height=32,
            placeholder_text="Buscar pedido, cliente, dirección, contacto..."
        )
        self.ent_buscar.pack(side="left", padx=(0, 6))
        self.ent_buscar.bind("<KeyRelease>", self._programar_busqueda_principal)
        ctk.CTkButton(
            barra, text="🔍 Buscar", width=90, height=32,
            fg_color="#34495e", hover_color="#2c3e50",
            command=self._buscar_principal_ahora
        ).pack(side="left")
        self.btn_autoasignar = ctk.CTkButton(
            barra, text="🤖 Autoasignar", width=140, height=32,
            font=("Arial", 11, "bold"), fg_color="#1f7a8c",
            hover_color="#145e6d", command=self._abrir_autoasignacion
        )
        self.btn_autoasignar.pack(side="left", padx=(8, 0))
        self.btn_limpiar = ctk.CTkButton(
            barra, text="🧹 Limpiar datos", width=140, height=32,
            font=("Arial", 11, "bold"), fg_color="#b03a2e",
            hover_color="#7b241c", command=self._limpiar_datos_modulo
        )
        self.btn_limpiar.pack(side="left", padx=(8, 0))
        self.btn_recorrido_maps = ctk.CTkButton(
            barra, text="🗺 Recorrido Maps", width=170, height=32,
            font=("Arial", 11, "bold"), fg_color="#6c3483",
            hover_color="#512e5f", command=self._abrir_recorrido_google_maps
        )
        self.btn_recorrido_maps.pack(side="left", padx=(8, 0))
        # Fila de configuración de unidades y filtros.
        barra2 = ctk.CTkFrame(self.parent_frame, fg_color="transparent")
        barra2.pack(fill="x", padx=15, pady=(0, 5))
        ctk.CTkButton(
            barra2, text="🚚 Unidades de despacho", width=190, height=30,
            font=("Arial", 10, "bold"), fg_color="#8e44ad",
            hover_color="#732d91", command=self._abrir_config_unidades
        ).pack(side="left", padx=(0, 8))
        ctk.CTkButton(
            barra2, text="📊 Pedidos por móvil", width=165, height=30,
            font=("Arial", 10, "bold"), fg_color="#5d6d7e",
            hover_color="#4d5d6e", command=self._mostrar_carga_por_movil
        ).pack(side="left", padx=(0, 18))
        ctk.CTkLabel(barra2, text="Filtrar por móvil:",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(0, 4))
        self.cmb_filtro_movil = ctk.CTkOptionMenu(
            barra2, values=["Todas"], width=240, height=30,
            command=lambda _v=None: self.cargar_datos()
        )
        self.cmb_filtro_movil.set("Todas")
        self.cmb_filtro_movil.pack(side="left", padx=(0, 12))
        ctk.CTkLabel(barra2, text="Tipo:",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(0, 4))
        self.cmb_filtro_tipo = ctk.CTkOptionMenu(
            barra2, values=["Todos", "Moto", "Auto"], width=100, height=30,
            command=lambda _v=None: self.cargar_datos()
        )
        self.cmb_filtro_tipo.set("Todos")
        self.cmb_filtro_tipo.pack(side="left")
        self.btn_geocodificar = ctk.CTkButton(
            barra2, text="📍 Geocodificar", width=130, height=30,
            font=("Arial", 10, "bold"), fg_color="#2980b9",
            hover_color="#1f618d", command=self._geocodificar_pendientes
        )
        self.btn_geocodificar.pack(side="left", padx=(6, 0))
        self.btn_pdf_pedidos = ctk.CTkButton(
            barra2, text="📄 PDF Pedidos", width=150, height=30,
            font=("Arial", 10, "bold"), fg_color="#117a65",
            hover_color="#0e5f50", command=self._abrir_pdf_pedidos
        )
        self.btn_pdf_pedidos.pack(side="left", padx=(8, 0))
        self.btn_quitar_ruta = ctk.CTkButton(
            barra2, text="✂️ Quitar de ruta", width=150, height=30,
            font=("Arial", 10, "bold"), fg_color="#922b21",
            hover_color="#641e16", command=self._quitar_pedido_de_ruta
        )
        self.btn_quitar_ruta.pack(side="left", padx=(8, 0))

        # Fila de asignación masiva.
        barra3 = ctk.CTkFrame(self.parent_frame, fg_color="transparent")
        barra3.pack(fill="x", padx=15, pady=(0, 6))
        ctk.CTkLabel(barra3, text="Asignar móvil a seleccionados:",
                     font=("Arial", 10, "bold"), text_color="#1f538d"
                     ).pack(side="left", padx=(0, 6))
        self.cmb_bulk_movil = ctk.CTkOptionMenu(
            barra3, values=["— Seleccionar móvil —"], width=360, height=30
        )
        self.cmb_bulk_movil.set("— Seleccionar móvil —")
        self.cmb_bulk_movil.pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            barra3, text="🧭 Asignar y planificar", width=180, height=30,
            font=("Arial", 10, "bold"),
            fg_color="#27ae60", hover_color="#1e8449",
            command=self._aplicar_asignacion_seleccionados
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            barra3, text="Quitar asignación", width=130, height=30,
            fg_color="#c0392b", hover_color="#922b21",
            command=self._quitar_asignacion_seleccionados
        ).pack(side="left")
        ctk.CTkLabel(
            barra3, text="Fecha:", font=("Arial", 10, "bold")
        ).pack(side="left", padx=(12, 4))
        self.cmb_filtro_fecha = ctk.CTkOptionMenu(
            barra3, values=["Hoy"], width=155, height=30,
            command=lambda _v=None: self._cambiar_filtro_fecha())
        self.cmb_filtro_fecha.set("Hoy")
        self.cmb_filtro_fecha.pack(side="left")
        ctk.CTkLabel(
            barra3, text="Entrega:", font=("Arial", 10, "bold")
        ).pack(side="left", padx=(12, 4))
        self.cmb_filtro_entrega = ctk.CTkOptionMenu(
            barra3, values=list(FILTROS_ENTREGA_PRINCIPAL),
            width=190, height=30,
            command=lambda _v=None: self._buscar_principal_ahora())
        self.cmb_filtro_entrega.set("Todos")
        self.cmb_filtro_entrega.pack(side="left")

        barra4 = ctk.CTkFrame(self.parent_frame, fg_color="transparent")
        barra4.pack(fill="x", padx=15, pady=(0, 4))
        ctk.CTkLabel(
            barra4, text="Ubicación:", font=("Arial", 10, "bold")
        ).pack(side="left", padx=(0, 4))
        self.cmb_filtro_ubicacion = ctk.CTkOptionMenu(
            barra4, values=list(FILTROS_UBICACION_PRINCIPAL),
            width=215, height=30,
            command=lambda _v=None: self.cargar_datos())
        self.cmb_filtro_ubicacion.set("Todas")
        self.cmb_filtro_ubicacion.pack(side="left", padx=(0, 12))
        ctk.CTkLabel(
            barra4, text="Asignación:", font=("Arial", 10, "bold")
        ).pack(side="left", padx=(0, 4))
        self.cmb_filtro_asignacion = ctk.CTkOptionMenu(
            barra4, values=list(FILTROS_ASIGNACION_PRINCIPAL),
            width=195, height=30,
            command=lambda _v=None: self.cargar_datos())
        self.cmb_filtro_asignacion.set("Todas")
        self.cmb_filtro_asignacion.pack(side="left")

        self.lbl_resumen = ctk.CTkLabel(
            self.parent_frame, text="", font=("Arial", 10, "bold"),
            text_color="#1f538d"
        )
        self.lbl_resumen.pack(anchor="w", padx=20, pady=(4, 2))
        self.lbl_atribucion_mapas = ctk.CTkLabel(
            self.parent_frame,
            text="Mapas: © OpenRouteService by HeiGIT · Datos © OpenStreetMap contributors",
            font=("Arial", 8), text_color="#7f8c8d"
        )
        self.lbl_atribucion_mapas.pack(anchor="w", padx=20, pady=(0, 2))
        self.lbl_atribucion_locationiq = ctk.CTkLabel(
            self.parent_frame,
            text="Geocodificación alternativa: Search by LocationIQ.com",
            font=("Arial", 8), text_color="#2980b9", cursor="hand2"
        )
        self.lbl_atribucion_locationiq.pack(
            anchor="w", padx=20, pady=(0, 2))
        self.lbl_atribucion_locationiq.bind(
            "<Button-1>", self._abrir_atribucion_locationiq)

        leyenda_colores = ctk.CTkFrame(
            self.parent_frame, fg_color="transparent")
        leyenda_colores.pack(fill="x", padx=20, pady=(1, 2))
        fila_leyenda = ctk.CTkFrame(
            leyenda_colores, fg_color="transparent")
        fila_leyenda.pack(fill="x")
        ctk.CTkLabel(
            fila_leyenda, text="Colores de la tabla:",
            font=("Arial", 9, "bold"), text_color="#34495e"
        ).pack(side="left", padx=(0, 8))
        for color, texto, borde in (
            ("#ffe18c", "Ubicación aproximada (calle/distrito)", "#d6b656"),
            ("#ffb3b3", "Ubicación por revisar", "#d98c8c"),
            ("#ddd2ff", "Ubicación sin resultado / pendiente", "#a89bdc"),
            ("#c9ecd0", "Con móvil asignado", "#9bc5a4"),
            ("#cfe2ff", "Sin móvil asignado", "#9fbee0"),
        ):
            muestra = ctk.CTkFrame(
                fila_leyenda, width=14, height=14, corner_radius=3,
                fg_color=color, border_width=1, border_color=borde)
            muestra.pack(side="left", padx=(0, 4))
            muestra.pack_propagate(False)
            ctk.CTkLabel(
                fila_leyenda, text=texto, font=("Arial", 9),
                text_color="#34495e"
            ).pack(side="left", padx=(0, 14))
        ctk.CTkLabel(
            leyenda_colores,
            text="El color de ubicación tiene prioridad sobre el color del "
                 "móvil. «✓ completada» = dirección completada por Internet. "
                 "Las filas «Ubicación por revisar» no entran a AutoAsignar.",
            font=("Arial", 8), text_color="#6c757d", justify="left"
        ).pack(anchor="w", pady=(1, 0))

        # El pie se reserva ANTES de la tabla y con side="bottom". Así los
        # botones inferiores nunca quedan fuera de la ventana cuando la tabla
        # tiene muchos pedidos o la pantalla es de 1366x768.
        self.pie_frame = ctk.CTkFrame(self.parent_frame, fg_color="transparent")
        self.pie_frame.pack(side="bottom", fill="x", padx=15, pady=(2, 8))
        self.lbl_estado = ctk.CTkLabel(
            self.pie_frame, text="", font=("Arial", 9, "italic"),
            text_color="#6c757d"
        )
        self.lbl_estado.pack(side="left")
        self.lbl_cantidad_items = ctk.CTkLabel(
            self.pie_frame, text="Mostrando: 0 pedidos",
            font=("Arial", 10, "bold"), text_color="#1f538d"
        )
        self.lbl_cantidad_items.pack(side="left", padx=(14, 0))
        self.btn_historial_inferior = ctk.CTkButton(
            self.pie_frame, text="🧾 Historial de importaciones", width=180, height=26,
            font=("Arial", 10), fg_color="#5d6d7e", hover_color="#4d5d6e",
            command=self.mostrar_historial
        )
        self.btn_historial_inferior.pack(side="right")
        self.btn_ver_detalle = ctk.CTkButton(
            self.pie_frame, text="👁 Ver detalle", width=110, height=26,
            font=("Arial", 10), fg_color="#34495e", hover_color="#2c3e50",
            command=self.abrir_detalle
        )
        self.btn_ver_detalle.pack(side="right", padx=(6, 0))
        self.btn_ver_foto = ctk.CTkButton(
            self.pie_frame, text="📸 Ver foto", width=110, height=26,
            font=("Arial", 10), fg_color="#8e44ad", hover_color="#732d91",
            command=self._ver_foto_pedido_seleccionado
        )
        self.btn_ver_foto.pack(side="right", padx=(6, 0))

        tabla_frame = ctk.CTkFrame(self.parent_frame, fg_color="transparent")
        tabla_frame.pack(fill="both", expand=True, padx=15, pady=(0, 5))

        self.tabla = ttk.Treeview(
            tabla_frame, style="Despacho.Treeview",
            columns=("numero", "fecha", "hora", "cliente", "contacto",
                     "distrito", "direccion", "lineas", "unidades", "bultos",
                     "dist_principal", "movil", "ruta", "estado", "foto"),
            show="headings", height=12, selectmode="extended"
        )
        encabezados = [
            ("numero", "Nro Pedido", 85, "w"),
            ("fecha", "Fecha", 66, "center"),
            ("hora", "Hora", 48, "center"),
            ("cliente", "Cliente", 115, "w"),
            ("contacto", "Teléfono / Contacto", 110, "w"),
            ("distrito", "Distrito", 78, "w"),
            ("direccion", "Dirección", 170, "w"),
            ("lineas", "Cantidad de productos", 138, "center"),
            ("unidades", "Unidades", 55, "center"),
            ("bultos", "Bultos", 50, "center"),
            ("dist_principal", "Dist. principal", 88, "center"),
            ("movil", "Móvil", 98, "center"),
            ("ruta", "Ruta", 85, "center"),
            ("estado", "Estado", 73, "center"),
            ("foto", "Foto", 45, "center"),
        ]
        self._titulos_columnas_principal = {
            clave: titulo for clave, titulo, _ancho, _alineacion in encabezados
        }
        for clave, titulo, ancho, alineacion in encabezados:
            self.tabla.heading(
                clave, text=titulo,
                command=lambda c=clave: self._ordenar_tabla_principal(c))
            self.tabla.column(clave, width=ancho, anchor=alineacion, stretch=False)

        self.tabla.tag_configure(
            "sin_movil", background="#cfe2ff", foreground="#1e3a8a")
        self.tabla.tag_configure(
            "con_movil", background="#c9ecd0", foreground="#14532d")
        self.tabla.tag_configure("error", background="#fdeaea")
        self.tabla.tag_configure("advertencia", background="#fff4df")
        self.tabla.tag_configure(
            "ubicacion_revisar", background="#ffb3b3", foreground="#7a1616")
        self.tabla.tag_configure(
            "ubicacion_aproximada", background="#ffe18c", foreground="#5c4300")
        self.tabla.tag_configure(
            "ubicacion_sin_resultado", background="#ddd2ff", foreground="#3b2a70")

        scroll_y = ttk.Scrollbar(tabla_frame, orient="vertical", command=self.tabla.yview)
        scroll_x = ttk.Scrollbar(tabla_frame, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        scroll_x.pack(side="bottom", fill="x")
        scroll_y.pack(side="right", fill="y")
        self.tabla.pack(side="left", fill="both", expand=True)

        self.tabla.bind("<Button-1>", self._click_tabla, add="+")
        self.tabla.bind("<Double-1>", self._doble_click_tabla, add="+")
        self.tabla.bind("<Button-3>", self._menu_contextual_pedido, add="+")
        if sys.platform == "darwin":
            self.tabla.bind(
                "<Button-2>", self._menu_contextual_pedido, add="+")
            self.tabla.bind(
                "<Control-Button-1>", self._menu_contextual_pedido, add="+")

        if not self._schema_ok:
            self.lbl_estado.configure(
                text="No se pudo preparar la base del módulo: " + self._schema_error,
                text_color="#c0392b")

    # ------------------------------------------------------------------
    # Listado
    # ------------------------------------------------------------------
    def _actualizar_opciones_filtro_fecha(self):
        try:
            fechas = db.listar_fechas_entrega_pedidos()
        except Exception:
            fechas = []
        hoy = datetime.now().date()
        ayer = hoy - timedelta(days=1)
        opciones = {
            "Hoy · %s" % _fecha_visible(hoy.isoformat()): hoy.isoformat(),
            "Ayer · %s" % _fecha_visible(ayer.isoformat()): ayer.isoformat(),
            "Todas": None,
        }
        for fecha in sorted(fechas, reverse=True):
            if fecha in (hoy.isoformat(), ayer.isoformat()):
                continue
            etiqueta = _fecha_visible(fecha)
            if etiqueta not in opciones:
                opciones[etiqueta] = fecha
        etiqueta_actual = next(
            (etiqueta for etiqueta, iso in opciones.items()
             if iso == self._filtro_fecha_iso), None)
        if etiqueta_actual is None:
            if self._filtro_fecha_iso:
                etiqueta_actual = _fecha_visible(self._filtro_fecha_iso)
                opciones[etiqueta_actual] = self._filtro_fecha_iso
            else:
                etiqueta_actual = "Todas"
        self._filtro_fecha_opciones = opciones
        try:
            self.cmb_filtro_fecha.configure(values=list(opciones))
            self.cmb_filtro_fecha.set(etiqueta_actual)
        except Exception:
            pass

    def _cambiar_filtro_fecha(self, _valor=None):
        try:
            etiqueta = self.cmb_filtro_fecha.get()
            self._filtro_fecha_iso = self._filtro_fecha_opciones.get(etiqueta)
        except Exception:
            self._filtro_fecha_iso = None
        self.cargar_datos()

    def _valores_busqueda_pedido(self, r):
        """Texto plano de un pedido para buscar sin volver a consultar la base."""
        movil = str(r.get("placa") or "")
        if r.get("tipo_unidad"):
            movil = (movil + " · " + str(r.get("tipo_unidad")).capitalize()).strip(" ·")
        if not movil:
            movil = " ".join(x for x in (
                r.get("marca"), r.get("modelo")) if x)
        return " ".join(str(x or "") for x in (
            r.get("numero_pedido"), _fecha_visible(r.get("fecha_entrega")),
            _hora_visible(r.get("hora_comprometida")),
            r.get("cliente_nombre"), _contacto(r), r.get("distrito"),
            r.get("direccion"), r.get("direccion_completada"),
            r.get("referencia"),
            str(r.get("lineas") or ""), str(r.get("unidades") or ""),
            str(r.get("bultos") or ""), movil, self._texto_ruta_tabla(r),
            r.get("estado") or "",
            "ver foto" if str(r.get("id")) in self._foto_evento_por_pedido else "",
        ))

    def _filtrar_pedidos_por_entrega(self, filas, filtro):
        """Filtra en memoria por estado de entrega y asignación."""
        if not filtro or filtro == "Todos":
            return list(filas)
        cerrados = {"Entregado", "Cancelado"}
        salida = []
        for r in filas:
            estado = str(r.get("estado") or "").strip()
            if filtro == "Entregados":
                conservar = estado == "Entregado"
            elif filtro == "Por entregar":
                conservar = estado not in cerrados
            elif filtro == "Asignados sin entregar":
                conservar = (
                    r.get("id_vehiculo") is not None
                    and estado not in cerrados)
            else:
                conservar = True
            if conservar:
                salida.append(r)
        return salida

    def _filtrar_pedidos_por_texto(self, filas, texto_busqueda):
        consulta = _normalizar_texto_busqueda(texto_busqueda)
        if not consulta:
            return list(filas)
        return [
            r for r in filas
            if consulta in _normalizar_texto_busqueda(
                self._valores_busqueda_pedido(r))
        ]

    def _cancelar_busqueda_principal(self):
        if self._busqueda_after_id is None:
            return
        try:
            self.parent_frame.after_cancel(self._busqueda_after_id)
        except Exception:
            pass
        self._busqueda_after_id = None

    def _programar_busqueda_principal(self, evento=None):
        if getattr(evento, "keysym", "") in ("Return", "KP_Enter"):
            self._buscar_principal_ahora()
            return
        self._cancelar_busqueda_principal()
        try:
            self._busqueda_after_id = self.parent_frame.after(
                180, self._buscar_principal_ahora)
        except Exception:
            self._buscar_principal_ahora()

    def _buscar_principal_ahora(self, _evento=None):
        self._cancelar_busqueda_principal()
        try:
            if not self.parent_frame.winfo_exists():
                return
        except Exception:
            return
        self.cargar_datos(solo_busqueda=True)

    def cargar_datos(self, texto_busqueda=None, automatico=False,
                     solo_busqueda=False):
        """Carga la tabla; también es llamado por F5 desde el menú principal."""
        if not self._schema_ok:
            return
        if solo_busqueda and self._pedidos_cache_sin_texto is None:
            solo_busqueda = False
        self._cerrar_combo_inline()
        if not solo_busqueda:
            self._cargar_moviles_despacho()
            self._actualizar_opciones_filtro_fecha()
        if texto_busqueda is None:
            try:
                texto_busqueda = self.ent_buscar.get().strip()
            except Exception:
                texto_busqueda = ""
        filtro_movil = None
        filtro_tipo = None
        filtro_ubicacion = "Todas"
        filtro_asignacion = "Todas"
        usar_cache = False
        try:
            etiqueta_movil = self.cmb_filtro_movil.get()
            if etiqueta_movil != "Todas":
                filtro_movil = self._mapa_filtro_movil.get(etiqueta_movil, None)
            tipo = self.cmb_filtro_tipo.get()
            if tipo == "Moto":
                filtro_tipo = "moto"
            elif tipo == "Auto":
                filtro_tipo = "auto"
            try:
                filtro_ubicacion = self.cmb_filtro_ubicacion.get()
            except Exception:
                filtro_ubicacion = "Todas"
            try:
                filtro_asignacion = self.cmb_filtro_asignacion.get()
            except Exception:
                filtro_asignacion = "Todas"
            clave_filtro = (
                etiqueta_movil, tipo, self._filtro_fecha_iso,
                filtro_ubicacion, filtro_asignacion)
            usar_cache = bool(
                solo_busqueda
                and self._pedidos_cache_sin_texto is not None
                and self._cache_filtros_clave == clave_filtro)
            if usar_cache:
                filas = list(self._pedidos_cache_sin_texto)
                fechas_orden_auto = set(self._fechas_orden_auto_cache)
            else:
                filas = db.listar_pedidos(
                    texto_busqueda="",
                    id_vehiculo=filtro_movil,
                    tipo_unidad=filtro_tipo,
                )
                if self._filtro_fecha_iso:
                    filas = [
                        r for r in filas
                        if str(r.get("fecha_entrega") or "")[:10]
                        == self._filtro_fecha_iso
                    ]
                if filtro_ubicacion == "Por revisar":
                    filas = [
                        r for r in filas
                        if str(r.get("ubicacion_estado") or "").strip().lower()
                        == "revisar"]
                elif filtro_ubicacion == "Sin resultado / pendiente":
                    filas = [
                        r for r in filas
                        if str(r.get("ubicacion_estado") or "").strip().lower()
                        in ("sin_resultado", "pendiente", "error")]
                elif filtro_ubicacion == "Aproximada":
                    filas = [
                        r for r in filas
                        if str(r.get("ubicacion_estado") or "").strip().lower()
                        == "validada_aproximada"]
                elif filtro_ubicacion == "Validada":
                    filas = [
                        r for r in filas
                        if str(r.get("ubicacion_estado") or "").strip().lower()
                        == "validada"]
                if filtro_asignacion == "Con móvil asignado":
                    filas = [
                        r for r in filas
                        if r.get("id_vehiculo") is not None]
                elif filtro_asignacion == "Sin móvil asignado":
                    filas = [
                        r for r in filas
                        if r.get("id_vehiculo") is None]
                # Base local para buscar sin consultar Supabase en cada tecla.
                self._pedidos_cache_sin_texto = list(filas)
                self._cache_filtros_clave = clave_filtro
                try:
                    fechas_orden_auto = db.obtener_fechas_orden_ruta_auto()
                except Exception:
                    fechas_orden_auto = set()
                self._fechas_orden_auto_cache = set(fechas_orden_auto)
            filas = self._filtrar_pedidos_por_entrega(
                filas, self.cmb_filtro_entrega.get())
            filas = self._filtrar_pedidos_por_texto(filas, texto_busqueda)
            # En el escritorio: por fecha y, dentro de cada fecha, de menor a
            # mayor hora comprometida. La app Android sí puede ordenar por la
            # secuencia de la ruta asignada.
            def _clave_hora(r):
                f = r.get("fecha_entrega")
                h = r.get("hora_comprometida")
                return (
                    0 if f is not None else 1,
                    f.isoformat() if hasattr(f, "isoformat") else str(f or ""),
                    0 if h is not None else 1,
                    h.strftime("%H:%M:%S")
                    if hasattr(h, "strftime") else str(h or ""),
                    str(r.get("numero_pedido") or ""),
                )
            filas.sort(key=_clave_hora)
            if fechas_orden_auto:
                def _clave_pantalla(r):
                    f = str(r.get("fecha_entrega"))
                    if f in fechas_orden_auto:
                        if r.get("ruta_id") is not None:
                            bloque = str(r.get("ruta_bloque") or "").upper()
                            rango_bloque = 0 if bloque == "AM" else 1
                            return (
                                f, 0, rango_bloque,
                                str(r.get("placa") or ""),
                                int(r.get("ruta_viaje") or 0),
                                int(r.get("ruta_orden") or 0),
                            )
                        return (f, 1, _clave_hora(r))
                    return (f, 2, _clave_hora(r))
                filas.sort(key=_clave_pantalla)
            base_dist = self._coords_punto_principal()
            claves_dist = set()
            faltantes_dist = []
            for r in filas:
                clave = self._clave_distancia(r, base_dist)
                if (clave is not None
                        and clave not in self._distancias_principales
                        and clave not in claves_dist):
                    claves_dist.add(clave)
                    faltantes_dist.append((
                        clave, float(r.get("latitud")),
                        float(r.get("longitud"))))
        except Exception as e:
            if not automatico:
                messagebox.showerror("Error", "No se pudieron cargar los pedidos:\n%s" % e,
                                     parent=self.winfo_toplevel())
            return

        if not usar_cache:
            fotos_por_pedido = {}
            try:
                for evento in db.listar_eventos_app(limite=2000):
                    id_pedido = evento.get("id_pedido")
                    if id_pedido and evento.get("tiene_foto") and id_pedido not in fotos_por_pedido:
                        fotos_por_pedido[id_pedido] = evento["id"]
            except Exception:
                pass
            self._foto_evento_por_pedido = fotos_por_pedido
        if self._orden_principal_columna:
            try:
                posiciones = {
                    str(r.get("id")): i for i, r in enumerate(filas)
                }
                filas.sort(
                    key=lambda r: (
                        self._clave_orden_principal(r, base_dist),
                        posiciones.get(str(r.get("id")), 0),
                    ),
                    reverse=bool(self._orden_principal_desc),
                )
            except Exception:
                pass

        try:
            seleccionados = set(self.tabla.selection())
            posicion_tabla = self.tabla.yview()[0]
        except Exception:
            seleccionados = set()
            posicion_tabla = 0.0

        self.tabla.delete(*self.tabla.get_children())
        self._filas_por_iid = {}
        sin_movil = 0
        sin_contacto = 0
        ubic_revisar = 0
        ubic_aproximada = 0
        ubic_sin_resultado = 0
        dir_completadas = 0
        for r in filas:
            iid = str(r["id"])
            self._filas_por_iid[iid] = r
            movil = ""
            if r.get("placa"):
                movil = str(r["placa"])
                if r.get("tipo_unidad"):
                    movil += " · " + str(r["tipo_unidad"]).capitalize()
            elif r.get("marca") or r.get("modelo"):
                movil = " ".join(x for x in (r.get("marca"), r.get("modelo")) if x)
            if not movil:
                sin_movil += 1
            if not (r.get("contacto_nombre") or r.get("contacto_telefono")):
                sin_contacto += 1
            direccion_mostrada = _direccion_visible_pedido(r)
            if _direccion_es_complementada(r):
                direccion_mostrada += "  ·  ✓ completada"
                dir_completadas += 1
            tags = ("sin_movil",) if not r.get("placa") else ("con_movil",)
            if str(r.get("ubicacion_estado") or "") == "revisar":
                tags = ("ubicacion_revisar",)
                ubic_revisar += 1
            elif str(r.get("ubicacion_estado") or "") == "validada_aproximada":
                tags = ("ubicacion_aproximada",)
                ubic_aproximada += 1
            elif str(r.get("ubicacion_estado") or "") in (
                    "sin_resultado", "pendiente", "error"):
                tags = ("ubicacion_sin_resultado",)
                ubic_sin_resultado += 1
            self.tabla.insert(
                "", "end", iid=iid,
                values=(
                    r.get("numero_pedido") or "",
                    _fecha_visible(r.get("fecha_entrega")),
                    _hora_visible(r.get("hora_comprometida")),
                    r.get("cliente_nombre") or "",
                    _contacto(r),
                    r.get("distrito") or "",
                    direccion_mostrada,
                    r.get("lineas") or 0,
                    ("%g" % float(r.get("unidades") or 0)),
                    str(r.get("bultos") or 0),
                    self._texto_distancia(r, base_dist),
                    movil,
                    self._texto_ruta_tabla(r),
                    r.get("estado") or "",
                    "Ver foto" if r.get("id") in self._foto_evento_por_pedido else "—",
                ),
                tags=tags,
            )
        if seleccionados:
            restantes = [iid for iid in seleccionados if self.tabla.exists(iid)]
            if restantes:
                self.tabla.selection_set(restantes)
        try:
            self.tabla.yview_moveto(posicion_tabla)
        except Exception:
            pass
        self._solicitar_distancias_principales(base_dist, faltantes_dist)
        self.lbl_resumen.configure(
            text="Pedidos: %d   ·   Asignados: %d   ·   Sin móvil: %d   ·   "
                 "Móviles de despacho: %d   ·   Sin contacto: %d   ·   "
                 "Ubicación por revisar: %d   ·   Ubicación aproximada: %d"
                 "   ·   Sin resultado: %d"
                 "   ·   Direcciones completadas: %d"
                 % (len(filas), len(filas) - sin_movil, sin_movil,
                    len(self._moviles_despacho), sin_contacto, ubic_revisar,
                    ubic_aproximada, ubic_sin_resultado, dir_completadas)
        )
        self.lbl_cantidad_items.configure(
            text="Mostrando: %d pedido%s" % (
                len(filas), "" if len(filas) == 1 else "s")
        )
        if not self._moviles_despacho:
            self.lbl_estado.configure(
                text="No hay unidades seleccionadas para despacho. "
                     "Use «Unidades de despacho» y marque las que desea usar.",
                text_color="#c0392b")
        elif filas:
            self.lbl_estado.configure(
                text="Clic en la columna Móvil para desplegar la unidad. "
                     "Doble clic en otra celda para ver el detalle. "
                     "Ctrl/Shift + clic para seleccionar varios. "
                     "Actualización automática cada 30 s.",
                text_color="#6c757d")
        else:
            self.lbl_estado.configure(
                text="No hay pedidos para mostrar. Importe un Excel o cambie el filtro.",
                text_color="#6c757d")

    def _seleccionado(self):
        sel = self.tabla.selection()
        if not sel:
            return None
        return self._filas_por_iid.get(sel[0])

    def _ver_foto_pedido_seleccionado(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo(
                "Foto",
                "Selecciona un pedido en la tabla.",
                parent=self.winfo_toplevel())
            return
        self._ver_foto_pedido(sel[0])

    def _ver_foto_pedido(self, iid):
        try:
            id_pedido = int(iid)
        except Exception:
            return
        evento_id = self._foto_evento_por_pedido.get(id_pedido)
        if not evento_id:
            messagebox.showinfo(
                "Foto",
                "Este pedido no tiene foto de llegada registrada.",
                parent=self.winfo_toplevel())
            return
        datos = db.obtener_foto_evento(evento_id)
        if not datos or not datos.get("foto_base64"):
            messagebox.showwarning(
                "Foto",
                "La foto ya no está disponible en Supabase.",
                parent=self.winfo_toplevel())
            self.cargar_datos(automatico=True)
            return
        self._mostrar_visor_foto(datos)

    def _programar_actualizacion(self):
        if self._auto_refresh_id is not None:
            return
        try:
            self._auto_refresh_id = self.parent_frame.after(
                30000, self._auto_refrescar)
        except Exception:
            self._auto_refresh_id = None

    def _auto_refrescar(self):
        self._auto_refresh_id = None
        try:
            if not self.parent_frame.winfo_exists():
                return
        except Exception:
            return
        if (self._preview_win is not None or self._combo_inline is not None
                or self._importando or self._geocodificando
                or self._calculando_ruta):
            self._programar_actualizacion()
            return
        try:
            ventana = self.winfo_toplevel()
            if str(ventana.state()) == "iconic":
                self._programar_actualizacion()
                return
            if ventana.focus_displayof() is None:
                # No bloquear los otros módulos mientras este está detrás.
                self._programar_actualizacion()
                return
        except Exception:
            pass
        try:
            self.cargar_datos(automatico=True)
        except Exception:
            pass
        self._programar_actualizacion()

    # ------------------------------------------------------------------
    # Unidades de despacho y asignación manual
    # ------------------------------------------------------------------
    def _etiqueta_movil(self, unidad):
        tipo = "Moto" if str(unidad.get("tipo_unidad") or "").lower() == "moto" else "Auto"
        partes = [str(unidad.get("placa") or ""), tipo]
        if unidad.get("conductor"):
            partes.append(str(unidad["conductor"]))
        return " · ".join(p for p in partes if p)

    def _cargar_moviles_despacho(self):
        """Carga las unidades habilitadas y actualiza los desplegables."""
        self._moviles_despacho = db.listar_moviles_despacho()
        etiquetas = []
        label_a_id = {"Sin asignar": None}
        id_a_label = {None: "Sin asignar"}
        for u in self._moviles_despacho:
            etiqueta = self._etiqueta_movil(u)
            etiquetas.append(etiqueta)
            label_a_id[etiqueta] = u["id"]
            id_a_label[u["id"]] = etiqueta

        self._label_movil_a_id = label_a_id
        self._id_movil_a_label = id_a_label
        self._valores_movil_inline = ["Sin asignar"] + etiquetas
        self._valores_movil_bulk = ["— Seleccionar móvil —"] + etiquetas
        self._mapa_filtro_movil = {"Todas": None, "Sin asignar": 0}
        for u, etiqueta in zip(self._moviles_despacho, etiquetas):
            self._mapa_filtro_movil[etiqueta] = u["id"]

        valores_filtro = ["Todas", "Sin asignar"] + etiquetas
        try:
            actual = self.cmb_filtro_movil.get()
            self.cmb_filtro_movil.configure(values=valores_filtro)
            if actual not in valores_filtro:
                self.cmb_filtro_movil.set("Todas")
        except Exception:
            pass
        try:
            self.cmb_filtro_tipo.configure(values=["Todos", "Moto", "Auto"])
        except Exception:
            pass
        try:
            actual = self.cmb_bulk_movil.get()
            self.cmb_bulk_movil.configure(values=self._valores_movil_bulk)
            if actual not in self._valores_movil_bulk:
                self.cmb_bulk_movil.set("— Seleccionar móvil —")
        except Exception:
            pass

    def _tabla_columna_movil(self):
        try:
            columnas = list(self.tabla["columns"])
            return "#%d" % (columnas.index("movil") + 1)
        except Exception:
            return "#10"

    def _tabla_columna_bultos(self):
        try:
            columnas = list(self.tabla["columns"])
            return "#%d" % (columnas.index("bultos") + 1)
        except Exception:
            return "#10"

    # ------------------------------------------------------------------
    # Distancia por carretera desde el punto de partida principal
    # ------------------------------------------------------------------
    def _coords_punto_principal(self):
        base = None
        try:
            for p in db.listar_puntos_partida():
                if p.get("latitud") is None or p.get("longitud") is None:
                    continue
                if base is None or p.get("es_principal"):
                    base = p
        except Exception:
            return None
        if base is None:
            return None
        try:
            return (round(float(base["latitud"]), 7),
                    round(float(base["longitud"]), 7))
        except Exception:
            return None

    def _clave_distancia(self, r, base):
        if base is None:
            return None
        try:
            if r.get("latitud") is None or r.get("longitud") is None:
                return None
            return (
                round(float(r["latitud"]), 7),
                round(float(r["longitud"]), 7),
                round(float(base[0]), 7),
                round(float(base[1]), 7),
            )
        except Exception:
            return None

    def _texto_distancia(self, r, base):
        clave = self._clave_distancia(r, base)
        if clave is None:
            return "—"
        dato = self._distancias_principales.get(clave)
        if dato is None:
            return "..."
        metros = dato.get("m")
        if metros is None:
            return "—"
        prefijo = "≈ " if dato.get("estimado_local") else ""
        return "%s%.1f km" % (prefijo, float(metros) / 1000.0)

    def _texto_ruta_tabla(self, r):
        if r.get("ruta_id") is None:
            return "—"
        partes = []
        bloque = str(r.get("ruta_bloque") or "").strip()
        if bloque:
            partes.append(bloque)
        if r.get("ruta_viaje"):
            partes.append("V%s" % r.get("ruta_viaje"))
        if r.get("ruta_orden"):
            partes.append("P%s" % r.get("ruta_orden"))
        return " · ".join(partes) or ("R%s" % r.get("ruta_id"))

    def _limpiar_datos_modulo(self):
        if self._calculando_ruta:
            messagebox.showwarning(
                "Operación en curso",
                "Espera a que termine el cálculo antes de limpiar los datos.",
                parent=self.winfo_toplevel())
            return
        if (self._asig_win is not None or self._auto_win is not None
                or self._bultos_post_win is not None):
            messagebox.showwarning(
                "Cierre las ventanas",
                "Cierra las ventanas de asignación antes de limpiar los datos.",
                parent=self.winfo_toplevel())
            return
        if not messagebox.askyesno(
                "Limpiar datos del módulo",
                "Se eliminarán TODOS los datos operativos del módulo:\n"
                "pedidos, detalle, ubicaciones, geocache, importaciones, "
                "eventos, posiciones, rutas, paradas y cambios.\n\n"
                "Se conservarán la tienda principal, la configuración y los "
                "perfiles de las unidades.\n\n"
                "Se guardará un respaldo JSON antes de borrar. "
                "¿Continuar?",
                parent=self.winfo_toplevel()):
            return
        try:
            res = db.limpiar_datos_despacho(usuario=self.usuario_activo)
        except Exception as e:
            messagebox.showerror(
                "No se pudo limpiar", str(e),
                parent=self.winfo_toplevel())
            return
        self._distancias_principales.clear()
        self.cargar_datos()
        total = sum(int(v or 0) for v in (res.get("eliminados") or {}).values())
        mensaje = (
            "Datos operativos eliminados (%d fila(s) en las tablas del módulo).\n\n"
            "Respaldo guardado en:\n%s" % (total, res.get("respaldo") or ""))
        try:
            self.lbl_estado.configure(
                text="Datos del módulo eliminados. Respaldo guardado.",
                text_color="#1e7c2b")
        except Exception:
            pass
        try:
            registrar_auditoria(
                self.usuario_activo, "Planificación de Despacho",
                "Limpió los datos operativos del módulo. Respaldo: %s"
                % res.get("respaldo"))
        except Exception:
            pass
        messagebox.showinfo("Datos eliminados", mensaje,
                            parent=self.winfo_toplevel())

    def _solicitar_distancias_principales(self, base, faltantes):
        """Calcula en segundo plano la distancia de manejo tienda → pedido."""
        if not faltantes or self._calculando_distancias or base is None:
            return
        self._calculando_distancias = True

        def tarea(estado):
            estado["matriz"] = google_maps.matriz_rutas(
                [base], [(lat, lng) for _clave, lat, lng in faltantes])

        def terminar(estado):
            self._calculando_distancias = False
            if estado.get("error"):
                for clave, _lat, _lng in faltantes:
                    self._distancias_principales[clave] = {"m": None}
            else:
                matriz = estado.get("matriz") or []
                fila = matriz[0] if matriz else []
                for i, (clave, _lat, _lng) in enumerate(faltantes):
                    celda = fila[i] if i < len(fila) else None
                    self._distancias_principales[clave] = {
                        "m": (celda or {}).get("distance_m"),
                        "s": (celda or {}).get("duration_sec"),
                        "estimado_local": bool(
                            (celda or {}).get("estimado_local")),
                    }
            base_actual = self._coords_punto_principal()
            for iid, r in list(self._filas_por_iid.items()):
                try:
                    if self.tabla.exists(iid):
                        self.tabla.set(
                            iid, "dist_principal",
                            self._texto_distancia(r, base_actual))
                except Exception:
                    pass
            if self._orden_principal_columna == "dist_principal":
                try:
                    self.cargar_datos()
                except Exception:
                    pass
            # Si mientras tanto aparecieron pedidos nuevos, programar solo
            # los que aún no tienen distancia; nunca repetir los ya cacheados.
            try:
                restantes = []
                vistos = set()
                for iid, r in self._filas_por_iid.items():
                    clave = self._clave_distancia(r, base_actual)
                    if (clave is not None
                            and clave not in self._distancias_principales
                            and clave not in vistos):
                        vistos.add(clave)
                        restantes.append((clave, float(r["latitud"]),
                                          float(r["longitud"])))
                if restantes:
                    self._solicitar_distancias_principales(base_actual, restantes)
            except Exception:
                pass

        ejecutar_en_hilo(
            self.parent_frame, tarea, al_terminar=terminar)

    def _tabla_columna_foto(self):
        try:
            columnas = list(self.tabla["columns"])
            return "#%d" % (columnas.index("foto") + 1)
        except Exception:
            return "#12"

    def _texto_orden_principal(self, valor):
        import unicodedata
        texto = unicodedata.normalize("NFKD", str(valor or ""))
        texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
        return " ".join(texto.casefold().split())

    def _clave_orden_principal(self, r, base_dist):
        columna = self._orden_principal_columna
        if columna == "numero":
            numero = str(r.get("numero_pedido") or "")
            return ((0, int(numero)) if numero.isdigit()
                    else (1, self._texto_orden_principal(numero)))
        if columna == "fecha":
            return str(r.get("fecha_entrega") or "")
        if columna == "hora":
            hora = _hora_visible(r.get("hora_comprometida"))
            return hora if hora and hora != "—" else "99:99"
        if columna in ("cliente", "distrito", "direccion", "estado"):
            return self._texto_orden_principal(r.get(columna))
        if columna == "contacto":
            return self._texto_orden_principal(_contacto(r))
        if columna in ("lineas", "unidades", "bultos"):
            try:
                return float(r.get(columna) or 0)
            except Exception:
                return 0.0
        if columna == "dist_principal":
            clave = self._clave_distancia(r, base_dist)
            dato = (self._distancias_principales.get(clave)
                    if clave is not None else None)
            metros = (dato or {}).get("m")
            return (1, 0.0) if metros is None else (0, float(metros))
        if columna == "movil":
            texto = str(r.get("placa") or "")
            tipo = str(r.get("tipo_unidad") or "")
            if texto and tipo:
                texto += " · " + tipo.capitalize()
            if not texto:
                texto = " ".join(x for x in (
                    r.get("marca"), r.get("modelo")) if x)
            return self._texto_orden_principal(texto)
        if columna == "ruta":
            return self._texto_orden_principal(self._texto_ruta_tabla(r))
        if columna == "foto":
            return (1 if str(r.get("id")) in self._foto_evento_por_pedido
                    else 0)
        return 0

    def _actualizar_encabezados_principal(self):
        for clave, titulo in self._titulos_columnas_principal.items():
            marca = ""
            if clave == self._orden_principal_columna:
                marca = " ▼" if self._orden_principal_desc else " ▲"
            self.tabla.heading(clave, text=titulo + marca)

    def _ordenar_tabla_principal(self, columna):
        if self._orden_principal_columna == columna:
            self._orden_principal_desc = not self._orden_principal_desc
        else:
            self._orden_principal_columna = columna
            self._orden_principal_desc = False
        self._actualizar_encabezados_principal()
        self.cargar_datos(solo_busqueda=True)

    def _cerrar_combo_inline(self):
        if self._combo_inline is None:
            return
        try:
            if self._combo_inline.winfo_exists():
                self._combo_inline.destroy()
        except Exception:
            pass
        self._combo_inline = None

    def _click_tabla(self, evento):
        self._cerrar_combo_inline()
        try:
            region = self.tabla.identify_region(evento.x, evento.y)
            if region != "cell":
                return
            fila = self.tabla.identify_row(evento.y)
            columna = self.tabla.identify_column(evento.x)
            if fila and columna == self._tabla_columna_foto():
                self.tabla.selection_set(fila)
                self._ver_foto_pedido(fila)
                return
            if fila and columna == self._tabla_columna_bultos():
                self.tabla.selection_set(fila)
                self.parent_frame.after(50, lambda r=fila: self._abrir_combo_bultos(r))
                return
            if fila and columna == self._tabla_columna_movil():
                self.tabla.selection_set(fila)
                self.parent_frame.after(50, lambda r=fila: self._abrir_combo_movil(r))
        except Exception:
            pass

    def _doble_click_tabla(self, evento):
        try:
            columna = self.tabla.identify_column(evento.x)
            fila = self.tabla.identify_row(evento.y)
            if fila and columna == self._tabla_columna_foto():
                self.tabla.selection_set(fila)
                self._ver_foto_pedido(fila)
                return "break"
            if fila and columna == self._tabla_columna_bultos():
                self._abrir_combo_bultos(fila)
                return "break"
            if fila and columna == self._tabla_columna_movil():
                self._abrir_combo_movil(fila)
                return "break"
        except Exception:
            pass
        self.abrir_detalle()

    def _menu_contextual_pedido(self, evento):
        try:
            fila = self.tabla.identify_row(evento.y)
            if not fila:
                return
            self.tabla.selection_set(fila)
            self.tabla.focus(fila)
            self._cerrar_combo_inline()
            p = self._filas_por_iid.get(fila) or {}
            estado = str(p.get("estado") or "").strip()
            menu = tk.Menu(self.tabla, tearoff=0)
            menu.add_command(
                label="👁 Ver contenido de pedido",
                command=self.abrir_detalle)
            if _direccion_visible_pedido(p):
                menu.add_command(
                    label="🔎 Buscar dirección en Google Maps",
                    command=lambda f=fila: self._buscar_direccion_en_google(f))
            if _direccion_es_complementada(p):
                menu.add_command(
                    label="📄 Ver dirección original",
                    command=lambda f=fila: self._ver_direccion_original(f))
            try:
                fecha_ticket = datetime.strptime(
                    str(p.get("fecha_entrega") or "")[:10],
                    "%Y-%m-%d").date()
            except Exception:
                fecha_ticket = None
            if fecha_ticket is not None and fecha_ticket < datetime.now().date():
                if estado in ("Entregado", "Cancelado"):
                    menu.add_command(
                        label="No se puede pasar a hoy: pedido ya %s"
                              % estado.lower(),
                        state="disabled")
                else:
                    menu.add_command(
                        label="📅 Pasar este ticket al día de hoy",
                        command=lambda f=fila: self._mover_pedido_a_hoy(f))
            menu.add_separator()
            if p.get("id_vehiculo") is not None:
                menu.add_command(
                    label="Para cancelar, primero quite la asignación",
                    state="disabled")
            elif estado == "Cancelado":
                menu.add_command(label="Pedido ya cancelado", state="disabled")
            elif estado == "Entregado":
                menu.add_command(label="Pedido ya entregado", state="disabled")
            else:
                menu.add_command(
                    label="🚫 Cancelar pedido",
                    command=lambda f=fila: self._cancelar_pedido(f))
            try:
                menu.tk_popup(evento.x_root, evento.y_root)
            finally:
                try:
                    menu.grab_release()
                except Exception:
                    pass
        except Exception:
            pass

    def _ver_direccion_original(self, fila):
        p = self._filas_por_iid.get(fila) or {}
        if not p:
            return
        original = str(p.get("direccion") or "").strip()
        completada = _direccion_completada_pedido(p)
        texto = "Dirección original registrada:\n\n%s" % (original or "—")
        if completada:
            texto += ("\n\nDirección completada que usa el sistema:\n\n%s"
                      % completada)
        messagebox.showinfo(
            "Dirección original", texto,
            parent=self.winfo_toplevel())

    def _buscar_direccion_en_google(self, fila):
        p = self._filas_por_iid.get(fila) or {}
        if not p:
            return
        direccion = _direccion_visible_pedido(p)
        if not direccion:
            messagebox.showwarning(
                "Google Maps", "El pedido no tiene una dirección para buscar.",
                parent=self.winfo_toplevel())
            return
        self._abrir_en_google_maps(
            direccion=direccion,
            distrito=str(p.get("distrito") or ""),
            usar_coords=False)

    def _mover_pedido_a_hoy(self, fila):
        """Pasa un ticket de un día anterior al día actual y lo libera."""
        if getattr(self, "_calculando_ruta", False):
            messagebox.showwarning(
                "Operación en curso",
                "Espera a que termine la operación actual antes de mover un ticket.",
                parent=self.winfo_toplevel())
            return
        p = self._filas_por_iid.get(fila) or {}
        if not p:
            return
        try:
            id_pedido = int(p.get("id"))
        except Exception:
            messagebox.showerror(
                "Pasar ticket a hoy", "No se pudo identificar el pedido.",
                parent=self.winfo_toplevel())
            return
        numero = str(p.get("numero_pedido") or id_pedido)
        estado = str(p.get("estado") or "").strip()
        if estado in ("Entregado", "Cancelado"):
            messagebox.showwarning(
                "Pasar ticket a hoy",
                "El pedido %s está en estado %s y no se puede pasar."
                % (numero, estado),
                parent=self.winfo_toplevel())
            return
        try:
            fecha_actual = datetime.strptime(
                str(p.get("fecha_entrega") or "")[:10], "%Y-%m-%d").date()
        except Exception:
            messagebox.showerror(
                "Pasar ticket a hoy", "El pedido no tiene una fecha válida.",
                parent=self.winfo_toplevel())
            return
        hoy = datetime.now().date()
        if fecha_actual >= hoy:
            messagebox.showinfo(
                "Pasar ticket a hoy",
                "El pedido ya está en el día de hoy o en una fecha futura.",
                parent=self.winfo_toplevel())
            return
        tiene_ruta = p.get("ruta_id") is not None
        aviso_ruta = (
            "\nSe quitará de su ruta actual y se recalculará la ruta restante."
            if tiene_ruta else "")
        if p.get("id_vehiculo") is not None:
            aviso_movil = "\nQuedará sin móvil asignado."
        else:
            aviso_movil = ""
        if not messagebox.askyesno(
                "Pasar ticket al día de hoy",
                "¿Pasar el pedido %s del %s al %s?%s%s\n\n"
                "Quedará en estado Importado y se conservarán sus %d bulto(s).\n\n"
                "La App solo muestra pedidos de hoy asignados y con bultos; "
                "para verlo allí, vuelve a asignarlo hoy."
                % (numero, _fecha_visible(fecha_actual), _fecha_visible(hoy),
                   aviso_ruta, aviso_movil, int(p.get("bultos") or 0)),
                parent=self.winfo_toplevel()):
            return
        self._calculando_ruta = True
        try:
            self.btn_quitar_ruta.configure(state="disabled")
        except Exception:
            pass
        self.lbl_estado.configure(
            text="⏳ Pasando el pedido %s al día de hoy..." % numero,
            text_color="#1f538d")

        def tarea(estado_tarea):
            if tiene_ruta:
                estado_tarea["retiro"] = quitar_pedido.quitar_pedido_de_ruta(
                    id_pedido, usuario=self.usuario_activo)
            estado_tarea["movido"] = db.mover_pedido_a_fecha(
                id_pedido, hoy, usuario=self.usuario_activo)

        def terminar(estado_tarea):
            self._calculando_ruta = False
            try:
                self.btn_quitar_ruta.configure(state="normal")
            except Exception:
                pass
            self.cargar_datos()
            if estado_tarea.get("error"):
                messagebox.showerror(
                    "No se pudo pasar el ticket",
                    str(estado_tarea["error"]),
                    parent=self.winfo_toplevel())
                return
            res = estado_tarea.get("movido") or {}
            retiro = estado_tarea.get("retiro") or {}
            texto = (
                "Pedido %s pasado al %s. Quedó sin móvil y sin ruta, en estado "
                "Importado; se conservaron %d bulto(s)."
                % (numero, _fecha_visible(hoy), int(res.get("bultos") or 0)))
            if retiro:
                if retiro.get("ruta_eliminada"):
                    texto += (
                        "\n\nLa ruta anterior quedó eliminada porque no tenía "
                        "más paradas.")
                else:
                    texto += (
                        "\n\nLa ruta anterior se recalculó; quedan %d parada(s)."
                        % int(retiro.get("paradas_restantes") or 0))
            if retiro.get("matriz_estimada"):
                texto += (
                    "\n\n⚠ La ruta restante se recalculó con una estimación "
                    "local Haversine; revísala antes de salir.")
            self.lbl_estado.configure(text=texto, text_color="#1e7c2b")
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho",
                    "Pasó el pedido %s del %s al %s; retiró móvil y ruta y "
                    "lo reactivó a Importado, conservando %d bulto(s)."
                    % (numero, _fecha_visible(fecha_actual),
                       _fecha_visible(hoy), int(res.get("bultos") or 0)))
            except Exception:
                pass
            messagebox.showinfo(
                "Ticket pasado al día de hoy", texto,
                parent=self.winfo_toplevel())

        ejecutar_en_hilo(
            self.winfo_toplevel(), tarea, al_terminar=terminar)

    def _cancelar_pedido(self, fila):
        p = self._filas_por_iid.get(fila) or {}
        if not p:
            return
        numero = str(p.get("numero_pedido") or "")
        if p.get("id_vehiculo") is not None:
            messagebox.showwarning(
                "Cancelar pedido",
                "El pedido %s tiene un móvil asignado. Primero quita la "
                "asignación antes de cancelarlo." % numero,
                parent=self.winfo_toplevel())
            return
        if not messagebox.askyesno(
                "Cancelar pedido",
                "¿Cancelar el pedido %s?\n\nCliente: %s\n\n"
                "El pedido se conservará con estado Cancelado y ya no "
                "entrará en asignaciones ni Autoasignar. ¿Continuar?" % (
                    numero,
                    p.get("cliente_nombre") or p.get("contacto_nombre") or "—"),
                parent=self.winfo_toplevel()):
            return
        try:
            resultado = db.cancelar_pedido_sin_asignar(
                int(p.get("id")), usuario=self.usuario_activo)
        except Exception as e:
            messagebox.showerror(
                "No se pudo cancelar el pedido", str(e),
                parent=self.winfo_toplevel())
            return
        if resultado.get("ya_cancelado"):
            messagebox.showinfo(
                "Cancelar pedido",
                "El pedido %s ya estaba cancelado." % numero,
                parent=self.winfo_toplevel())
            return
        try:
            registrar_auditoria(
                self.usuario_activo, "Planificación de Despacho",
                "Canceló el pedido sin asignar %s." % numero)
        except Exception:
            pass
        self.cargar_datos()
        try:
            self.lbl_estado.configure(
                text="Pedido %s cancelado." % numero, text_color="#1e7c2b")
        except Exception:
            pass
        messagebox.showinfo(
            "Pedido cancelado",
            "El pedido %s quedó con estado Cancelado." % numero,
            parent=self.winfo_toplevel())

    def _abrir_combo_bultos(self, fila):
        """Desplegable de bultos en la celda de la tabla principal."""
        try:
            bbox = self.tabla.bbox(fila, self._tabla_columna_bultos())
        except Exception:
            bbox = None
        if not bbox:
            return
        self._cerrar_combo_inline()
        actual = int((self._filas_por_iid.get(fila) or {}).get("bultos") or 0)
        valores = [str(i) for i in range(0, 100)]
        if actual > 99:
            valores.append(str(actual))
        combo = ttk.Combobox(
            self.tabla, values=valores, state="readonly",
            font=("Arial", 10, "bold"), height=12
        )
        combo.place(x=bbox[0], y=bbox[1], width=bbox[2], height=bbox[3])
        combo.set(str(actual))
        self._combo_inline = combo
        combo.bind("<<ComboboxSelected>>",
                   lambda _e, r=fila: self._combo_bultos_seleccionado(r))
        combo.bind("<Escape>", lambda _e: self._cerrar_combo_inline())
        try:
            combo.focus_set()
        except Exception:
            pass

    def _combo_bultos_seleccionado(self, fila):
        if self._combo_inline is None:
            return
        texto = self._combo_inline.get()
        self._cerrar_combo_inline()
        actual = self._filas_por_iid.get(fila) or {}
        try:
            n = int(str(texto).strip())
        except Exception:
            return
        if int(actual.get("bultos") or 0) == n:
            return
        try:
            db.actualizar_bultos_pedido(
                int(fila), n, usuario=self.usuario_activo)
        except Exception as e:
            messagebox.showerror(
                "No se pudo guardar los bultos", str(e),
                parent=self.winfo_toplevel())
            return
        actual["bultos"] = n
        try:
            self.tabla.set(fila, "bultos", str(n))
        except Exception:
            self.cargar_datos()
        if self._orden_principal_columna == "bultos":
            try:
                self.cargar_datos()
            except Exception:
                pass
        try:
            self.lbl_estado.configure(
                text="Bultos del pedido %s: %d" % (
                    actual.get("numero_pedido") or "", n),
                text_color="#1e7c2b")
        except Exception:
            pass

    def _abrir_combo_movil(self, fila):
        if not self._moviles_despacho:
            messagebox.showinfo(
                "Sin móviles de despacho",
                "No hay unidades habilitadas. Use «Unidades de despacho» "
                "y marque al menos una unidad Moto o Auto.",
                parent=self.winfo_toplevel())
            return
        try:
            bbox = self.tabla.bbox(fila, self._tabla_columna_movil())
        except Exception:
            bbox = None
        if not bbox:
            return
        self._cerrar_combo_inline()
        actual = self._filas_por_iid.get(fila) or {}
        label_actual = "Sin asignar"
        if actual.get("id_vehiculo") is not None:
            label_actual = self._id_movil_a_label.get(
                actual.get("id_vehiculo"),
                (actual.get("placa") or "Sin asignar"))
        valores = list(self._valores_movil_inline)
        if label_actual not in valores:
            valores.append(label_actual)
        combo = ttk.Combobox(
            self.tabla, values=valores, state="readonly",
            font=("Arial", 9), height=12
        )
        combo.place(x=bbox[0], y=bbox[1], width=bbox[2], height=bbox[3])
        combo.set(label_actual)
        self._combo_inline = combo
        combo.bind("<<ComboboxSelected>>",
                   lambda _e, r=fila: self._combo_movil_seleccionado(r))
        combo.bind("<Escape>", lambda _e: self._cerrar_combo_inline())
        try:
            combo.focus_set()
        except Exception:
            pass

    def _combo_movil_seleccionado(self, fila):
        if self._combo_inline is None:
            return
        etiqueta = self._combo_inline.get()
        self._cerrar_combo_inline()
        if etiqueta not in self._label_movil_a_id:
            return
        actual = self._filas_por_iid.get(fila) or {}
        nuevo = self._label_movil_a_id.get(etiqueta)
        if actual.get("id_vehiculo") == nuevo:
            return
        if nuevo is None:
            self._guardar_asignacion([int(fila)], None)
        else:
            self._abrir_asignacion_con_ruta(
                [int(fila)], nuevo, etiqueta)

    def _guardar_asignacion(self, ids, id_vehiculo):
        try:
            n = db.asignar_vehiculo_a_pedidos(
                ids, id_vehiculo, usuario=self.usuario_activo)
            self.cargar_datos()
            if id_vehiculo is None:
                texto = "Se retiró la asignación de %d pedido(s)." % n
            else:
                etiqueta = self._id_movil_a_label.get(id_vehiculo, "la móvil")
                texto = "Se asignó %s a %d pedido(s)." % (etiqueta, n)
            self.lbl_estado.configure(text=texto, text_color="#27ae60")
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho", texto)
            except Exception:
                pass
        except Exception as e:
            messagebox.showerror("No se pudo asignar",
                                 "No se guardó la asignación:\n\n%s" % e,
                                 parent=self.winfo_toplevel())

    def _aplicar_asignacion_seleccionados(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showwarning(
                "Aviso", "Selecciona uno o varios pedidos en la tabla.",
                parent=self.winfo_toplevel())
            return
        etiqueta = self.cmb_bulk_movil.get()
        if etiqueta not in self._label_movil_a_id or etiqueta == "Sin asignar":
            messagebox.showwarning(
                "Aviso", "Selecciona una móvil en el desplegable.",
                parent=self.winfo_toplevel())
            return
        ids = []
        for iid in sel:
            try:
                ids.append(int(iid))
            except Exception:
                pass
        self._abrir_asignacion_con_ruta(
            ids, self._label_movil_a_id.get(etiqueta), etiqueta)

    def _abrir_asignacion_con_ruta(self, ids, id_vehiculo, etiqueta_movil):
        """Bultos -> una ruta optimizada -> aceptar -> guardar y enviar a la app."""
        if self._asig_win is not None:
            try:
                if self._asig_win.winfo_exists():
                    self._asig_win.deiconify()
                    self._asig_win.lift()
                    self._asig_win.focus_force()
                    return
            except Exception:
                pass
        try:
            ids = [int(x) for x in ids]
        except Exception:
            return
        if not ids:
            return
        try:
            filas_sel = [self._filas_por_iid.get(str(i)) or {} for i in ids]
        except Exception:
            filas_sel = []
        if len(filas_sel) != len(ids) or any(not f for f in filas_sel):
            messagebox.showwarning(
                "Aviso", "No se pudieron leer todos los pedidos seleccionados.",
                parent=self.winfo_toplevel())
            return
        estados_terminales = {"Entregado", "Cancelado", "Reprogramado",
                              "Entrega fallida"}
        for f in filas_sel:
            if str(f.get("estado") or "") in estados_terminales:
                messagebox.showwarning(
                    "No se puede planificar",
                    "El pedido %s está en estado %s."
                    % (f.get("numero_pedido"), f.get("estado")),
                    parent=self.winfo_toplevel())
                return
        try:
            datos = db.listar_pedidos_para_ruta(ids_pedido=ids)
        except Exception:
            datos = []
        if len(datos) != len(ids):
            messagebox.showwarning(
                "No se puede planificar",
                "No se encontraron todos los pedidos seleccionados o alguno "
                "ya fue entregado.",
                parent=self.winfo_toplevel())
            return
        fechas = {str(f.get("fecha_entrega")) for f in datos
                  if f.get("fecha_entrega") is not None}
        if len(fechas) != 1:
            messagebox.showwarning(
                "No se puede planificar",
                "Seleccione pedidos de una misma fecha de entrega. "
                "La ruta y sus tiempos se calculan para un solo día.",
                parent=self.winfo_toplevel())
            return
        fecha_obj = datos[0].get("fecha_entrega")
        sin_coord = [str(f.get("numero_pedido")) for f in datos
                     if f.get("latitud") is None or f.get("longitud") is None]
        if sin_coord:
            messagebox.showwarning(
                "Faltan coordenadas",
                "Estos pedidos no tienen coordenadas. Geodifíquelos primero:\n"
                + ", ".join(sin_coord),
                parent=self.winfo_toplevel())
            return
        base = None
        for punto in db.listar_puntos_partida():
            if punto.get("latitud") is None or punto.get("longitud") is None:
                continue
            if base is None or punto.get("es_principal"):
                base = punto
        if base is None:
            messagebox.showwarning(
                "Punto de partida",
                "No hay un punto de partida con coordenadas. "
                "Configúrelo en «Unidades de despacho».",
                parent=self.winfo_toplevel())
            return
        try:
            etiqueta_movil = str(etiqueta_movil or self._id_movil_a_label.get(
                int(id_vehiculo)) or "móvil")
        except Exception:
            etiqueta_movil = "móvil"

        win = ctk.CTkToplevel(self.winfo_toplevel())
        self._asig_win = win
        win.title("Asignar pedidos y planificar ruta")
        self._ajustar_ventana(win, 1120, 760, minimo_ancho=920, minimo_alto=600)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass

        def cerrar():
            if self._calculando_ruta:
                try:
                    if not messagebox.askyesno(
                            "Cálculo en curso",
                            "Se está calculando la ruta. ¿Cerrar la ventana?",
                            parent=win):
                        return
                except Exception:
                    return
                self._calculando_ruta = False
            self._asig_win = None
            try:
                if win.winfo_exists():
                    win.destroy()
            except Exception:
                pass

        win.protocol("WM_DELETE_WINDOW", cerrar)

        ctk.CTkLabel(
            win, text="🚚 ASIGNAR PEDIDOS Y PLANIFICAR RUTA",
            font=("Arial", 17, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="Móvil: %s  ·  %d pedido(s)  ·  Fecha: %s" % (
                etiqueta_movil, len(datos), _fecha_visible(fecha_obj)),
            font=("Arial", 11, "bold"), text_color="#4d5656"
        ).pack(anchor="w", padx=16, pady=(0, 2))
        ctk.CTkLabel(
            win,
            text="Ingrese la cantidad de BULTOS de cada pedido. La ruta se "
                 "calculará solo con los pedidos seleccionados. No se guardará "
                 "ni se enviará nada hasta que acepte la ruta propuesta.",
            font=("Arial", 10), text_color="#4d5656", justify="left",
            wraplength=1070
        ).pack(anchor="w", padx=16, pady=(0, 10))

        fase1 = ctk.CTkFrame(win, fg_color="transparent")
        fase1.pack(fill="both", expand=True, padx=14, pady=(0, 8))
        cont = ctk.CTkScrollableFrame(fase1, fg_color="#eef2f5", corner_radius=8)
        cont.pack(fill="both", expand=True)
        entradas = {}
        for r in datos:
            fila = ctk.CTkFrame(cont, fg_color="#ffffff", corner_radius=7)
            fila.pack(fill="x", padx=6, pady=3)
            ctk.CTkLabel(
                fila, text="Pedido %s" % (r.get("numero_pedido") or ""),
                width=145, font=("Arial", 11, "bold"), text_color="#1f538d"
            ).pack(side="left", padx=(12, 4), pady=7)
            ctk.CTkLabel(
                fila, text=str(r.get("cliente_nombre") or "")[:34],
                width=250, anchor="w", font=("Arial", 10)
            ).pack(side="left", padx=(0, 4), pady=7)
            ctk.CTkLabel(
                fila, text="%s  ·  %s" % (
                    r.get("distrito") or "",
                    _hora_visible(r.get("hora_comprometida"))),
                width=185, anchor="w", font=("Arial", 10),
                text_color="#6c757d"
            ).pack(side="left", padx=(0, 4), pady=7)
            ctk.CTkLabel(
                fila, text="Unid. %s" % r.get("unidades", ""),
                width=75, font=("Arial", 9), text_color="#6c757d"
            ).pack(side="left", padx=(0, 8), pady=7)
            ctk.CTkLabel(fila, text="Bultos:",
                         font=("Arial", 10), text_color="#4d5656"
                         ).pack(side="left", padx=(0, 4), pady=7)
            actual_bultos = int(r.get("bultos") or 0)
            opciones_bultos = [str(i) for i in range(0, 100)]
            if actual_bultos > 99:
                opciones_bultos.append(str(actual_bultos))
            ent = ctk.CTkOptionMenu(
                fila, values=opciones_bultos, width=86, height=32,
                font=("Arial", 12))
            ent.set(str(actual_bultos if actual_bultos > 0 else 1))
            ent.pack(side="left", padx=(0, 12), pady=5)
            entradas[int(r["id"])] = ent

        lbl_estado_local = ctk.CTkLabel(
            fase1, text="", font=("Arial", 10, "bold"), text_color="#1f538d"
        )
        lbl_estado_local.pack(anchor="w", padx=4, pady=(6, 2))
        pie1 = ctk.CTkFrame(win, fg_color="transparent")
        pie1.pack(fill="x", padx=16, pady=(0, 10))
        btn_calcular = ctk.CTkButton(
            pie1, text="🧭 Calcular ruta", width=170, height=34,
            font=("Arial", 11, "bold"), fg_color="#d35400",
            hover_color="#a04000")
        btn_calcular.pack(side="right")
        ctk.CTkButton(
            pie1, text="Cancelar", width=95, height=34,
            fg_color="#7f8c8d", hover_color="#5d6d7e", command=cerrar
        ).pack(side="right", padx=(0, 6))

        def mostrar_ruta(ruta, bultos):
            for w in win.winfo_children():
                try:
                    w.destroy()
                except Exception:
                    pass

            carga = int(ruta.get("carga_min") or 0)
            excede = (int(ruta.get("carga_seg") or 0) > 120 * 60
                      or carga > 120)
            ctk.CTkLabel(
                win, text="🗺 RUTA CALCULADA — %s" % etiqueta_movil,
                font=("Arial", 17, "bold"), text_color="#1f538d"
            ).pack(anchor="w", padx=16, pady=(12, 2))
            ctk.CTkLabel(
                win,
                text="%s  ·  Salida: %s  ·  Regreso aprox.: %s  ·  "
                     "Tiempo con carga: %s min  ·  Distancia: %.1f km" % (
                         _fecha_visible(ruta.get("fecha")),
                         ruta.get("salida") or "", ruta.get("regreso") or "",
                         carga, float(ruta.get("distancia_km") or 0)),
                font=("Arial", 11), text_color="#4d5656"
            ).pack(anchor="w", padx=16, pady=(0, 4))
            if ruta.get("matriz_estimada"):
                motivo_local = str(
                    ruta.get("motivo_estimacion") or "").strip()
                texto_local = (
                    "⚠ Tiempos estimados localmente con Haversine: no son "
                    "tiempos reales de OpenRouteService ni incluyen tráfico. "
                    "La ruta es solo referencial; revísala antes de usarla.")
                if motivo_local:
                    texto_local += " Motivo: " + motivo_local
                ctk.CTkLabel(
                    win, text=texto_local, font=("Arial", 10, "bold"),
                    text_color="#9a6700", justify="left", wraplength=1040
                ).pack(anchor="w", padx=16, pady=(0, 4))
            if excede:
                caja = ctk.CTkFrame(win, fg_color="#fff1f0", corner_radius=8,
                                    border_width=2, border_color="#c0392b")
                caja.pack(fill="x", padx=16, pady=(4, 8))
                ctk.CTkLabel(
                    caja,
                    text="⚠ ADVERTENCIA: la ruta supera las 2 horas con carga "
                         "(%d min). Los productos alimenticios no refrigerados "
                         "estarían demasiado tiempo en el vehículo.\n"
                         "Puede aceptarla igual o rechazarla." % carga,
                    font=("Arial", 11, "bold"), text_color="#c0392b",
                    justify="left", wraplength=1040
                ).pack(anchor="w", padx=12, pady=10)
            else:
                ctk.CTkLabel(
                    win,
                    text="✓ La ruta cumple el máximo de 120 min desde la salida "
                         "hasta terminar la última entrega.",
                    font=("Arial", 10, "bold"), text_color="#1e7c2b"
                ).pack(anchor="w", padx=16, pady=(0, 4))
            if (ruta.get("revisar") or 0) > 0:
                ctk.CTkLabel(
                    win,
                    text="⚠ %d dirección(es) están marcadas «revisar»; los "
                         "tiempos pueden variar." % int(ruta.get("revisar") or 0),
                    font=("Arial", 10, "bold"), text_color="#9a6700"
                ).pack(anchor="w", padx=16, pady=(0, 4))
            if (ruta.get("aproximadas") or 0) > 0:
                ctk.CTkLabel(
                    win,
                    text="⚠ %d dirección(es) tienen ubicación aproximada "
                         "(calle y distrito, sin número de puerta); los "
                         "tiempos pueden variar." %
                         int(ruta.get("aproximadas") or 0),
                    font=("Arial", 10, "bold"), text_color="#9a6700"
                ).pack(anchor="w", padx=16, pady=(0, 4))

            marco_tabla = tk.Frame(win, background="#ffffff")
            marco_tabla.pack(fill="both", expand=True, padx=14, pady=(4, 8))
            cols = ("n", "pedido", "cliente", "distrito", "bultos",
                    "hora_ref", "llega", "entrega", "viaje", "geo")
            titulos = ("#", "Pedido", "Cliente", "Distrito", "Bultos",
                       "Hora ref.", "Llega", "Entrega", "Viaje", "Ubicación")
            anchos = (34, 100, 250, 130, 65, 65, 60, 65, 56, 80)
            tree = ttk.Treeview(marco_tabla, columns=cols, show="headings",
                                height=min(len(ruta.get("paradas") or []), 16),
                                style="Despacho.Treeview")
            for c, t, a in zip(cols, titulos, anchos):
                tree.heading(c, text=t)
                tree.column(c, width=a, anchor="w",
                            stretch=(c in ("cliente", "distrito")))
            tree.tag_configure("revisar", background="#fff3cd",
                               foreground="#7a4b00")
            tree.tag_configure("ubicacion_aproximada", background="#fff3cd",
                               foreground="#7a4b00")
            sy = ttk.Scrollbar(marco_tabla, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=sy.set)
            tree.pack(side="left", fill="both", expand=True)
            sy.pack(side="right", fill="y")
            num_a_id = {str(p.get("numero_pedido")): int(p["id"]) for p in datos}
            for p in ruta.get("paradas") or []:
                idp = num_a_id.get(str(p.get("numero_pedido")))
                tree.insert("", tk.END, values=(
                    p.get("orden"), p.get("numero_pedido"),
                    str(p.get("cliente_nombre") or "")[:34],
                    str(p.get("distrito") or "")[:20],
                    bultos.get(idp, 0),
                    p.get("hora_cita"), p.get("llegada"),
                    p.get("inicio_entrega"), "%s min" % p.get("viaje_min"),
                    "Aprox." if p.get("aproximada") else (
                        "Revisar" if p.get("revisar") else "OK"),
                ), tags=(
                    ("ubicacion_aproximada",) if p.get("aproximada")
                    else (("revisar",) if p.get("revisar") else ())))

            pie = ctk.CTkFrame(win, fg_color="transparent")
            pie.pack(fill="x", padx=16, pady=(0, 10))
            ctk.CTkLabel(
                pie,
                text="Si acepta: se guardan móvil y bultos y la ruta queda "
                     "disponible para la app Android en su próximo refresco (30 s). "
                     "Si rechaza: no se guarda nada.",
                font=("Arial", 9, "italic"), text_color="#6c757d"
            ).pack(side="left")

            def aceptar():
                try:
                    resultado = db.guardar_asignacion_con_ruta(
                        ids, id_vehiculo, bultos, ruta,
                        usuario=self.usuario_activo)
                except Exception as e:
                    messagebox.showerror(
                        "No se pudo guardar la asignación",
                        "No se guardó la asignación ni la ruta:\n\n%s" % e,
                        parent=win)
                    return
                try:
                    self._asig_win = None
                    win.destroy()
                except Exception:
                    pass
                self.cargar_datos()
                mensaje = (
                    "Ruta #%s asignada a %s. Se verá en la app Android en su "
                    "próxima actualización (30 s)."
                    % (resultado.get("id_ruta"), etiqueta_movil))
                try:
                    self.lbl_estado.configure(text=mensaje, text_color="#1e7c2b")
                except Exception:
                    pass
                try:
                    registrar_auditoria(
                        self.usuario_activo, "Planificación de Despacho",
                        "Asignó %d pedido(s) a %s con ruta #%s; bultos %s; "
                        "carga %s min%s" % (
                            len(ids), etiqueta_movil, resultado.get("id_ruta"),
                            bultos, carga,
                            " (ACEPTÓ ADVERTENCIA >2h)" if excede else ""))
                except Exception:
                    pass
                if any(int(p.get("bultos") or 0) <= 0 for p in datos):
                    try:
                        self.parent_frame.after(
                            150,
                            lambda f=fecha_obj: self._abrir_bultos_post_auto(f))
                    except Exception:
                        pass

            def rechazar():
                self._asig_win = None
                try:
                    win.destroy()
                except Exception:
                    pass
                try:
                    self.lbl_estado.configure(
                        text="Ruta rechazada: no se asignó ni se envió nada.",
                        text_color="#c0392b")
                except Exception:
                    pass

            ctk.CTkButton(
                pie,
                text="Aceptar y asignar igual" if excede else "Asignar y enviar a la app",
                width=230 if excede else 220, height=36,
                font=("Arial", 11, "bold"),
                fg_color="#c0392b" if excede else "#27ae60",
                hover_color="#922b21" if excede else "#1e8449",
                command=aceptar
            ).pack(side="right")
            ctk.CTkButton(
                pie, text="Rechazar" if excede else "Cancelar",
                width=105, height=36,
                fg_color="#7f8c8d", hover_color="#5d6d7e",
                command=rechazar if excede else cerrar
            ).pack(side="right", padx=(0, 6))

        def calcular():
            if self._calculando_ruta:
                return
            bultos = {}
            for r in datos:
                txt = entradas[int(r["id"])].get().strip()
                try:
                    n = int(txt)
                except Exception:
                    n = -1
                if n < 0:
                    messagebox.showwarning(
                        "Bultos",
                        "Escriba un número entero de bultos para el pedido %s."
                        % r.get("numero_pedido"),
                        parent=win)
                    entradas[int(r["id"])].focus_set()
                    return
                bultos[int(r["id"])] = n
            self._calculando_ruta = True
            try:
                btn_calcular.configure(state="disabled")
            except Exception:
                pass
            lbl_estado_local.configure(
                text="⏳ Consultando tiempos con OpenRouteService y optimizando la ruta...",
                text_color="#1f538d")
            trafico = rutas.hora_para_trafico(fecha_obj, datos)
            try:
                # Para hoy se sale desde ahora (redondeado a 5 min); para una
                # fecha futura/pasada se usa el inicio de la jornada 08:00.
                if isinstance(fecha_obj, datetime):
                    fdia = fecha_obj.date()
                elif hasattr(fecha_obj, "year"):
                    fdia = fecha_obj
                else:
                    fdia = datetime.strptime(str(fecha_obj)[:10], "%Y-%m-%d").date()
                if fdia == datetime.now().date():
                    ahora = datetime.now()
                    seg = ahora.hour * 3600 + ahora.minute * 60 + ahora.second
                    salida_inicial = max(8 * 3600, ((seg + 299) // 300) * 300)
                else:
                    salida_inicial = 8 * 3600
            except Exception:
                salida_inicial = 8 * 3600

            def tarea(estado):
                estado["ruta"] = rutas.planificar_ruta(
                    base, datos, fecha=fecha_obj,
                    ventana_dia=(8 * 3600, 20 * 3600), servicio_min=5,
                    departure_time=trafico, max_carga_min=None,
                    salida_forzada=salida_inicial)

            def terminar(estado):
                self._calculando_ruta = False
                try:
                    if not win.winfo_exists():
                        return
                except Exception:
                    return
                try:
                    btn_calcular.configure(state="normal")
                except Exception:
                    pass
                if estado.get("error"):
                    try:
                        lbl_estado_local.configure(
                            text="No se pudo calcular la ruta: " + str(estado["error"]),
                            text_color="#c0392b")
                    except Exception:
                        pass
                    messagebox.showerror(
                        "No se pudo calcular la ruta",
                        str(estado["error"]), parent=win)
                    return
                mostrar_ruta(estado["ruta"], bultos)

            ejecutar_en_hilo(win, tarea, al_terminar=terminar)

        btn_calcular.configure(command=calcular)
        try:
            win.lift()
            win.focus_force()
        except Exception:
            pass

    def _abrir_autoasignacion(self, fecha_sel=None, auto_generar=False):
        """Asignación automática de todos los pendientes de una fecha."""
        if self._auto_win is not None:
            try:
                if self._auto_win.winfo_exists():
                    if not auto_generar:
                        self._auto_win.deiconify()
                        self._auto_win.lift()
                        self._auto_win.focus_force()
                        return
                    if self._calculando_ruta:
                        messagebox.showwarning(
                            "Cálculo en curso",
                            "Espera a que termine el cálculo de Autoasignar.",
                            parent=self.winfo_toplevel())
                        return
                    self._auto_win.destroy()
                    self._auto_win = None
            except Exception:
                pass
        excluidos = {"Entregado", "Cancelado", "Reprogramado",
                     "Entrega fallida", "En ruta"}
        try:
            todos = db.listar_pedidos(limite=2000)
        except Exception as e:
            messagebox.showerror("Autoasignación", str(e),
                                 parent=self.winfo_toplevel())
            return
        pendientes = [p for p in todos
                      if p.get("fecha_entrega")
                      and str(p.get("estado") or "") not in excluidos
                      and str(p.get("ubicacion_estado") or "").strip().lower()
                      in ("validada", "validada_aproximada")]
        if not pendientes:
            messagebox.showinfo(
                "Autoasignación",
                "No hay pedidos pendientes con ubicación validada para asignar.\n\n"
                "Primero corrige o valida las ubicaciones que están por revisar.",
                parent=self.winfo_toplevel())
            return
        fechas = sorted({str(p.get("fecha_entrega")) for p in pendientes})
        etiquetas = {}
        for f in fechas:
            try:
                etiquetas[f] = _fecha_visible(
                    datetime.strptime(f, "%Y-%m-%d").date())
            except Exception:
                etiquetas[f] = f
        hoy_iso = datetime.now().date().isoformat()
        if hoy_iso in fechas:
            fecha_inicial = hoy_iso
        else:
            futuras = [f for f in fechas if f >= hoy_iso]
            fecha_inicial = futuras[0] if futuras else fechas[0]
        if fecha_sel and str(fecha_sel) in fechas:
            fecha_inicial = str(fecha_sel)

        win = ctk.CTkToplevel(self.winfo_toplevel())
        self._auto_win = win
        win.title("Asignación automática de despacho")
        self._ajustar_ventana(win, 1200, 760, minimo_ancho=980, minimo_alto=620)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass

        def cerrar():
            if self._calculando_ruta:
                try:
                    if not messagebox.askyesno(
                            "Cálculo en curso",
                            "Se está generando la asignación automática. ¿Cerrar?",
                            parent=win):
                        return
                except Exception:
                    return
                self._calculando_ruta = False
            self._auto_win = None
            try:
                if win.winfo_exists():
                    win.destroy()
            except Exception:
                pass

        win.protocol("WM_DELETE_WINDOW", cerrar)

        ctk.CTkLabel(
            win, text="🤖 ASIGNACIÓN AUTOMÁTICA DE DESPACHO",
            font=("Arial", 17, "bold"), text_color="#1f7a8c"
        ).pack(anchor="w", padx=16, pady=(12, 3))
        ctk.CTkLabel(
            win,
            text="Solo se incluyen pedidos con ubicación validada; los que "
                 "están por revisar o sin validar no entran en la propuesta. "
                 "Divide todos los pedidos pendientes de la fecha en AM (hora "
                 "de referencia antes de las 12:00) y PM (desde las 12:00). "
                 "Agrupa por distrito: termina un distrito antes de mezclarlo "
                 "con otro; solo lo completa con otros distritos cuando ya no "
                 "quedan pedidos de ese distrito. Cada pedido se intenta "
                 "entregar entre 30 minutos antes y su hora comprometida "
                 "exacta. Los pedidos con la misma dirección y distrito salen "
                 "juntos; si el grupo tiene horas distintas, todos usan la "
                 "hora más tardía del grupo. Si con la ventana "
                 "horaria no se puede asignar a todos, se permite entregarlos "
                 "más tarde (nunca antes de los 30 minutos) y se avisa en la "
                 "propuesta. "
                 "Cada viaje "
                 "comienza por la parada más cercana a la central (menor "
                 "tiempo de viaje) y el resto del recorrido se optimiza por "
                 "tiempo. Cada viaje apunta a 120 minutos con carga y nunca "
                 "supera 150 minutos. Una unidad puede hacer varios viajes. "
                 "Las salidas se agrupan en tandas cada 30 minutos: en cada "
                 "tanda pueden salir a la vez todas las unidades disponibles "
                 "y la que regrese puede salir en la siguiente tanda. "
                 "No se usan las unidades marcadas como «No usar en "
                 "Autoasignar» para la fecha seleccionada. También se "
                 "respeta el máximo de pedidos por viaje configurado en "
                 "Unidades de despacho; si un grupo de misma dirección no cabe "
                 "junto en un viaje, no se divide y queda pendiente.\n"
                 "La autoasignación no exige bultos. Después de aplicarla se "
                 "abrirá la carga de bultos en el orden de las rutas; también "
                 "puedes cargarlos luego en la columna «Bultos».",
            font=("Arial", 10), text_color="#4d5656", justify="left",
            wraplength=1150
        ).pack(anchor="w", padx=16, pady=(0, 10))

        bar = ctk.CTkFrame(win, fg_color="transparent")
        bar.pack(fill="x", padx=16, pady=(0, 5))
        ctk.CTkLabel(bar, text="Fecha:", font=("Arial", 10, "bold")
                     ).pack(side="left")
        cmb_fecha = ctk.CTkOptionMenu(
            bar, values=[etiquetas[f] for f in fechas], width=130, height=32)
        cmb_fecha.set(etiquetas[fecha_inicial])
        cmb_fecha.pack(side="left", padx=(6, 14))
        lbl_unidades = ctk.CTkLabel(
            bar, text="", font=("Arial", 10), text_color="#4d5656")
        lbl_unidades.pack(side="left")
        excluidas_fecha = 0

        def actualizar_unidades_fecha():
            nonlocal excluidas_fecha
            fecha_sel = next((f for f, e in etiquetas.items()
                              if e == cmb_fecha.get()), "")
            try:
                disponibles = db.listar_moviles_despacho(fecha=fecha_sel)
            except Exception:
                disponibles = []
            excluidas_fecha = max(0, len(self._moviles_despacho) - len(disponibles))
            lbl_unidades.configure(
                text="Unidades disponibles para la fecha: %d   ·   Excluidas: %d"
                     % (len(disponibles), excluidas_fecha))

        cmb_fecha.configure(command=lambda _v=None: actualizar_unidades_fecha())
        actualizar_unidades_fecha()
        btn_generar = ctk.CTkButton(
            bar, text="⚙ Generar asignación automática", width=240, height=36,
            font=("Arial", 11, "bold"), fg_color="#1f7a8c",
            hover_color="#145e6d")
        btn_generar.pack(side="right")
        lbl_estado = ctk.CTkLabel(
            win, text="", font=("Arial", 10, "bold"), text_color="#1f538d")
        lbl_estado.pack(anchor="w", padx=16, pady=(2, 6))
        inicial = ctk.CTkLabel(
            win,
            text="Selecciona la fecha y pulsa «Generar asignación automática».\n\n"
                 "Se reasignarán todos los pedidos pendientes de esa fecha "
                 "(estado Importado y ubicación validada) entre las unidades "
                 "habilitadas. Los pedidos que estén por revisar no se "
                 "incluyen en la propuesta y quedarán sin asignación al "
                 "aplicarla. Se "
                 "reemplazarán las rutas y asignaciones actuales de esa fecha "
                 "solo cuando apliques la propuesta. Los bultos se cargan "
                 "después de aplicar; si ya había cantidades, se conservan.\n\n"
                 "La propuesta se muestra antes de aplicar; nada se modifica "
                 "hasta que la aceptes.",
            font=("Arial", 11), justify="left", text_color="#34495e",
            wraplength=1120
        )
        inicial.pack(anchor="w", padx=18, pady=14)

        def generar():
            if self._calculando_ruta:
                return
            etiqueta = cmb_fecha.get()
            fecha_iso = next((f for f, e in etiquetas.items()
                              if e == etiqueta), "")
            if not fecha_iso:
                messagebox.showwarning("Fecha", "Seleccione una fecha válida.",
                                       parent=win)
                return
            try:
                todos_hoy = db.listar_pedidos(limite=2000)
            except Exception as e:
                messagebox.showerror("Autoasignación", str(e), parent=win)
                return
            candidatos = [p for p in todos_hoy
                          if str(p.get("fecha_entrega")) == fecha_iso
                          and str(p.get("estado") or "") not in excluidos]
            pend = [p for p in candidatos
                    if str(p.get("ubicacion_estado") or "").strip().lower()
                    in ("validada", "validada_aproximada")]
            excluidos_ubicacion = len(candidatos) - len(pend)
            if not pend:
                messagebox.showinfo(
                    "Sin pedidos",
                    "No hay pedidos pendientes con ubicación validada para "
                    "esa fecha." +
                    (("\n\n%d pedido(s) están por revisar o sin validar."
                      % excluidos_ubicacion) if excluidos_ubicacion else ""),
                    parent=win)
                return
            ids = [int(p["id"]) for p in pend]
            datos = db.listar_pedidos_para_ruta(ids_pedido=ids)
            if len(datos) != len(ids):
                messagebox.showwarning(
                    "Autoasignación",
                    "No se encontraron todos los pedidos pendientes de esa fecha.",
                    parent=win)
                return
            sin_coord = [str(p.get("numero_pedido")) for p in datos
                         if p.get("latitud") is None or p.get("longitud") is None]
            if sin_coord:
                messagebox.showwarning(
                    "Faltan coordenadas",
                    "Geodifica primero estos pedidos: " + ", ".join(sin_coord[:15]),
                    parent=win)
                return
            unidades = db.listar_moviles_despacho(fecha=fecha_iso)
            if not unidades:
                messagebox.showwarning(
                    "Sin unidades",
                    "No hay unidades disponibles para despacho en esa fecha.\n\n"
                    "Revisa «Unidades de despacho»: las unidades marcadas "
                    "como «No usar en Autoasignar» no se consideran.",
                    parent=win)
                return
            excluidas_fecha = max(0, len(self._moviles_despacho) - len(unidades))
            base = None
            for punto in db.listar_puntos_partida():
                if punto.get("latitud") is None or punto.get("longitud") is None:
                    continue
                if base is None or punto.get("es_principal"):
                    base = punto
            if base is None:
                messagebox.showwarning(
                    "Punto de partida",
                    "No hay punto de partida con coordenadas.", parent=win)
                return
            am = sum(1 for p in datos
                     if autoasig._hora_pedido(p) < autoasig.CORTE_AM)
            pm = len(datos) - am
            actuales = sum(1 for p in datos if p.get("id_vehiculo") is not None)
            fecha_obj = datos[0].get("fecha_entrega")
            puntos_matriz = len(datos) + 1
            minutos_espera = google_maps.estimar_demora_matriz_minutos(
                puntos_matriz)
            aviso_cuota = ""
            if minutos_espera > 0:
                aviso_cuota = (
                    "\n\nOpenRouteService permite 40 solicitudes de matriz por minuto. "
                    "La matriz de %d puntos se dividirá en bloques de hasta 3,500 "
                    "pares; se respetará la cuota automáticamente y el cálculo "
                    "puede tardar aproximadamente %d minuto(s)."
                    % (puntos_matriz, minutos_espera))
            if not messagebox.askyesno(
                    "Asignación automática",
                    "Se reasignarán TODOS los %d pedidos pendientes del %s "
                    "con ubicación validada entre %d unidades disponibles.\n\n"
                    "Unidades excluidas para esta fecha: %d\n"
                    "AM: %d   ·   PM: %d\n"
                    "Excluidos por ubicación por revisar/sin validar: %d\n"
                    "Asignados actualmente en esa fecha: %d\n\n"
                    "Tandas de salida: cada %d minutos; pueden salir todas "
                    "las unidades disponibles a la vez.\n\n"
                    "Al aplicar la propuesta se reemplazarán las rutas y "
                    "asignaciones actuales de esta fecha. Después de aplicar "
                    "podrás cargar los bultos de cada pedido.%s\n\n¿Continuar?"
                    % (len(datos), etiqueta, len(unidades), excluidas_fecha,
                       am, pm,
                       excluidos_ubicacion, actuales,
                       autoasig.SEPARACION_SALIDAS_MIN, aviso_cuota),
                    parent=win):
                return

            self._calculando_ruta = True
            try:
                btn_generar.configure(state="disabled")
            except Exception:
                pass
            texto_calculo = (
                "⏳ Calculando matriz de tiempos y agrupando por distrito "
                "y dirección..."
                + (" Puede tardar aproximadamente %d minuto(s) por la "
                   "cuota de solicitudes; no cierres esta ventana."
                   % minutos_espera if minutos_espera > 0 else ""))
            lbl_estado.configure(text=texto_calculo, text_color="#1f538d")
            inicio_calculo = datetime.now()
            ultimo_avance = {"bloque": -1}

            def avance_autoasignacion(_estado):
                try:
                    if not win.winfo_exists():
                        return
                    segundos = int(
                        (datetime.now() - inicio_calculo).total_seconds())
                    bloque = segundos // 5
                    if bloque == ultimo_avance["bloque"]:
                        return
                    ultimo_avance["bloque"] = bloque
                    minutos, seg = divmod(segundos, 60)
                    lbl_estado.configure(
                        text=texto_calculo + " Tiempo transcurrido: %d:%02d."
                        % (minutos, seg))
                except Exception:
                    pass
            for w in win.winfo_children():
                if w is bar or w is lbl_estado:
                    continue
                try:
                    w.destroy()
                except Exception:
                    pass

            def tarea(estado):
                estado["res"] = autoasig.planificar_autoasignacion(
                    base, datos, unidades, fecha=fecha_obj,
                    ahora=datetime.now(), servicio_min=5,
                    departure_time=rutas.hora_para_trafico(fecha_obj, datos))

            def terminar(estado):
                self._calculando_ruta = False
                try:
                    if not win.winfo_exists():
                        return
                except Exception:
                    return
                try:
                    btn_generar.configure(state="normal")
                except Exception:
                    pass
                if estado.get("error"):
                    lbl_estado.configure(
                        text="No se pudo generar la asignación: " +
                             str(estado["error"]),
                        text_color="#c0392b")
                    messagebox.showerror(
                        "No se pudo autoasignar", str(estado["error"]),
                        parent=win)
                    return
                mostrar_propuesta(estado["res"], datos, fecha_obj)

            # El sondeo por defecto dura unos 10 minutos; la matriz puede
            # necesitar más por la cuota del motor de mapas. Se amplía con margen.
            max_intentos_auto = max(
                5000, (minutos_espera + 20) * 500)
            ejecutar_en_hilo(
                win, tarea, aplicar=avance_autoasignacion,
                al_terminar=terminar, max_intentos=max_intentos_auto)

        def mostrar_propuesta(res, datos, fecha_obj):
            for w in win.winfo_children():
                try:
                    w.destroy()
                except Exception:
                    pass
            rutas_res = res.get("rutas") or []
            sin_asignar = res.get("sin_asignar") or []
            ctk.CTkLabel(
                win, text="📋 PROPUESTA DE ASIGNACIÓN AUTOMÁTICA",
                font=("Arial", 16, "bold"), text_color="#1f7a8c"
            ).pack(anchor="w", padx=16, pady=(12, 3))
            ctk.CTkLabel(
                win,
                text="Fecha: %s   ·   Pedidos: %d   ·   AM: %d   ·   PM: %d   ·   "
                     "Asignados: %d   ·   Sin asignar: %d   ·   Viajes: %d" % (
                         _fecha_visible(res.get("fecha")), res.get("total_pedidos", 0),
                         res.get("bloques", {}).get("AM", 0),
                         res.get("bloques", {}).get("PM", 0),
                         res.get("asignados", 0), len(sin_asignar),
                         len(rutas_res)),
                font=("Arial", 11, "bold"), text_color="#34495e"
            ).pack(anchor="w", padx=16, pady=(0, 4))
            if not res.get("ventana_respetada", True):
                fuera = res.get("fuera_de_hora") or []
                ejemplos = []
                for x in fuera[:10]:
                    etiqueta = "tarde" if x.get("tipo") == "tarde" else "temprano"
                    ejemplos.append("%s (%s %d min)" % (
                        x.get("numero_pedido") or "", etiqueta,
                        int(x.get("minutos") or 0)))
                detalle_fuera = ""
                if ejemplos:
                    detalle_fuera = ": " + ", ".join(ejemplos)
                    if len(fuera) > len(ejemplos):
                        detalle_fuera += "…"
                ctk.CTkLabel(
                    win,
                    text="⚠ No se pudo cumplir la hora de todos los pedidos. "
                         "Se usó el respaldo con entrega más tarde para asignarlos; "
                         "%d quedaron fuera de la ventana de 30 min antes / "
                         "hora exacta%s. Revisa las horas antes de aplicar." % (
                             len(fuera), detalle_fuera),
                    font=("Arial", 10, "bold"), text_color="#a04000",
                    justify="left", wraplength=1140
                ).pack(anchor="w", padx=16, pady=(0, 4))
            if res.get("matriz_estimada"):
                motivo_local = str(
                    res.get("motivo_estimacion") or "").strip()
                texto_local = (
                    "⚠ Tiempos estimados localmente con Haversine porque el "
                    "motor de mapas no respondió. No son tiempos reales de "
                    "OpenRouteService ni incluyen tráfico; revisa la propuesta "
                    "antes de aplicarla.")
                if motivo_local:
                    texto_local += " Motivo: " + motivo_local
                ctk.CTkLabel(
                    win, text=texto_local, font=("Arial", 10, "bold"),
                    text_color="#9a6700", justify="left", wraplength=1140
                ).pack(anchor="w", padx=16, pady=(0, 4))
            exceden = sum(1 for r in rutas_res
                          if int(r.get("carga_min") or 0) > 120)
            ctk.CTkLabel(
                win,
                text="Cada viaje apunta a 120 min con carga; máximo permitido: "
                     "150 min. Viajes entre 121 y 150 min: %d. "
                     "Tandas de salida: cada %d min, varias unidades a la vez." % (
                         exceden, res.get("separacion_salidas_min") or 0),
                font=("Arial", 10), text_color="#a04000" if exceden else "#1e7c2b"
            ).pack(anchor="w", padx=16, pady=(0, 6))
            if sin_asignar:
                ctk.CTkLabel(
                    win,
                    text="⚠ Quedaron %d pedido(s) sin ruta: %s" % (
                        len(sin_asignar),
                        ", ".join(str(x.get("numero_pedido") or "")
                                  for x in sin_asignar[:20]) +
                        ("…" if len(sin_asignar) > 20 else "")),
                    font=("Arial", 10, "bold"), text_color="#c0392b",
                    justify="left", wraplength=1140
                ).pack(anchor="w", padx=16, pady=(0, 4))

            marco = tk.Frame(win, background="#ffffff")
            marco.pack(fill="both", expand=True, padx=14, pady=(2, 8))
            cols = ("bloque", "placa", "viaje", "salida", "regreso",
                    "carga", "km", "bultos", "paradas")
            titulos = ("Bloque", "Móvil", "Viaje", "Salida", "Regreso",
                       "Carga min", "Km", "Bultos", "Pedidos en secuencia")
            anchos = (58, 86, 50, 55, 58, 70, 55, 55, 500)
            tree = ttk.Treeview(marco, columns=cols, show="headings",
                                height=min(len(rutas_res), 18),
                                style="Despacho.Treeview")
            for c, t, a in zip(cols, titulos, anchos):
                tree.heading(c, text=t)
                tree.column(c, width=a, anchor="w",
                            stretch=(c == "paradas"))
            tree.tag_configure("excede", background="#fff3cd",
                               foreground="#7a4b00")
            sy = ttk.Scrollbar(marco, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=sy.set)
            tree.pack(side="left", fill="both", expand=True)
            sy.pack(side="right", fill="y")
            bultos_por_num = {str(p.get("numero_pedido")): int(p.get("bultos") or 0)
                              for p in datos}
            for r in rutas_res:
                paradas = r.get("paradas") or []
                secuencia = " → ".join(str(p.get("numero_pedido") or "")
                                      for p in paradas)
                total_b = sum(bultos_por_num.get(
                    str(p.get("numero_pedido")), 0) for p in paradas)
                tree.insert("", tk.END, values=(
                    r.get("bloque") or "", r.get("placa") or "",
                    r.get("viaje_num") or "", r.get("salida") or "",
                    r.get("regreso") or "", r.get("carga_min") or 0,
                    "%.1f" % float(r.get("distancia_km") or 0),
                    total_b, secuencia,
                ), tags=("excede",) if int(r.get("carga_min") or 0) > 120 else ())

            pie = ctk.CTkFrame(win, fg_color="transparent")
            pie.pack(fill="x", padx=16, pady=(0, 12))
            ctk.CTkLabel(
                pie,
                text="La propuesta no se ha guardado. Al aplicarla, los "
                     "pedidos sin ruta quedarán sin asignar. La app recibirá "
                     "la ruta en su próximo refresco de 30 s.",
                font=("Arial", 9, "italic"), text_color="#6c757d"
            ).pack(side="left")

            def aplicar():
                if not rutas_res:
                    return
                try:
                    out = db.guardar_asignacion_automatica(
                        fecha_obj, rutas_res, usuario=self.usuario_activo)
                except Exception as e:
                    messagebox.showerror(
                        "No se pudo aplicar la asignación",
                        "No se modificó nada:\n\n%s" % e, parent=win)
                    return
                self._auto_win = None
                try:
                    win.destroy()
                except Exception:
                    pass
                try:
                    fecha_asignada = (
                        fecha_obj.isoformat()[:10]
                        if hasattr(fecha_obj, "isoformat")
                        else str(fecha_obj)[:10])
                    if fecha_asignada:
                        self._filtro_fecha_iso = fecha_asignada
                        self._actualizar_opciones_filtro_fecha()
                except Exception:
                    pass
                self.cargar_datos()
                mensaje = (
                    "Asignación automática aplicada: %d pedido(s) en %d viaje(s); "
                    "%d quedaron sin ruta. La app los verá en hasta 30 s."
                    % (out.get("asignados", 0), out.get("viajes", 0),
                       out.get("pendientes_sin_ruta", 0)))
                try:
                    self.lbl_estado.configure(text=mensaje, text_color="#1e7c2b")
                except Exception:
                    pass
                try:
                    registrar_auditoria(
                        self.usuario_activo, "Planificación de Despacho",
                        "Asignación automática %s: %d pedidos, %d viajes, "
                        "%d sin ruta." % (
                            _fecha_visible(fecha_obj), out.get("asignados", 0),
                            out.get("viajes", 0), out.get("pendientes_sin_ruta", 0)))
                except Exception:
                    pass

            ctk.CTkButton(
                pie, text="Aplicar asignación", width=180, height=34,
                font=("Arial", 11, "bold"), fg_color="#27ae60",
                hover_color="#1e8449", command=aplicar,
                state="normal" if rutas_res else "disabled"
            ).pack(side="right")
            ctk.CTkButton(
                pie, text="Cancelar", width=95, height=34,
                fg_color="#7f8c8d", hover_color="#5d6d7e", command=cerrar
            ).pack(side="right", padx=(0, 6))

        btn_generar.configure(command=generar)
        if auto_generar:
            win.after(350, generar)
        try:
            win.lift()
            win.focus_force()
        except Exception:
            pass

    def _abrir_bultos_post_auto(self, fecha):
        """Carga de bultos posterior a la autoasignación, en orden de ruta."""
        if self._bultos_post_win is not None:
            try:
                if self._bultos_post_win.winfo_exists():
                    self._bultos_post_win.deiconify()
                    self._bultos_post_win.lift()
                    self._bultos_post_win.focus_force()
                    return
            except Exception:
                pass
        try:
            fecha_iso = (fecha.isoformat()[:10] if hasattr(fecha, "isoformat")
                         else str(fecha)[:10])
        except Exception:
            fecha_iso = str(fecha)[:10]
        excluidos = {"Entregado", "Cancelado", "Reprogramado",
                     "Entrega fallida"}
        filas = []
        for iid in self.tabla.get_children():
            r = self._filas_por_iid.get(iid)
            if not r or str(r.get("fecha_entrega")) != fecha_iso:
                continue
            if str(r.get("estado") or "") in excluidos:
                continue
            filas.append((iid, r))
        if not filas:
            messagebox.showinfo(
                "Cargar bultos",
                "No hay pedidos pendientes de esa fecha para cargar bultos.",
                parent=self.winfo_toplevel())
            return

        win = ctk.CTkToplevel(self.winfo_toplevel())
        self._bultos_post_win = win
        win.title("Cargar bultos después de autoasignar")
        self._ajustar_ventana(win, 1120, 720, minimo_ancho=900, minimo_alto=540)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass

        def cerrar():
            self._bultos_post_win = None
            try:
                if win.winfo_exists():
                    win.destroy()
            except Exception:
                pass

        win.protocol("WM_DELETE_WINDOW", cerrar)
        ctk.CTkLabel(
            win, text="📦 CARGAR BULTOS DESPUÉS DE LA AUTOASIGNACIÓN",
            font=("Arial", 17, "bold"), text_color="#1f7a8c"
        ).pack(anchor="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="Fecha: %s   ·   %d pedido(s). La autoasignación ya quedó "
                 "guardada; ahora carga los bultos en el mismo orden de las "
                 "rutas. Se guardan al pulsar «Guardar bultos». Si cierras, "
                 "puedes cargarlos después en la columna «Bultos»."
                 % (_fecha_visible(fecha), len(filas)),
            font=("Arial", 10), text_color="#4d5656", justify="left",
            wraplength=1070
        ).pack(anchor="w", padx=16, pady=(0, 6))

        scroll = ctk.CTkScrollableFrame(
            win, fg_color="#f8f9f9", label_text="")
        scroll.pack(fill="both", expand=True, padx=14, pady=(0, 6))
        cab = ctk.CTkFrame(scroll, fg_color="transparent")
        cab.pack(fill="x", padx=4, pady=(2, 4))
        for txt, ancho in (("Sec.", 34), ("Pedido", 100),
                           ("Cliente · distrito", 470), ("Ruta", 110),
                           ("Móvil", 92), ("Bultos", 68)):
            ctk.CTkLabel(
                cab, text=txt, font=("Arial", 9, "bold"),
                text_color="#5d6d7e", width=ancho, anchor="w"
            ).pack(side="left", padx=(0, 4))
        campos = []
        for n, (iid, r) in enumerate(filas, 1):
            fila = ctk.CTkFrame(scroll, fg_color="#ffffff", corner_radius=4)
            fila.pack(fill="x", padx=2, pady=1)
            ctk.CTkLabel(
                fila, text="%02d" % n, font=("Arial", 9),
                text_color="#6c757d", width=34, anchor="w"
            ).pack(side="left", padx=(2, 4))
            ctk.CTkLabel(
                fila, text=str(r.get("numero_pedido") or ""),
                font=("Arial", 9, "bold"), width=100, anchor="w"
            ).pack(side="left", padx=(0, 4))
            cliente = str(r.get("cliente_nombre") or "").strip()
            distrito = str(r.get("distrito") or "").strip()
            texto = cliente + (" · " + distrito if distrito else "")
            ctk.CTkLabel(
                fila, text=texto, font=("Arial", 9), width=470, anchor="w"
            ).pack(side="left", padx=(0, 4))
            ctk.CTkLabel(
                fila, text=self._texto_ruta_tabla(r), font=("Arial", 9),
                width=110, anchor="w"
            ).pack(side="left", padx=(0, 4))
            ctk.CTkLabel(
                fila, text=str(r.get("placa") or "—"), font=("Arial", 9),
                width=92, anchor="w"
            ).pack(side="left", padx=(0, 4))
            actual = int(r.get("bultos") or 0)
            valores = [str(i) for i in range(0, 100)]
            if actual > 99:
                valores.append(str(actual))
            combo = ttk.Combobox(
                fila, values=valores, state="readonly", width=5,
                font=("Arial", 9, "bold"))
            combo.set(str(actual))
            combo.pack(side="right", padx=(4, 10))
            campos.append((int(r["id"]), actual, combo))

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(0, 12))
        ctk.CTkLabel(
            pie,
            text="Los cambios se guardan solo al pulsar «Guardar bultos».",
            font=("Arial", 9, "italic"), text_color="#6c757d"
        ).pack(side="left")

        def guardar():
            cambios = {}
            for idp, actual, combo in campos:
                try:
                    n = int(str(combo.get()).strip())
                except Exception:
                    continue
                if n != actual:
                    cambios[idp] = n
            if not cambios:
                messagebox.showinfo(
                    "Bultos", "No cambiaste ninguna cantidad.", parent=win)
                return
            try:
                db.actualizar_bultos_varios(
                    cambios, usuario=self.usuario_activo)
            except Exception as e:
                messagebox.showerror(
                    "No se pudieron guardar los bultos", str(e), parent=win)
                return
            cerrar()
            self.cargar_datos()
            try:
                self.lbl_estado.configure(
                    text="Bultos guardados: %d pedido(s). La app los verá en "
                         "su próximo refresco de 30 s." % len(cambios),
                    text_color="#1e7c2b")
            except Exception:
                pass
            messagebox.showinfo(
                "Bultos guardados",
                "Se guardaron los bultos de %d pedido(s)." % len(cambios),
                parent=self.winfo_toplevel())

        ctk.CTkButton(
            pie, text="Guardar bultos", width=150, height=34,
            font=("Arial", 11, "bold"), fg_color="#27ae60",
            hover_color="#1e8449", command=guardar
        ).pack(side="right")
        ctk.CTkButton(
            pie, text="Omitir por ahora", width=130, height=34,
            fg_color="#7f8c8d", hover_color="#5d6d7e", command=cerrar
        ).pack(side="right", padx=(0, 6))
        try:
            win.lift()
            win.focus_force()
        except Exception:
            pass

    def _quitar_pedido_de_ruta(self):
        """Saca un pedido de su salida y recalcula la ruta restante."""
        if getattr(self, "_calculando_ruta", False):
            messagebox.showwarning(
                "Operación en curso",
                "Espera a que termine el cálculo actual antes de quitar pedidos.",
                parent=self.winfo_toplevel())
            return
        sel = self.tabla.selection()
        if not sel:
            messagebox.showwarning(
                "Quitar de ruta",
                "Selecciona un pedido en la tabla.", parent=self.winfo_toplevel())
            return
        if len(sel) > 1:
            messagebox.showwarning(
                "Quitar de ruta",
                "Selecciona un solo pedido para quitar de su salida.",
                parent=self.winfo_toplevel())
            return
        r = self._filas_por_iid.get(sel[0]) or {}
        if r.get("ruta_id") is None:
            messagebox.showinfo(
                "Quitar de ruta",
                "El pedido seleccionado no está en una ruta activa.",
                parent=self.winfo_toplevel())
            return
        estado_pedido = str(r.get("estado") or "")
        if estado_pedido in ("Entregado", "Cancelado", "Reprogramado",
                             "Entrega fallida"):
            messagebox.showwarning(
                "Quitar de ruta",
                "El pedido está en estado %s y no se puede modificar su ruta."
                % estado_pedido,
                parent=self.winfo_toplevel())
            return
        try:
            id_pedido = int(r["id"])
        except Exception:
            messagebox.showerror(
                "Quitar de ruta", "No se pudo identificar el pedido.",
                parent=self.winfo_toplevel())
            return
        placa = str(r.get("placa") or "la unidad")
        viaje = " · ".join(x for x in (
            str(r.get("ruta_bloque") or "").strip(),
            ("V%s" % r.get("ruta_viaje")) if r.get("ruta_viaje") else "",
        ) if x)
        etiqueta_ruta = placa + ((" · " + viaje) if viaje else "")
        aviso_extra = (
            "\n\nSe recalculará la ruta con las paradas restantes, manteniendo "
            "la misma hora de salida. Si no quedan paradas, la ruta se elimina."
        )
        if not messagebox.askyesno(
                "Quitar pedido de la ruta",
                "¿Quitar el pedido %s de la salida %s?\n\n"
                "La unidad saldrá sin este pedido y la APP recibirá la ruta "
                "corregida en el siguiente refresco.\n\n"
                "El pedido no se cancela: quedará sin móvil asignado.%s"
                % (r.get("numero_pedido") or id_pedido, etiqueta_ruta,
                   aviso_extra),
                parent=self.winfo_toplevel()):
            return
        self._calculando_ruta = True
        try:
            self.btn_quitar_ruta.configure(state="disabled")
        except Exception:
            pass
        self.lbl_estado.configure(
            text="⏳ Recalculando la ruta de %s sin el pedido %s..."
                 % (etiqueta_ruta, r.get("numero_pedido") or id_pedido),
            text_color="#1f538d")

        def tarea(estado):
            estado["res"] = quitar_pedido.quitar_pedido_de_ruta(
                id_pedido, usuario=self.usuario_activo)

        def terminar(estado):
            self._calculando_ruta = False
            try:
                self.btn_quitar_ruta.configure(state="normal")
            except Exception:
                pass
            if estado.get("error"):
                self.cargar_datos()
                messagebox.showerror(
                    "No se pudo quitar el pedido", str(estado["error"]),
                    parent=self.winfo_toplevel())
                return
            res = estado.get("res") or {}
            self.cargar_datos()
            if res.get("ruta_eliminada"):
                texto = (
                    "Pedido %s retirado. Era la única parada: la ruta %s "
                    "quedó eliminada." % (
                        res.get("numero_pedido") or id_pedido,
                        res.get("ruta") or etiqueta_ruta))
            else:
                texto = (
                    "Pedido %s retirado de %s. Ruta recalculada: %d parada(s), "
                    "salida %s, regreso %s." % (
                        res.get("numero_pedido") or id_pedido,
                        res.get("ruta") or etiqueta_ruta,
                        res.get("paradas_restantes") or 0,
                        res.get("salida") or "—", res.get("regreso") or "—"))
            if res.get("matriz_estimada"):
                texto += (
                    "\n\n⚠ La ruta restante se recalculó con una estimación "
                    "local Haversine porque el motor de mapas no respondió. "
                    "No son tiempos reales de OpenRouteService ni incluyen "
                    "tráfico; revísala antes de salir.")
            self.lbl_estado.configure(
                text=texto,
                text_color="#a04000" if res.get("matriz_estimada") else "#27ae60")
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho", texto)
            except Exception:
                pass
            messagebox.showinfo(
                "Pedido retirado de la ruta", texto,
                parent=self.winfo_toplevel())

        ejecutar_en_hilo(
            self.winfo_toplevel(), tarea, al_terminar=terminar)

    def _quitar_asignacion_seleccionados(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showwarning(
                "Aviso", "Selecciona uno o varios pedidos en la tabla.",
                parent=self.winfo_toplevel())
            return
        if len(sel) > 1:
            if not messagebox.askyesno(
                    "Confirmar",
                    "¿Retirar la móvil asignada a los %d pedidos seleccionados?" % len(sel),
                    parent=self.winfo_toplevel()):
                return
        ids = []
        for iid in sel:
            try:
                ids.append(int(iid))
            except Exception:
                pass
        self._guardar_asignacion(ids, None)

    def _abrir_config_unidades(self):
        unidades = db.listar_unidades_config()
        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("Unidades de despacho")
        win.geometry("1220x660")
        win.minsize(1040, 500)
        try:
            win.transient(self.winfo_toplevel())
            win.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(
            win, text="UNIDADES DE DESPACHO",
            font=("Arial", 16, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="La columna Despacho define la disponibilidad general de la "
                 "unidad para despacho. La columna No usar en Autoasignar "
                 "excluye la unidad solo para la fecha seleccionada: no se usa "
                 "en la próxima Autoasignación de esa fecha, pero sigue "
                 "disponible para asignación manual. Las unidades no operativas "
                 "no aparecen. Máx. pedidos/viaje limita cuántos pedidos puede "
                 "llevar cada viaje de la unidad; «Sin límite» no aplica tope.",
            font=("Arial", 10), text_color="#6c757d", justify="left",
            wraplength=1150
        ).pack(anchor="w", padx=16, pady=(0, 8))
        if not unidades:
            ctk.CTkLabel(win, text="No hay unidades operativas en la flota.",
                         text_color="#c0392b").pack(pady=30)
            ctk.CTkButton(win, text="Cerrar", command=win.destroy).pack()
            return

        hoy = datetime.now().date()
        fechas_candidatas = {hoy + timedelta(days=i) for i in range(-7, 31)}
        fechas_con_pedidos = set()
        asignadas_por_fecha = {}
        try:
            for p in db.listar_pedidos(limite=2000):
                fecha_txt = str(p.get("fecha_entrega") or "")[:10]
                if not fecha_txt:
                    continue
                try:
                    fecha_obj = datetime.strptime(fecha_txt, "%Y-%m-%d").date()
                except Exception:
                    continue
                fechas_candidatas.add(fecha_obj)
                fechas_con_pedidos.add(fecha_obj)
                if p.get("id_vehiculo") is not None:
                    asignadas_por_fecha.setdefault(fecha_txt, set()).add(
                        int(p.get("id_vehiculo")))
        except Exception:
            pass
        fechas = sorted(fechas_candidatas)
        fechas_map = {
            f.strftime("%d/%m/%Y"): f.isoformat() for f in fechas
        }
        if fechas_con_pedidos:
            futuras = [f for f in fechas_con_pedidos if f >= hoy]
            fecha_inicial = min(futuras) if futuras else max(fechas_con_pedidos)
        else:
            fecha_inicial = hoy
        if fecha_inicial not in fechas_candidatas:
            fechas_candidatas.add(fecha_inicial)
            fechas = sorted(fechas_candidatas)
            fechas_map = {
                f.strftime("%d/%m/%Y"): f.isoformat() for f in fechas
            }
        barra_fecha = ctk.CTkFrame(win, fg_color="transparent")
        barra_fecha.pack(fill="x", padx=20, pady=(0, 6))
        ctk.CTkLabel(barra_fecha, text="Fecha:", font=("Arial", 10, "bold")
                     ).pack(side="left")
        cmb_fecha = ctk.CTkOptionMenu(
            barra_fecha, values=list(fechas_map), width=150, height=30)
        cmb_fecha.pack(side="left", padx=(6, 14))
        cmb_fecha.set(fecha_inicial.strftime("%d/%m/%Y"))
        ctk.CTkLabel(
            barra_fecha,
            text="«No usar en Autoasignar» aplica solo a la fecha seleccionada.",
            font=("Arial", 9), text_color="#4d5656"
        ).pack(side="left")

        cab = ctk.CTkFrame(win, fg_color="transparent")
        cab.pack(fill="x", padx=20, pady=(0, 2))
        ctk.CTkLabel(cab, text="Despacho", width=76, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="No usar en Autoasignar", width=145,
                     font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Máx. pedidos/viaje", width=150,
                     font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Placa", width=100, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Tipo", width=90, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Marca / modelo", width=180, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Categoría", width=80, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Conductor", width=220, font=("Arial", 9, "bold")).pack(side="left")

        contenedor = ctk.CTkScrollableFrame(win, fg_color="transparent")
        contenedor.pack(fill="both", expand=True, padx=12, pady=(0, 8))
        variables = []
        opciones_max = ["Sin límite"] + [str(i) for i in range(1, 31)]
        for u in unidades:
            fila = ctk.CTkFrame(contenedor, fg_color="#f8f9fa", corner_radius=6,
                                border_width=1, border_color="#e0e0e0")
            fila.pack(fill="x", padx=4, pady=3)
            var = tk.BooleanVar(master=win, value=bool(u.get("disponible_despacho")))
            var_excluir = tk.BooleanVar(master=win, value=False)
            tipo_var = tk.StringVar(
                master=win,
                value="Moto" if str(u.get("tipo_unidad")).lower() == "moto" else "Auto")
            ctk.CTkCheckBox(fila, text="", variable=var, width=42).pack(
                side="left", padx=(10, 22), pady=8)
            celda_excluir = ctk.CTkFrame(
                fila, fg_color="transparent", width=145, height=38)
            celda_excluir.pack(side="left")
            celda_excluir.pack_propagate(False)
            ctk.CTkCheckBox(celda_excluir, text="", variable=var_excluir,
                            width=42).pack(side="left", pady=8)
            max_actual = int(u.get("max_pedidos_viaje") or 0)
            max_var = tk.StringVar(
                master=win,
                value=str(max_actual) if max_actual > 0 else "Sin límite")
            opciones_u = list(opciones_max)
            if max_var.get() not in opciones_u:
                opciones_u.append(max_var.get())
            ctk.CTkOptionMenu(
                fila, values=opciones_u, variable=max_var,
                width=132, height=26
            ).pack(side="left", padx=(0, 8))
            ctk.CTkLabel(fila, text=u.get("placa") or "", width=100,
                         font=("Arial", 10, "bold")).pack(side="left")
            ctk.CTkOptionMenu(fila, values=["Moto", "Auto"], variable=tipo_var,
                              width=85, height=26).pack(side="left", padx=(0, 6))
            marca_modelo = " ".join(x for x in (u.get("marca"), u.get("modelo")) if x)
            ctk.CTkLabel(fila, text=marca_modelo, width=180,
                         font=("Arial", 9), anchor="w").pack(side="left")
            ctk.CTkLabel(fila, text=u.get("categoria") or "", width=80,
                         font=("Arial", 9)).pack(side="left")
            ctk.CTkLabel(fila, text=u.get("conductor") or "—", width=220,
                         font=("Arial", 9), anchor="w").pack(side="left")
            variables.append((u, var, tipo_var, var_excluir, max_var))

        def fecha_actual():
            return fechas_map.get(cmb_fecha.get(), "")

        def cargar_exclusiones():
            ids = set()
            try:
                ids = set(db.listar_exclusiones_autoasignacion(fecha_actual()))
            except Exception:
                ids = set()
            for u, _v, _t, var_ex, _m in variables:
                try:
                    var_ex.set(int(u.get("id")) in ids)
                except Exception:
                    var_ex.set(False)

        def marcar_asignadas():
            ids = asignadas_por_fecha.get(fecha_actual(), set())
            for u, _v, _t, var_ex, _m in variables:
                try:
                    var_ex.set(int(u.get("id")) in ids)
                except Exception:
                    var_ex.set(False)

        cmb_fecha.configure(command=lambda _v=None: cargar_exclusiones())
        cargar_exclusiones()

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(0, 12))

        def seleccionar(valor):
            for _u, var, _t, _ex, _m in variables:
                var.set(valor)

        ctk.CTkButton(
            pie, text="Seleccionar todas", width=140, height=28,
            fg_color="#34495e", hover_color="#2c3e50",
            command=lambda: seleccionar(True)
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="Quitar todas", width=115, height=28,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=lambda: seleccionar(False)
        ).pack(side="left", padx=(6, 0))
        ctk.CTkButton(
            pie, text="Marcar asignadas del día", width=190, height=28,
            fg_color="#b9770e", hover_color="#935e0b",
            command=marcar_asignadas
        ).pack(side="left", padx=(8, 0))

        def recolectar_datos_unidades():
            datos = []
            excluidos = []
            for u, var, tipo_var, var_ex, var_max in variables:
                texto_max = str(var_max.get() or "").strip()
                try:
                    max_pedidos = 0 if texto_max == "Sin límite" else int(texto_max)
                except Exception:
                    max_pedidos = 0
                datos.append({
                    "id": u["id"],
                    "tipo_unidad": "moto" if tipo_var.get() == "Moto" else "auto",
                    "disponible_despacho": bool(var.get()),
                    "max_pedidos_viaje": max_pedidos,
                })
                if var_ex.get():
                    excluidos.append(int(u["id"]))
            return datos, excluidos

        def guardar():
            datos, excluidos = recolectar_datos_unidades()
            fecha_txt = fecha_actual()
            try:
                db.guardar_config_unidades(datos)
                db.guardar_exclusiones_autoasignacion(
                    fecha_txt, excluidos, usuario=self.usuario_activo)
                win.destroy()
                self.cargar_datos()
                try:
                    registrar_auditoria(
                        self.usuario_activo, "Planificación de Despacho",
                        "Actualizó las unidades de despacho (Moto/Auto). "
                        "Máximo de pedidos por viaje configurado. "
                        "No usar en Autoasignar el %s: %d unidad(es)."
                        % (cmb_fecha.get(), len(excluidos)))
                except Exception:
                    pass
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=win)

        def recalcular_todo():
            if not messagebox.askyesno(
                    "Recalcular todo",
                    "Se guardarán los cambios de unidades y se abrirá "
                    "Autoasignar para recalcular toda la fecha %s.\n\n"
                    "Se mostrará la propuesta antes de aplicar; nada se "
                    "modifica hasta que la aceptes.\n\n¿Continuar?"
                    % cmb_fecha.get(), parent=win):
                return
            datos, excluidos = recolectar_datos_unidades()
            fecha_txt = fecha_actual()
            try:
                db.guardar_config_unidades(datos)
                db.guardar_exclusiones_autoasignacion(
                    fecha_txt, excluidos, usuario=self.usuario_activo)
            except Exception as e:
                messagebox.showerror("No se pudo preparar el recálculo",
                                     str(e), parent=win)
                return
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho",
                    "Recalculó toda la fecha %s con los límites por viaje "
                    "configurados." % cmb_fecha.get())
            except Exception:
                pass
            win.destroy()
            self.cargar_datos()
            self._abrir_autoasignacion(
                fecha_sel=fecha_txt, auto_generar=True)

        ctk.CTkButton(
            pie, text="🔄 Recalcular todo", width=190, height=28,
            fg_color="#117a65", hover_color="#0e5f50",
            command=recalcular_todo
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            pie, text="💾 Guardar", width=120, height=30,
            fg_color="#27ae60", hover_color="#1e8449", command=guardar
        ).pack(side="right")
        ctk.CTkButton(
            pie, text="Cancelar", width=100, height=30,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=win.destroy
        ).pack(side="right", padx=(0, 6))
        try:
            win.focus_force()
        except Exception:
            pass

    def _mostrar_carga_por_movil(self):
        try:
            datos = db.contar_pedidos_por_movil()
            todos = db.listar_pedidos(limite=2000)
        except Exception as e:
            messagebox.showerror(
                "Pedidos por móvil", str(e), parent=self.winfo_toplevel())
            return
        asignados = [
            p for p in (todos or []) if p.get("id_vehiculo") is not None
        ]
        if not asignados:
            messagebox.showinfo(
                "Pedidos por móvil",
                "No hay pedidos asignados a móviles de despacho.",
                parent=self.winfo_toplevel())
            return
        def clave_orden(p):
            fecha = str(p.get("fecha_entrega") or "")
            es_ruta = p.get("ruta_id") is not None
            salida = _hora_visible(p.get("ruta_salida")) if es_ruta else ""
            return (
                fecha,
                salida if salida else "99:99",
                0 if es_ruta else 1,
                int(p.get("ruta_id") or 0) if es_ruta else 0,
                int(p.get("ruta_orden") or 0),
                str(p.get("numero_pedido") or ""),
            )

        asignados.sort(key=clave_orden)
        indice_orden_local = {
            str(p.get("id")): i for i, p in enumerate(asignados)
        }
        foto_por_pedido = {}
        try:
            for evento in db.listar_eventos_app(limite=2000):
                if (str(evento.get("tipo") or "") == "llegada"
                        and evento.get("tiene_foto")
                        and evento.get("id_pedido")):
                    foto_por_pedido.setdefault(
                        str(evento["id_pedido"]), int(evento["id"]))
        except Exception:
            foto_por_pedido = {}
        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("Pedidos por móvil")
        self._ajustar_ventana(win, 1080, 620, minimo_ancho=900, minimo_alto=480)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass
        ctk.CTkLabel(
            win, text="PEDIDOS ASIGNADOS POR MÓVIL",
            font=("Arial", 15, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=18, pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="Las unidades están agrupadas por viaje y ordenadas por hora "
                 "de salida. Haz clic en la celda de Bultos para elegir la "
                 "cantidad; se guarda al instante. La columna Entregado indica "
                 "si el pedido ya fue entregado y en Foto puedes ver la "
                 "evidencia de llegada. Usa la búsqueda para filtrar por "
                 "cualquier columna. Haz clic en un encabezado para ordenar "
                 "la tabla; un segundo clic invierte el orden. Clic derecho "
                 "en una fila para confirmar una entrega sin fotografía.",
            font=("Arial", 10), text_color="#4d5656",
            justify="left", wraplength=840
        ).pack(anchor="w", padx=18, pady=(0, 8))
        barra_busq = ctk.CTkFrame(win, fg_color="transparent")
        barra_busq.pack(fill="x", padx=18, pady=(0, 8))
        ctk.CTkLabel(
            barra_busq, text="Buscar:", font=("Arial", 10, "bold")
        ).pack(side="left")
        ent_buscar_local = ctk.CTkEntry(
            barra_busq, width=480, height=32,
            placeholder_text="Buscar en todas las columnas...")
        ent_buscar_local.pack(side="left", padx=(6, 8))
        ctk.CTkButton(
            barra_busq, text="Limpiar", width=85, height=30,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=lambda: limpiar_filtro_local()
        ).pack(side="left")
        var_solo_pendientes = tk.BooleanVar(master=win, value=False)
        ctk.CTkCheckBox(
            barra_busq, text="Solo pedidos por entregar",
            variable=var_solo_pendientes, font=("Arial", 10, "bold"),
            command=lambda: pintar()
        ).pack(side="left", padx=(12, 0))
        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=16, pady=(0, 8))
        tabla = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("salida", "movil", "ruta", "numero", "cliente", "bultos",
                     "entregado", "foto"),
            show="headings", height=14, selectmode="browse"
        )
        for clave, titulo_col, ancho, alin in (
            ("salida", "Salida", 70, "center"),
            ("movil", "Móvil", 125, "center"),
            ("ruta", "Ruta", 110, "center"),
            ("numero", "Nro Pedido", 95, "center"),
            ("cliente", "Cliente", 280, "w"),
            ("bultos", "Bultos", 80, "center"),
            ("entregado", "Entregado", 85, "center"),
            ("foto", "Foto", 85, "center"),
        ):
            tabla.heading(
                clave, text=titulo_col,
                command=lambda col=clave: ordenar_local(col))
            tabla.column(clave, width=ancho, anchor=alin, stretch=False)
        titulos_columnas_local = {
            clave: tabla.heading(clave, "text")
            for clave in tabla["columns"]
        }
        orden_local = {"columna": None, "desc": False}
        col_bultos = "#%d" % (list(tabla["columns"]).index("bultos") + 1)
        col_foto = "#%d" % (list(tabla["columns"]).index("foto") + 1)
        sy = ttk.Scrollbar(marco, orient="vertical", command=tabla.yview)
        tabla.configure(yscrollcommand=sy.set)
        tabla.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        colores_grupo = ("#cfe2f3", "#ffe599", "#d9ead3", "#ead1dc")
        for _indice_color, _color_grupo in enumerate(colores_grupo):
            tabla.tag_configure(
                "grupo_%d" % _indice_color, background=_color_grupo)

        por_iid = {str(p.get("id")): p for p in asignados}
        grupo_por_iid = {}
        grupo_anterior = object()
        grupo_indice = -1
        for p in asignados:
            id_pedido = str(p.get("id"))
            if p.get("ruta_id") is not None:
                grupo = ("ruta", p.get("fecha_entrega"), p.get("ruta_id"))
            else:
                grupo = ("sin_ruta", p.get("fecha_entrega"), p.get("id_vehiculo"))
            if grupo != grupo_anterior:
                grupo_anterior = grupo
                grupo_indice += 1
            grupo_por_iid[id_pedido] = grupo_indice

        lbl_resumen = ctk.CTkLabel(
            win, text="", font=("Arial", 10, "bold"), text_color="#1f538d"
        )
        lbl_resumen.pack(pady=(0, 8))

        import unicodedata

        def _norm_busqueda(valor):
            texto = unicodedata.normalize("NFKD", str(valor or ""))
            texto = "".join(ch for ch in texto if not unicodedata.combining(ch))
            return " ".join(texto.casefold().split())

        def valores_fila_local(p):
            id_pedido = str(p.get("id"))
            movil = str(p.get("placa") or "")
            if p.get("tipo_unidad"):
                movil = (movil + " · " +
                         str(p.get("tipo_unidad")).capitalize()).strip(" ·")
            return {
                "Salida": _hora_visible(p.get("ruta_salida")) or "—",
                "Móvil": movil,
                "Nro Pedido": str(p.get("numero_pedido") or ""),
                "Cliente": str(
                    p.get("cliente_nombre") or p.get("contacto_nombre") or ""),
                "Ruta": self._texto_ruta_tabla(p),
                "Bultos": str(int(p.get("bultos") or 0)),
                "Entregado": (
                    "Sí" if str(p.get("estado") or "").strip() == "Entregado"
                    else "No"),
                "Foto": ("Ver foto" if id_pedido in foto_por_pedido else "—"),
            }

        def _clave_orden_local(p, columna):
            valores = valores_fila_local(p)
            if columna == "salida":
                salida = _hora_visible(p.get("ruta_salida")) or ""
                return (str(p.get("fecha_entrega") or ""),
                        salida if salida and salida != "—" else "99:99")
            if columna == "movil":
                return _norm_busqueda(valores["Móvil"])
            if columna == "ruta":
                return _norm_busqueda(valores["Ruta"])
            if columna == "numero":
                numero = str(p.get("numero_pedido") or "")
                return ((0, int(numero)) if numero.isdigit()
                        else (1, _norm_busqueda(numero)))
            if columna == "cliente":
                return _norm_busqueda(valores["Cliente"])
            if columna == "bultos":
                return int(p.get("bultos") or 0)
            if columna == "entregado":
                return 1 if str(p.get("estado") or "").strip() == "Entregado" else 0
            if columna == "foto":
                return 1 if str(p.get("id")) in foto_por_pedido else 0
            return _norm_busqueda(valores.get(titulos_columnas_local.get(
                columna, columna), ""))

        def actualizar_encabezados_local():
            for columna, titulo in titulos_columnas_local.items():
                marca = ""
                if columna == orden_local.get("columna"):
                    marca = " ▼" if orden_local.get("desc") else " ▲"
                tabla.heading(columna, text=titulo + marca)

        def aplicar_orden_local():
            columna = orden_local.get("columna")
            if not columna:
                pintar()
                return
            asignados.sort(
                key=lambda p: (
                    _clave_orden_local(p, columna),
                    indice_orden_local.get(str(p.get("id")), 0),
                ),
                reverse=bool(orden_local.get("desc")),
            )
            pintar()

        def ordenar_local(columna):
            if orden_local.get("columna") == columna:
                orden_local["desc"] = not bool(orden_local.get("desc"))
            else:
                orden_local["columna"] = columna
                orden_local["desc"] = False
            actualizar_encabezados_local()
            aplicar_orden_local()

        def actualizar_resumen(mostrados=None):
            total_bultos = sum(int(p.get("bultos") or 0) for p in asignados)
            if mostrados is None:
                mostrados = len(asignados)
            lbl_resumen.configure(
                text="Mostrando: %d de %d pedidos   ·   Bultos: %d   ·   Sin asignar: %d"
                % (mostrados, len(asignados), total_bultos,
                   datos.get("sin_asignar") or 0))
            lbl_cantidad_movil.configure(
                text="Mostrando: %d pedido%s" % (
                    mostrados, "" if mostrados == 1 else "s")
            )

        combo_abierto = {"w": None}

        def cerrar_combo_local():
            w = combo_abierto.get("w")
            combo_abierto["w"] = None
            try:
                if w is not None and w.winfo_exists():
                    w.destroy()
            except Exception:
                pass

        def pintar():
            cerrar_combo_local()
            consulta = _norm_busqueda(ent_buscar_local.get())
            solo_pendientes = bool(var_solo_pendientes.get())
            tabla.delete(*tabla.get_children())
            mostrados = 0
            for p in asignados:
                iid = str(p.get("id"))
                valores = valores_fila_local(p)
                if (solo_pendientes and str(p.get("estado") or "").strip()
                        in ("Entregado", "Cancelado")):
                    continue
                if consulta:
                    texto = _norm_busqueda(" ".join(valores.values()))
                    if consulta not in texto:
                        continue
                tabla.insert(
                    "", "end", iid=iid,
                    tags=("grupo_%d" % (
                        grupo_por_iid.get(iid, 0) % len(colores_grupo)),),
                    values=(
                        valores["Salida"], valores["Móvil"], valores["Ruta"],
                        valores["Nro Pedido"], valores["Cliente"],
                        valores["Bultos"], valores["Entregado"],
                        valores["Foto"],
                    ))
                mostrados += 1
            try:
                tabla.yview_moveto(0.0)
            except Exception:
                pass
            actualizar_resumen(mostrados)

        def limpiar_filtro_local():
            ent_buscar_local.delete(0, "end")
            pintar()

        def guardar_bulto_local(iid):
            w = combo_abierto.get("w")
            if w is None:
                return
            texto = w.get()
            cerrar_combo_local()
            p = por_iid.get(iid)
            if not p:
                return
            try:
                n = int(str(texto).strip())
            except Exception:
                return
            if int(p.get("bultos") or 0) == n:
                return
            try:
                db.actualizar_bultos_pedido(
                    int(p.get("id")), n, usuario=self.usuario_activo)
            except Exception as e:
                messagebox.showerror(
                    "No se pudo guardar los bultos", str(e), parent=win)
                return
            p["bultos"] = n
            try:
                tabla.set(iid, "bultos", str(n))
            except Exception:
                pass
            principal = self._filas_por_iid.get(str(p.get("id")))
            if principal is not None:
                principal["bultos"] = n
                try:
                    self.tabla.set(str(p.get("id")), "bultos", str(n))
                except Exception:
                    pass
            if (ent_buscar_local.get().strip()
                    or orden_local.get("columna") == "bultos"):
                aplicar_orden_local()
            else:
                actualizar_resumen()
            try:
                self.lbl_estado.configure(
                    text="Bultos del pedido %s: %d" % (
                        p.get("numero_pedido") or "", n),
                    text_color="#1e7c2b")
            except Exception:
                pass

        def abrir_combo_local(iid):
            cerrar_combo_local()
            p = por_iid.get(iid)
            if not p:
                return
            try:
                bbox = tabla.bbox(iid, col_bultos)
            except Exception:
                bbox = None
            if not bbox:
                return
            actual = int(p.get("bultos") or 0)
            valores = [str(i) for i in range(0, 100)]
            if actual > 99:
                valores.append(str(actual))
            combo = ttk.Combobox(
                tabla, values=valores, state="readonly",
                font=("Arial", 10, "bold"), height=12)
            combo.place(
                x=bbox[0], y=bbox[1], width=max(bbox[2], 70), height=bbox[3])
            combo.set(str(actual))
            combo_abierto["w"] = combo
            combo.bind(
                "<<ComboboxSelected>>",
                lambda _e, i=iid: guardar_bulto_local(i))
            combo.bind("<Escape>", lambda _e: cerrar_combo_local())
            combo.bind("<Return>", lambda _e, i=iid: guardar_bulto_local(i))
            try:
                combo.focus_set()
            except Exception:
                pass

        def click_tabla(evento):
            try:
                iid = tabla.identify_row(evento.y)
                columa = tabla.identify_column(evento.x)
            except Exception:
                return
            if iid and columa == col_bultos:
                tabla.selection_set(iid)
                tabla.after(50, lambda i=iid: abrir_combo_local(i))
            elif iid and columa == col_foto:
                tabla.selection_set(iid)
                ver_foto_local(iid)
            else:
                cerrar_combo_local()

        def ver_foto_local(iid):
            cerrar_combo_local()
            id_evento = foto_por_pedido.get(iid)
            if not id_evento:
                messagebox.showinfo(
                    "Foto de llegada",
                    "Este pedido no tiene foto de llegada registrada.",
                    parent=win)
                return
            datos = db.obtener_foto_evento(id_evento)
            if not datos or not datos.get("foto_base64"):
                messagebox.showwarning(
                    "Foto de llegada",
                    "La foto ya no está disponible en Supabase.",
                    parent=win)
                return
            self._mostrar_visor_foto(datos, parent=win)

        def confirmar_entrega_local(iid):
            cerrar_combo_local()
            p = por_iid.get(iid)
            if not p:
                return
            estado = str(p.get("estado") or "").strip()
            numero = str(p.get("numero_pedido") or "")
            if estado == "Entregado":
                messagebox.showinfo(
                    "Confirmar entrega",
                    "El pedido %s ya está marcado como Entregado." % numero,
                    parent=win)
                return
            aviso = ""
            if estado == "Entrega fallida":
                aviso = ("El pedido estaba marcado como Entrega fallida. "
                         "Al confirmarlo quedará como Entregado.\n\n")
            if not messagebox.askyesno(
                    "Confirmar entrega sin fotografía",
                    "¿Confirmar la entrega del pedido %s?\n\n"
                    "Cliente: %s\nMóvil: %s\n\n%s"
                    "Se marcará como Entregado SIN fotografía y quedará "
                    "registrado en Seguimiento. ¿Continuar?" % (
                        numero,
                        p.get("cliente_nombre") or "—",
                        p.get("placa") or "—",
                        aviso),
                    parent=win):
                return
            try:
                resultado = db.confirmar_entrega_manual_sin_foto(
                    int(p.get("id")), usuario=self.usuario_activo)
            except Exception as e:
                messagebox.showerror(
                    "No se pudo confirmar la entrega", str(e), parent=win)
                return
            if resultado.get("ya_entregado"):
                messagebox.showinfo(
                    "Confirmar entrega",
                    "El pedido %s ya estaba marcado como Entregado." % numero,
                    parent=win)
                return
            p["estado"] = "Entregado"
            try:
                self.cargar_datos()
            except Exception:
                pass
            try:
                aplicar_orden_local()
            except Exception:
                pintar()
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho",
                    "Confirmó entrega sin fotografía del pedido %s." % numero)
            except Exception:
                pass
            messagebox.showinfo(
                "Entrega confirmada",
                "Pedido %s confirmado como Entregado sin fotografía.\n"
                "El evento quedó registrado en Seguimiento." % numero,
                parent=win)

        def abrir_contexto_local(evento):
            try:
                iid = tabla.identify_row(evento.y)
            except Exception:
                return
            if not iid:
                return
            tabla.selection_set(iid)
            try:
                tabla.focus(iid)
            except Exception:
                pass
            p = por_iid.get(iid) or {}
            menu = tk.Menu(tabla, tearoff=0)
            if str(p.get("estado") or "").strip() == "Entregado":
                menu.add_command(label="Pedido ya entregado", state="disabled")
            else:
                menu.add_command(
                    label="✅ Confirmar entrega sin fotografía",
                    command=lambda i=iid: confirmar_entrega_local(i))
            try:
                menu.tk_popup(evento.x_root, evento.y_root)
            finally:
                try:
                    menu.grab_release()
                except Exception:
                    pass

        def imprimir_chofer():
            cerrar_combo_local()
            sel = tabla.selection()
            if not sel:
                messagebox.showinfo(
                    "PDF para chofer",
                    "Selecciona un pedido de la unidad que deseas imprimir.",
                    parent=win)
                return
            p = por_iid.get(sel[0]) or {}
            idv = p.get("id_vehiculo")
            if idv is None:
                messagebox.showwarning(
                    "PDF para chofer",
                    "El pedido seleccionado no tiene una unidad asignada.",
                    parent=win)
                return
            fecha = str(p.get("fecha_entrega") or "")[:10]
            if not fecha:
                messagebox.showwarning(
                    "PDF para chofer",
                    "El pedido seleccionado no tiene fecha de entrega.",
                    parent=win)
                return
            try:
                rutas_actuales = db.listar_rutas_activas_para_recorrido()
                config_unidades = db.listar_unidades_config()
            except Exception as e:
                messagebox.showerror(
                    "PDF para chofer", str(e), parent=win)
                return
            rutas_u = [
                r for r in rutas_actuales
                if str(r.get("fecha_entrega") or "")[:10] == fecha
                and int(r.get("id_vehiculo") or 0) == int(idv)
                and (r.get("paradas") or [])
            ]
            if not rutas_u:
                messagebox.showwarning(
                    "PDF para chofer",
                    "La unidad seleccionada no tiene viajes activos con "
                    "paradas para esa fecha.", parent=win)
                return
            info_u = next((
                u for u in config_unidades
                if int(u.get("id") or 0) == int(idv)
            ), {})
            placa = str(p.get("placa") or info_u.get("placa") or
                        ("Vehículo %s" % idv))
            conductor = str(info_u.get("conductor") or "")
            tipo_unidad = str(info_u.get("tipo_unidad") or "")
            if not messagebox.askyesno(
                    "PDF para chofer",
                    "Se generará la hoja de ruta del chofer para la unidad "
                    "%s del %s.\n\nIncluye %d viaje(s) activo(s) y todos "
                    "sus pedidos.\n\n¿Continuar?" % (
                        placa, _fecha_visible(fecha), len(rutas_u)),
                    parent=win):
                return
            from tkinter import filedialog
            from pathlib import Path
            sello = datetime.now().strftime("%H-%M-%S")
            nombre = "Hoja_chofer_%s_%s_%s.pdf" % (
                placa.replace(" ", "_"), fecha.replace("-", ""), sello)
            carpeta = Path.home() / "Downloads"
            directorio = str(carpeta) if carpeta.is_dir() else str(Path.home())
            ruta = filedialog.asksaveasfilename(
                parent=win, title="Guardar hoja de ruta del chofer",
                initialdir=directorio, initialfile=nombre,
                defaultextension=".pdf", filetypes=[("Archivo PDF", "*.pdf")])
            if not ruta:
                return
            aviso_version = ""
            try:
                destino = Path(ruta)
                if destino.exists():
                    sufijo = datetime.now().strftime("%H-%M-%S")
                    base = destino.with_suffix("")
                    candidato = Path("%s_%s%s" % (
                        base, sufijo, destino.suffix or ".pdf"))
                    contador = 2
                    while candidato.exists():
                        candidato = Path("%s_%s_%d%s" % (
                            base, sufijo, contador, destino.suffix or ".pdf"))
                        contador += 1
                    ruta = str(candidato)
                    aviso_version = (
                        "El archivo elegido ya existía. Se guardó esta versión "
                        "nueva para que el visor no muestre la copia anterior:\n%s"
                        % ruta)
            except Exception:
                aviso_version = ""
            try:
                import despacho_pdf_chofer as pdf_chofer
                resultado = pdf_chofer.generar_pdf_chofer(
                    ruta, fecha, idv, rutas_actuales,
                    conductor=conductor, tipo_unidad=tipo_unidad)
            except Exception as e:
                messagebox.showerror(
                    "PDF para chofer",
                    "No se pudo generar el PDF:\n%s" % e, parent=win)
                return
            abrir = messagebox.askyesno(
                "PDF para chofer guardado",
                "Se generó la hoja del chofer para %s con %d viaje(s) y "
                "%d pedido(s):\n\n%s\n\n%s\n\n¿Deseas abrirla ahora?" % (
                    resultado.get("placa") or placa,
                    resultado.get("viajes", 0), resultado.get("pedidos", 0),
                    resultado.get("ruta", ruta), aviso_version),
                parent=win)
            if abrir:
                try:
                    import webbrowser
                    webbrowser.open(
                        Path(resultado["ruta"]).resolve().as_uri(), new=2)
                except Exception:
                    pass

        tabla.bind("<Button-1>", click_tabla)
        tabla.bind("<Button-3>", abrir_contexto_local)
        if sys.platform == "darwin":
            tabla.bind("<Button-2>", abrir_contexto_local)
            tabla.bind("<Control-Button-1>", abrir_contexto_local)
        ent_buscar_local.bind("<KeyRelease>", lambda _e: pintar())
        ent_buscar_local.bind("<Return>", lambda _e: pintar())
        win.protocol("WM_DELETE_WINDOW", lambda: (cerrar_combo_local(), win.destroy()))
        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(0, 10))
        lbl_cantidad_movil = ctk.CTkLabel(
            pie, text="Mostrando: 0 pedidos", font=("Arial", 10, "bold"),
            text_color="#1f538d")
        lbl_cantidad_movil.pack(side="left", padx=(0, 12))
        ctk.CTkButton(
            pie, text="🖨️ PDF para chofer", width=190, height=34,
            font=("Arial", 11, "bold"), fg_color="#1f6f8b",
            hover_color="#17576d", command=imprimir_chofer
        ).pack(side="left")
        ctk.CTkButton(pie, text="Cerrar", width=100, height=34,
                      fg_color="#7f8c8d", hover_color="#5d6d7e",
                      command=win.destroy).pack(side="right")
        pintar()
        try:
            win.focus_force()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Alta manual de pedidos
    # ------------------------------------------------------------------
    def _abrir_nuevo_pedido_manual(self):
        existente = getattr(self, "_manual_win", None)
        if existente is not None:
            try:
                if existente.winfo_exists():
                    existente.deiconify()
                    existente.lift()
                    existente.focus_force()
                    return
            except Exception:
                pass
        win = ctk.CTkToplevel(self.winfo_toplevel())
        self._manual_win = win
        win.title("Nuevo pedido manual")
        self._ajustar_ventana(win, 1080, 760, minimo_ancho=920, minimo_alto=560)
        try:
            win.transient(self.winfo_toplevel())
            win.grab_set()
        except Exception:
            pass

        def cerrar():
            self._manual_win = None
            try:
                win.destroy()
            except Exception:
                pass

        win.protocol("WM_DELETE_WINDOW", cerrar)
        ctk.CTkLabel(
            win, text="➕ NUEVO PEDIDO MANUAL",
            font=("Arial", 17, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="Completa los datos del pedido y agrega sus productos. "
                 "Los campos con * son obligatorios. El pedido se guardará "
                 "como Importado, sin móvil, y se geocodificará su dirección.",
            font=("Arial", 10), text_color="#6c757d", justify="left",
            wraplength=1000
        ).pack(anchor="w", padx=16, pady=(0, 5))

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(side="bottom", fill="x", padx=14, pady=(4, 10))
        form = ctk.CTkScrollableFrame(win, fg_color="transparent")
        form.pack(fill="both", expand=True, padx=10, pady=(0, 4))

        def seccion(titulo):
            caja = ctk.CTkFrame(
                form, fg_color="#f8fafc", corner_radius=7,
                border_width=1, border_color="#e1e8ee")
            caja.pack(fill="x", padx=4, pady=(3, 6))
            ctk.CTkLabel(
                caja, text=titulo, font=("Arial", 10, "bold"),
                text_color="#1f538d"
            ).grid(row=0, column=0, columnspan=3, sticky="w",
                   padx=8, pady=(5, 0))
            for col in range(3):
                caja.grid_columnconfigure(col, weight=1)
            return caja

        def agregar_campo(padre, etiqueta, fila, col, colspan=1,
                          valor="", placeholder=""):
            caja = ctk.CTkFrame(padre, fg_color="transparent")
            caja.grid(row=fila, column=col, columnspan=colspan,
                      sticky="ew", padx=6, pady=(2, 3))
            ctk.CTkLabel(
                caja, text=etiqueta, font=("Arial", 9, "bold"),
                text_color="#495057", anchor="w"
            ).pack(anchor="w")
            entrada = ctk.CTkEntry(
                caja, height=30, placeholder_text=placeholder)
            if valor not in (None, ""):
                entrada.insert(0, str(valor))
            entrada.pack(fill="x", pady=(1, 0))
            return entrada

        sec_pedido = seccion("DATOS DEL PEDIDO")
        e_numero = agregar_campo(
            sec_pedido, "Nro. pedido *", 1, 0, placeholder="Ej. 30050745")
        e_fecha_pedido = agregar_campo(
            sec_pedido, "Fecha del pedido (dd/mm/aaaa)", 1, 1,
            valor=datetime.now().strftime("%d/%m/%Y"))
        e_serie = agregar_campo(
            sec_pedido, "Serie / Nro. documento", 1, 2,
            placeholder="Ej. F003-00074081")
        e_cliente = agregar_campo(sec_pedido, "Cliente", 2, 0, 2)
        e_ruc = agregar_campo(sec_pedido, "RUC", 2, 2)
        e_codigo = agregar_campo(sec_pedido, "Código de cliente", 3, 0)
        e_contacto = agregar_campo(sec_pedido, "Nombre de contacto", 3, 1)
        e_telefono = agregar_campo(sec_pedido, "Teléfono / celular", 3, 2)

        sec_entrega = seccion("DATOS DE ENTREGA")
        e_fecha_entrega = agregar_campo(
            sec_entrega, "Fecha de entrega * (dd/mm/aaaa)", 1, 0)
        e_hora_entrega = agregar_campo(
            sec_entrega, "Hora de entrega * (HH:MM)", 1, 1)
        caja_mod = ctk.CTkFrame(sec_entrega, fg_color="transparent")
        caja_mod.grid(row=1, column=2, sticky="ew", padx=6, pady=(2, 3))
        ctk.CTkLabel(
            caja_mod, text="Modalidad horaria", font=("Arial", 9, "bold"),
            text_color="#495057", anchor="w"
        ).pack(anchor="w")
        var_modalidad = tk.StringVar(master=win, value="Exacta")
        ctk.CTkOptionMenu(
            caja_mod, values=["Exacta", "Flexible"],
            variable=var_modalidad, height=30
        ).pack(fill="x", pady=(1, 0))
        e_direccion = agregar_campo(
            sec_entrega, "Dirección de entrega *", 2, 0, 2)
        e_referencia = agregar_campo(sec_entrega, "Referencia", 2, 2)
        e_distrito = agregar_campo(sec_entrega, "Distrito *", 3, 0)
        e_bultos = agregar_campo(sec_entrega, "Bultos", 3, 1, valor="0")
        e_prioridad = agregar_campo(
            sec_entrega, "Prioridad (0 = normal)", 3, 2, valor="0")
        caja_obs = ctk.CTkFrame(sec_entrega, fg_color="transparent")
        caja_obs.grid(row=4, column=0, columnspan=3, sticky="ew",
                      padx=6, pady=(2, 6))
        ctk.CTkLabel(
            caja_obs, text="Observaciones", font=("Arial", 9, "bold"),
            text_color="#495057", anchor="w"
        ).pack(anchor="w")
        e_observaciones = ctk.CTkTextbox(caja_obs, height=54)
        e_observaciones.pack(fill="x", pady=(1, 0))

        prod = ctk.CTkFrame(
            form, fg_color="#f8fafc", corner_radius=7,
            border_width=1, border_color="#e1e8ee")
        prod.pack(fill="x", padx=4, pady=(3, 6))
        ctk.CTkLabel(
            prod, text="PRODUCTOS *", font=("Arial", 10, "bold"),
            text_color="#1f538d"
        ).pack(anchor="w", padx=8, pady=(5, 0))
        fila_prod = ctk.CTkFrame(prod, fg_color="transparent")
        fila_prod.pack(fill="x", padx=6, pady=(3, 2))

        def mini_entrada(etiqueta, ancho, valor=""):
            caja = ctk.CTkFrame(fila_prod, fg_color="transparent")
            caja.pack(side="left", padx=(0, 6))
            ctk.CTkLabel(
                caja, text=etiqueta, font=("Arial", 9, "bold"),
                text_color="#495057"
            ).pack(anchor="w")
            entrada = ctk.CTkEntry(caja, width=ancho, height=30)
            if valor:
                entrada.insert(0, valor)
            entrada.pack()
            return entrada

        e_item = mini_entrada("Ítem", 65, "1")
        e_categoria_prod = mini_entrada("Categoría", 160)
        e_descripcion_prod = mini_entrada("Descripción del producto", 360)
        e_cantidad_prod = mini_entrada("Cantidad", 85, "1")
        btn_agregar_prod = ctk.CTkButton(
            fila_prod, text="➕ Agregar producto", width=165, height=30,
            font=("Arial", 10, "bold"), fg_color="#1f7a8c",
            hover_color="#145e6d")
        btn_agregar_prod.pack(side="left", padx=(2, 0), pady=(17, 0))

        marco_prod = ctk.CTkFrame(prod, fg_color="transparent")
        marco_prod.pack(fill="x", padx=8, pady=(2, 4))
        tree_prod = ttk.Treeview(
            marco_prod, style="Despacho.Treeview",
            columns=("item", "categoria", "descripcion", "cantidad"),
            show="headings", height=4, selectmode="browse")
        for clave, titulo, ancho, alin in (
            ("item", "Ítem", 65, "center"),
            ("categoria", "Categoría", 150, "w"),
            ("descripcion", "Descripción del producto", 500, "w"),
            ("cantidad", "Cantidad", 90, "center"),
        ):
            tree_prod.heading(clave, text=titulo)
            tree_prod.column(clave, width=ancho, anchor=alin, stretch=False)
        tree_prod.pack(side="left", fill="x", expand=True)
        scroll_prod = ttk.Scrollbar(
            marco_prod, orient="vertical", command=tree_prod.yview)
        tree_prod.configure(yscrollcommand=scroll_prod.set)
        scroll_prod.pack(side="right", fill="y")
        pie_prod = ctk.CTkFrame(prod, fg_color="transparent")
        pie_prod.pack(fill="x", padx=8, pady=(0, 6))
        detalles = []

        def refrescar_productos():
            for iid in tree_prod.get_children():
                tree_prod.delete(iid)
            for i, d in enumerate(detalles):
                tree_prod.insert("", "end", iid=str(i), values=(
                    d.get("item_docu") or "",
                    d.get("categoria") or "",
                    d.get("descripcion_producto") or "",
                    "%g" % float(d.get("cantidad") or 0),
                ))
            lbl_prod_info.configure(
                text="%d producto(s) agregado(s)." % len(detalles))

        def agregar_producto():
            descripcion = e_descripcion_prod.get().strip()
            if not descripcion:
                messagebox.showwarning(
                    "Producto incompleto",
                    "Escribe la descripción del producto.", parent=win)
                return
            try:
                cantidad = float(
                    e_cantidad_prod.get().strip().replace(",", "."))
            except Exception:
                messagebox.showwarning(
                    "Cantidad inválida",
                    "La cantidad debe ser un número mayor que cero.",
                    parent=win)
                return
            if cantidad <= 0:
                messagebox.showwarning(
                    "Cantidad inválida",
                    "La cantidad debe ser un número mayor que cero.",
                    parent=win)
                return
            item = e_item.get().strip() or str(len(detalles) + 1)
            detalles.append({
                "item_docu": item,
                "categoria": e_categoria_prod.get().strip(),
                "descripcion_producto": descripcion,
                "cantidad": cantidad,
            })
            refrescar_productos()
            e_item.delete(0, "end")
            e_item.insert(0, str(len(detalles) + 1))
            e_categoria_prod.delete(0, "end")
            e_descripcion_prod.delete(0, "end")
            e_cantidad_prod.delete(0, "end")
            e_cantidad_prod.insert(0, "1")
            e_descripcion_prod.focus_set()

        def quitar_producto():
            sel = tree_prod.selection()
            if not sel:
                messagebox.showinfo(
                    "Productos", "Selecciona un producto para quitarlo.",
                    parent=win)
                return
            try:
                del detalles[int(sel[0])]
            except Exception:
                return
            refrescar_productos()

        btn_agregar_prod.configure(command=agregar_producto)
        e_cantidad_prod.bind("<Return>", lambda _e: agregar_producto())
        ctk.CTkButton(
            pie_prod, text="Quitar seleccionado", width=160, height=28,
            fg_color="#8e44ad", hover_color="#732d91",
            command=quitar_producto
        ).pack(side="left")
        lbl_prod_info = ctk.CTkLabel(
            pie_prod, text="0 producto(s) agregado(s).",
            font=("Arial", 10), text_color="#495057")
        lbl_prod_info.pack(side="left", padx=(10, 0))

        def guardar_manual():
            try:
                numero = e_numero.get().strip()
                if not numero:
                    raise ValueError("Ingresa el número de pedido.")
                fecha_pedido_txt = e_fecha_pedido.get().strip()
                fecha_pedido = (excel.fecha(fecha_pedido_txt)
                                if fecha_pedido_txt else None)
                fecha_entrega = excel.fecha(e_fecha_entrega.get().strip())
                hora_entrega = excel.hora(e_hora_entrega.get().strip())
            except Exception as e:
                messagebox.showwarning(
                    "Datos del pedido", str(e), parent=win)
                return
            try:
                bultos = int(e_bultos.get().strip() or 0)
                prioridad = int(e_prioridad.get().strip() or 0)
            except Exception:
                messagebox.showwarning(
                    "Datos del pedido",
                    "Bultos y prioridad deben ser números enteros.",
                    parent=win)
                return
            datos = {
                "numero_pedido": numero,
                "fecha_entrega": fecha_entrega,
                "hora_comprometida": hora_entrega,
                "modalidad_horario": (
                    "flexible" if var_modalidad.get() == "Flexible"
                    else "exacta"),
                "fecha_pedido": fecha_pedido,
                "cliente_nombre": e_cliente.get().strip(),
                "cliente_ruc": e_ruc.get().strip(),
                "cliente_codigo": e_codigo.get().strip(),
                "contacto_nombre": e_contacto.get().strip(),
                "contacto_telefono": e_telefono.get().strip(),
                "direccion": e_direccion.get().strip(),
                "distrito": e_distrito.get().strip(),
                "referencia": e_referencia.get().strip(),
                "bultos": bultos,
                "prioridad": prioridad,
                "observaciones": e_observaciones.get("1.0", "end").strip(),
                "serie_numero": e_serie.get().strip(),
                "detalles": [dict(d) for d in detalles],
            }
            try:
                resultado = db.crear_pedido_manual(
                    datos, usuario=self.usuario_activo)
            except Exception as e:
                messagebox.showerror(
                    "No se pudo crear el pedido", str(e), parent=win)
                return
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho",
                    "Creó manualmente el pedido %s (%d producto(s))."
                    % (numero, len(detalles)))
            except Exception:
                pass
            cerrar()
            self.cargar_datos()
            self._geocodificar_pedido_manual_creado(
                resultado["id"], datos["direccion"], datos["distrito"], numero)

        ctk.CTkLabel(
            pie, text="El pedido nuevo no se asigna a ningún móvil.",
            font=("Arial", 9, "italic"), text_color="#6c757d"
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="💾 Guardar pedido", width=160, height=32,
            font=("Arial", 11, "bold"), fg_color="#27ae60",
            hover_color="#1e8449", command=guardar_manual
        ).pack(side="right")
        ctk.CTkButton(
            pie, text="Cancelar", width=95, height=32,
            fg_color="#7f8c8d", hover_color="#5d6d7e", command=cerrar
        ).pack(side="right", padx=(0, 6))
        try:
            win.focus_force()
        except Exception:
            pass

    def _geocodificar_pedido_manual_creado(self, id_pedido, direccion,
                                            distrito, numero):
        clave, _origen = google_maps.obtener_clave()
        if not clave:
            messagebox.showinfo(
                "Pedido creado",
                "Pedido %s creado. No hay token de la API de mapas configurado; "
                "la ubicación queda pendiente para geocodificar." % numero,
                parent=self.winfo_toplevel())
            return
        self.lbl_estado.configure(
            text="⏳ Geocodificando el pedido %s..." % numero,
            text_color="#1f538d")

        def tarea(estado):
            consulta = google_maps.construir_consulta(direccion, distrito)
            h = google_maps.hash_consulta(consulta)
            res = db.obtener_cache_geocodificacion(h)
            if (not res
                    or res.get("version_correccion")
                    != geoia.VERSION_CORRECCION):
                res = geoia.geocodificar_con_correccion(
                    direccion, distrito, clave)
                db.guardar_cache_geocodificacion(h, consulta, res)
            db.guardar_geocodificacion_pedido(id_pedido, res)
            estado["res"] = res

        def terminar(estado):
            try:
                self.cargar_datos()
            except Exception:
                pass
            if estado.get("error"):
                try:
                    self.lbl_estado.configure(
                        text="Pedido %s creado; no se pudo geocodificar." % numero,
                        text_color="#b03a2e")
                except Exception:
                    pass
                messagebox.showwarning(
                    "Pedido creado",
                    "El pedido %s se guardó, pero no se pudo geocodificar la "
                    "dirección:\n%s\n\nPuedes intentarlo con «Geocodificar»."
                    % (numero, estado["error"]),
                    parent=self.winfo_toplevel())
                return
            res = estado.get("res") or {}
            est = str(res.get("estado") or "")
            if est == "validada":
                try:
                    self.lbl_estado.configure(
                        text="Pedido %s creado y geocodificado." % numero,
                        text_color="#1e7c2b")
                except Exception:
                    pass
                messagebox.showinfo(
                    "Pedido creado",
                    "Pedido %s creado correctamente.\nUbicación: validada."
                    % numero, parent=self.winfo_toplevel())
            elif est == "validada_aproximada":
                try:
                    self.lbl_estado.configure(
                        text="Pedido %s creado; ubicación validada de forma "
                             "aproximada (calle/distrito, sin número)." % numero,
                        text_color="#a04000")
                except Exception:
                    pass
                messagebox.showinfo(
                    "Pedido creado",
                    "Pedido %s creado.\n\nUbicación: validada de forma "
                    "aproximada porque el geocodificador no devolvió el número "
                    "de puerta. Verifica el pin antes de asignarlo." % numero,
                    parent=self.winfo_toplevel())
            else:
                try:
                    self.lbl_estado.configure(
                        text="Pedido %s creado; ubicación: %s."
                             % (numero, est or "pendiente"),
                        text_color="#b9770e")
                except Exception:
                    pass
                messagebox.showwarning(
                    "Pedido creado",
                    "Pedido %s creado.\n\nLa ubicación quedó '%s'. "
                    "Revísala en la columna Estado antes de asignarlo."
                    % (numero, est or "pendiente"),
                    parent=self.winfo_toplevel())

        ejecutar_en_hilo(
            self.winfo_toplevel(), tarea, al_terminar=terminar)

    # ------------------------------------------------------------------
        # Motor de mapas: token de la API de Render y geocodificación
    # ------------------------------------------------------------------
    def _abrir_config_maps(self):
        configurada, origen = google_maps.clave_configurada()
        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("Motor de mapas")
        self._ajustar_ventana(win, 680, 430, minimo_ancho=620, minimo_alto=380)
        try:
            win.transient(self.winfo_toplevel())
            win.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(
            win, text="MOTOR DE MAPAS · OPENROUTESERVICE",
            font=("Arial", 16, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(
            win,
            text="La geocodificación usa Photon y la matriz usa "
                 "OpenRouteService, a través de la API propia en Render. "
                 "El token de servicio se guarda en el llavero del sistema, "
                 "no en el código. Los tiempos no incluyen tráfico en vivo.",
            font=("Arial", 10), text_color="#6c757d",
            justify="left", wraplength=630
        ).pack(anchor="w", padx=16, pady=(0, 8))
        lbl_estado = ctk.CTkLabel(
            win, text="", font=("Arial", 10, "bold"),
            text_color="#1e7c2b" if configurada else "#c0392b"
        )
        lbl_estado.pack(anchor="w", padx=16, pady=(0, 4))

        def reflejar_estado():
            ok, fuente = google_maps.clave_configurada()
            if ok:
                lbl_estado.configure(
                    text="Token configurado (" + (fuente or "llavero") +
                         "). No hace falta escribirlo de nuevo.",
                    text_color="#1e7c2b")
            else:
                lbl_estado.configure(
                    text="No hay token de la API de mapas configurado.",
                    text_color="#c0392b")

        reflejar_estado()
        lbl_clave = ctk.CTkLabel(
            win, text="Token de la API de mapas (escribe uno nuevo solo si deseas cambiarlo):",
            font=("Arial", 10, "bold"))
        lbl_clave.pack(anchor="w", padx=16, pady=(8, 2))
        ent_clave = ctk.CTkEntry(win, width=620, show="•",
                                 placeholder_text="Déjalo vacío si ya está guardado")
        ent_clave.pack(anchor="w", padx=16, pady=(0, 6))
        if configurada:
            # Si ya hay clave, no mostramos el campo hasta que se pida cambiarla.
            lbl_clave.pack_forget()
            ent_clave.pack_forget()
        lbl_prueba = ctk.CTkLabel(
            win, text="", font=("Arial", 10), text_color="#34495e",
            justify="left", wraplength=620
        )
        lbl_prueba.pack(anchor="w", padx=16, pady=(2, 4))

        def guardar():
            clave = ent_clave.get().strip()
            if not clave:
                if google_maps.obtener_clave()[0]:
                    messagebox.showinfo(
                        "Clave ya guardada",
                        "Ya hay un token de mapas guardado. No hace falta "
                        "guardarlo de nuevo; puedes usar Probar.",
                        parent=win)
                else:
                    messagebox.showwarning(
                        "Falta el token", "Pegue el token de la API de mapas.",
                        parent=win)
                return
            try:
                google_maps.guardar_clave(clave)
                ent_clave.delete(0, "end")
                reflejar_estado()
                messagebox.showinfo(
                    "Token guardado",
                    "El token quedó guardado. No hace falta volver a escribirlo.",
                    parent=win)
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=win)

        def probar():
            clave = ent_clave.get().strip()
            if not clave:
                clave, _origen = google_maps.obtener_clave()
            if not clave:
                messagebox.showwarning(
                    "Falta el token", "Pegue el token de la API de mapas.", parent=win)
                return
            lbl_prueba.configure(text="Probando con la dirección de la tienda central...")

            def tarea(estado):
                estado["res"] = google_maps.geocodificar(
                    "Av. Del Ejército 1324", "Magdalena del Mar", clave,
                    permitir_aproximada=False)

            def fin(estado):
                if estado.get("error"):
                    lbl_prueba.configure(
                        text="Error: " + str(estado["error"]), text_color="#c0392b")
                    return
                r = estado.get("res") or {}
                if r.get("estado") == "validada":
                    e = r.get("elegido") or {}
                    lbl_prueba.configure(
                        text="Correcto: %s (%.6f, %.6f)" % (
                            e.get("direccion_normalizada") or "dirección encontrada",
                            float(e.get("lat") or 0), float(e.get("lng") or 0)),
                        text_color="#1e7c2b")
                else:
                    lbl_prueba.configure(
                        text="Respuesta: %s. %s" % (
                            r.get("estado") or "sin resultado",
                            r.get("mensaje") or ""),
                        text_color="#a04000")
            ejecutar_en_hilo(win, tarea, al_terminar=fin)

        def eliminar():
            if not messagebox.askyesno(
                    "Eliminar clave",
                    "¿Eliminar el token de la API de mapas del llavero?", parent=win):
                return
            google_maps.eliminar_clave()
            reflejar_estado()
            try:
                mostrar_clave()
            except Exception:
                pass

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(8, 12))

        def mostrar_clave():
            lbl_clave.pack(anchor="w", padx=16, pady=(8, 2), before=pie)
            ent_clave.pack(anchor="w", padx=16, pady=(0, 6), before=pie)
            btn_cambiar.pack_forget()
            try:
                ent_clave.focus_set()
            except Exception:
                pass

        btn_cambiar = ctk.CTkButton(
            pie, text="Cambiar token", width=140, height=30,
            fg_color="#5d6d7e", hover_color="#4d5d6e",
            command=mostrar_clave)
        if configurada:
            btn_cambiar.pack(side="left", padx=(6, 0))

        ctk.CTkButton(pie, text="💾 Guardar", width=110, height=30,
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=guardar).pack(side="left")
        ctk.CTkButton(pie, text="🔎 Probar", width=105, height=30,
                      fg_color="#2980b9", hover_color="#1f618d",
                      command=probar).pack(side="left", padx=(6, 0))
        ctk.CTkButton(pie, text="🗑 Eliminar token", width=145, height=30,
                      fg_color="#c0392b", hover_color="#922b21",
                      command=eliminar).pack(side="left", padx=(6, 0))
        ctk.CTkButton(pie, text="Cerrar", width=95, height=30,
                      fg_color="#7f8c8d", hover_color="#5d6d7e",
                      command=win.destroy).pack(side="right")
        try:
            win.focus_force()
        except Exception:
            pass

    def _geocodificar_pendientes(self):
        if self._geocodificando:
            return
        clave, _origen = google_maps.obtener_clave()
        if not clave:
            messagebox.showwarning(
                "Motor de mapas no configurado",
                "Configure el token de la API de mapas en Configuración "
                "General del programa Flota, sección «Motor de mapas».",
                parent=self.winfo_toplevel())
            return
        pendientes = db.listar_pedidos_para_geocodificar()
        puntos = [p for p in db.listar_puntos_partida()
                  if p.get("latitud") is None or p.get("longitud") is None]
        if not pendientes and not puntos:
            messagebox.showinfo(
                "Geocodificación",
                "No hay direcciones pendientes por geocodificar.",
                parent=self.winfo_toplevel())
            return
        if not messagebox.askyesno(
                "Geocodificar direcciones",
                "Se consultarán %d dirección(es) mediante OpenRouteService.\n\n"
                "Esto consume la cuota gratuita de mapas. "
                "¿Continuar?" % (len(pendientes) + len(puntos)),
                parent=self.winfo_toplevel()):
            return

        self._geocodificando = True
        try:
            self.btn_geocodificar.configure(state="disabled")
        except Exception:
            pass
        self.lbl_estado.configure(
            text="⏳ Geocodificando direcciones con OpenRouteService...",
            text_color="#1f538d")

        def tarea(estado):
            total = len(pendientes) + len(puntos)
            estado["total"] = total
            estado["progreso"] = 0
            conteo = {"validada": 0, "validada_aproximada": 0,
                      "revisar": 0, "sin_resultado": 0, "error": 0}
            corregidas = 0
            base_ok = 0
            for i, p in enumerate(pendientes, start=1):
                try:
                    consulta = google_maps.construir_consulta(
                        p.get("direccion"), p.get("distrito"))
                    h = google_maps.hash_consulta(consulta)
                    res = db.obtener_cache_geocodificacion(h)
                    if (not res
                            or res.get("version_correccion")
                            != geoia.VERSION_CORRECCION):
                        res = geoia.geocodificar_con_correccion(
                            p.get("direccion"), p.get("distrito"), clave)
                        db.guardar_cache_geocodificacion(h, consulta, res)
                    db.guardar_geocodificacion_pedido(p["id"], res)
                    if res.get("correccion_aplicada"):
                        corregidas += 1
                    conteo[str(res.get("estado") or "error")] = (
                        conteo.get(str(res.get("estado") or "error"), 0) + 1)
                except Exception:
                    conteo["error"] += 1
                    try:
                        db.guardar_geocodificacion_pedido(p["id"], {
                            "estado": "error", "candidatos": [],
                            "mensaje": "No se pudo geocodificar."})
                    except Exception:
                        pass
                estado["progreso"] = i
            for p in puntos:
                try:
                    consulta = google_maps.construir_consulta(
                        p.get("direccion"), p.get("distrito"))
                    h = google_maps.hash_consulta(consulta)
                    res = db.obtener_cache_geocodificacion(h)
                    if (not res
                            or str(res.get("estado") or "") != "validada"
                            or res.get("version_correccion")
                            != geoia.VERSION_CORRECCION):
                        res = geoia.geocodificar_con_correccion(
                            p.get("direccion"), p.get("distrito"), clave,
                            permitir_aproximada=False)
                        db.guardar_cache_geocodificacion(h, consulta, res)
                    if res.get("estado") == "validada":
                        if db.guardar_geocodificacion_punto(p["id"], res):
                            base_ok += 1
                    estado["progreso"] = estado.get("progreso", 0) + 1
                except Exception:
                    estado["progreso"] = estado.get("progreso", 0) + 1
            estado["conteo"] = conteo
            estado["corregidas"] = corregidas
            estado["base_ok"] = base_ok
            estado["base_total"] = len(puntos)

        def aplicar(estado):
            total = estado.get("total") or 0
            prog = estado.get("progreso") or 0
            try:
                self.lbl_estado.configure(
                    text="⏳ Geocodificando %d de %d direcciones..." % (prog, total),
                    text_color="#1f538d")
            except Exception:
                pass

        def terminar(estado):
            self._geocodificando = False
            try:
                self.btn_geocodificar.configure(state="normal")
            except Exception:
                pass
            # Los estados de ubicación cambiaron durante el proceso; recargar
            # la tabla para que las filas en revisar se vean en rojo y el
            # resumen muestre el conteo actualizado sin esperar a F5.
            try:
                self.cargar_datos()
            except Exception:
                pass
            if estado.get("error"):
                self.lbl_estado.configure(
                    text="Error geocodificando: " + str(estado["error"]),
                    text_color="#c0392b")
                messagebox.showerror(
                    "Error del motor de mapas", str(estado["error"]),
                    parent=self.winfo_toplevel())
                return
            c = estado.get("conteo") or {}
            base_ok = estado.get("base_ok") or 0
            base_total = estado.get("base_total") or 0
            texto = (
                "Validadas: %d\nValidadas aproximadas: %d\n"
                "Por revisar: %d\nSin resultado: %d\nErrores: %d\n"
                "Correcciones automáticas aplicadas: %d\n"
                "Punto de partida validado: %d de %d"
                % (c.get("validada", 0), c.get("validada_aproximada", 0),
                   c.get("revisar", 0),
                   c.get("sin_resultado", 0), c.get("error", 0),
                   estado.get("corregidas", 0),
                   base_ok, base_total))
            self.lbl_estado.configure(
                text="Geocodificación terminada: %d validadas, %d aproximadas, "
                     "%d por revisar."
                     % (c.get("validada", 0),
                        c.get("validada_aproximada", 0),
                        c.get("revisar", 0)),
                text_color="#1e7c2b")
            messagebox.showinfo(
                "Geocodificación terminada", texto,
                parent=self.winfo_toplevel())

        ejecutar_en_hilo(
            self.winfo_toplevel(), tarea, aplicar=aplicar, al_terminar=terminar)

    def _abrir_recorrido_google_maps(self):
        """Abre Google Maps con el recorrido planificado de la unidad elegida."""
        existente = getattr(self, "_recorrido_win", None)
        if existente is not None:
            try:
                if existente.winfo_exists():
                    existente.deiconify()
                    existente.lift()
                    existente.focus_force()
                    return
            except Exception:
                pass
        try:
            rutas_activas = db.listar_rutas_activas_para_recorrido()
        except Exception as e:
            messagebox.showerror(
                "Recorrido en Google Maps", str(e),
                parent=self.winfo_toplevel())
            return
        if not rutas_activas:
            messagebox.showinfo(
                "Recorrido en Google Maps",
                "No hay rutas activas para mostrar.\n\n"
                "Primero genera o aplica una asignación.",
                parent=self.winfo_toplevel())
            return
        base = None
        try:
            for punto in db.listar_puntos_partida():
                if punto.get("latitud") is None or punto.get("longitud") is None:
                    continue
                if base is None or punto.get("es_principal"):
                    base = punto
        except Exception:
            base = None
        if base is None:
            messagebox.showwarning(
                "Recorrido en Google Maps",
                "No hay punto de partida con coordenadas configurado.",
                parent=self.winfo_toplevel())
            return
        base_tramos = {
            "nombre": str(base.get("nombre") or "Tienda"),
            "latitud": base.get("latitud"),
            "longitud": base.get("longitud"),
        }
        elementos = []
        errores = []
        for r in rutas_activas:
            try:
                tramos = recorrido_maps.dividir_tramos(
                    base_tramos, r.get("paradas") or [], base_tramos)
            except Exception as e:
                errores.append("%s: %s" % (
                    r.get("placa") or ("Vehículo %s" % r.get("id_vehiculo")),
                    e))
                continue
            offset_paradas = 0
            for t in tramos:
                cantidad_paradas = max(
                    0, int(t.get("paradas_nuevas") or 0))
                paradas_tramo = (r.get("paradas") or [])[
                    offset_paradas:offset_paradas + cantidad_paradas]
                offset_paradas += cantidad_paradas
                elementos.append({
                    "ruta": r, "tramo": t,
                    "url": recorrido_maps.url_google_maps(t),
                    "paradas_tramo": paradas_tramo,
                })
        if not elementos:
            messagebox.showwarning(
                "Recorrido en Google Maps",
                "No se pudieron preparar rutas con coordenadas válidas."
                + ("\n\n" + "\n".join(errores[:8]) if errores else ""),
                parent=self.winfo_toplevel())
            return

        fechas_map = {}
        unidades_map = {"Todas": None}
        for r in rutas_activas:
            fecha = str(r.get("fecha_entrega") or "")
            if fecha:
                try:
                    etiqueta_fecha = _fecha_visible(
                        datetime.strptime(fecha, "%Y-%m-%d").date())
                except Exception:
                    etiqueta_fecha = fecha
                fechas_map[etiqueta_fecha] = fecha
            etiqueta_unidad = str(
                r.get("placa") or ("Vehículo %s" % r.get("id_vehiculo")))
            unidades_map[etiqueta_unidad] = r.get("id_vehiculo")

        win = ctk.CTkToplevel(self.winfo_toplevel())
        self._recorrido_win = win
        win.title("Recorrido planificado en Google Maps")
        self._ajustar_ventana(win, 1240, 660, minimo_ancho=1020, minimo_alto=540)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass

        def cerrar():
            self._recorrido_win = None
            try:
                if win.winfo_exists():
                    win.destroy()
            except Exception:
                pass

        win.protocol("WM_DELETE_WINDOW", cerrar)
        ctk.CTkLabel(
            win, text="🗺 RECORRIDO PLANIFICADO EN GOOGLE MAPS",
            font=("Arial", 17, "bold"), text_color="#6c3483"
        ).pack(anchor="w", padx=16, pady=(12, 3))
        ctk.CTkLabel(
            win,
            text="Elige la fecha y la unidad que desees. Cada fila es un tramo "
                 "que se abrirá en Google Maps con la salida, las paradas en "
                 "orden y el regreso a tienda. Google Maps admite hasta 9 "
                 "puntos intermedios; si un viaje tiene más paradas, se divide "
                 "automáticamente en tramos consecutivos. Haz clic en un "
                 "encabezado para ordenar la tabla como desees.",
            font=("Arial", 10), text_color="#4d5656", justify="left",
            wraplength=1180
        ).pack(anchor="w", padx=16, pady=(0, 8))

        barra = ctk.CTkFrame(win, fg_color="transparent")
        barra.pack(fill="x", padx=16, pady=(0, 6))
        ctk.CTkLabel(barra, text="Fecha:", font=("Arial", 10, "bold")
                     ).pack(side="left")
        cmb_fecha = ctk.CTkOptionMenu(
            barra, values=["Todas"] + list(fechas_map), width=130, height=30)
        cmb_fecha.pack(side="left", padx=(6, 16))
        cmb_fecha.set(list(fechas_map)[0] if len(fechas_map) == 1 else "Todas")
        ctk.CTkLabel(barra, text="Unidad:", font=("Arial", 10, "bold")
                     ).pack(side="left")
        cmb_unidad = ctk.CTkOptionMenu(
            barra, values=list(unidades_map), width=190, height=30)
        cmb_unidad.pack(side="left", padx=(6, 16))
        cmb_unidad.set("Todas")
        var_solo_por_entregar = tk.BooleanVar(master=win, value=False)
        ctk.CTkCheckBox(
            barra, text="Solo pedidos por entregar",
            variable=var_solo_por_entregar, font=("Arial", 10, "bold"),
            command=lambda: pintar()
        ).pack(side="left", padx=(0, 12))
        lbl_conteo = ctk.CTkLabel(
            barra, text="", font=("Arial", 10, "bold"), text_color="#6c3483")
        lbl_conteo.pack(side="left")

        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=14, pady=(2, 4))
        columnas = (
            ("fecha", "Fecha", 85, "center"),
            ("unidad", "Unidad", 100, "center"),
            ("viaje", "Viaje", 75, "center"),
            ("tramo", "Tramo", 55, "center"),
            ("salida", "Salida", 55, "center"),
            ("regreso", "Regreso", 60, "center"),
            ("paradas", "Paradas", 62, "center"),
            ("trayecto", "Trayecto", 390, "w"),
            ("aviso", "Ubicación", 150, "w"),
        )
        tree = ttk.Treeview(
            marco, columns=tuple(c[0] for c in columnas), show="headings",
            height=12, selectmode="browse", style="Despacho.Treeview")
        titulos_columnas = {c[0]: c[1] for c in columnas}
        for clave, titulo, ancho, alineacion in columnas:
            tree.heading(
                clave, text=titulo,
                command=lambda c=clave: ordenar_por(c))
            tree.column(clave, width=ancho, anchor=alineacion, stretch=False)
        sy = ttk.Scrollbar(marco, orient="vertical", command=tree.yview)
        sx = ttk.Scrollbar(marco, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        sx.pack(side="bottom", fill="x")
        sy.pack(side="right", fill="y")
        tree.pack(side="left", fill="both", expand=True)

        lbl_estado = ctk.CTkLabel(
            win, text="", font=("Arial", 10), text_color="#4d5656",
            justify="left", wraplength=1180, anchor="w")
        lbl_estado.pack(fill="x", padx=16, pady=(2, 2))

        orden_columna = None
        orden_desc = False

        def _clave_orden(el, columna):
            r = el["ruta"]
            t = el["tramo"]
            if columna == "fecha":
                return str(r.get("fecha_entrega") or "")
            if columna == "unidad":
                return str(r.get("placa") or "")
            if columna == "viaje":
                return (str(r.get("bloque") or ""), int(r.get("viaje_num") or 0))
            if columna == "tramo":
                return int(t.get("numero") or 0)
            if columna == "salida" or columna == "regreso":
                return str(r.get(columna) or "")
            if columna == "paradas":
                return int(t.get("paradas_nuevas") or 0)
            if columna == "trayecto":
                return str(t.get("resumen") or "").lower()
            if columna == "aviso":
                estados = [
                    str(p.get("ubicacion_estado") or "").strip().lower()
                    for p in (r.get("paradas") or [])
                ]
                return (
                    2 * estados.count("revisar")
                    + estados.count("validada_aproximada"))
            return ""

        def pintar():
            tree.delete(*tree.get_children())
            fecha_sel = cmb_fecha.get()
            fecha_filtro = fechas_map.get(fecha_sel)
            idv = unidades_map.get(cmb_unidad.get())
            solo_por_entregar = bool(var_solo_por_entregar.get())
            visibles = []
            for indice, el in enumerate(elementos):
                r = el["ruta"]
                if fecha_sel != "Todas" and str(r.get("fecha_entrega") or "") != fecha_filtro:
                    continue
                if idv is not None and r.get("id_vehiculo") != idv:
                    continue
                if solo_por_entregar:
                    paradas_tramo = el.get("paradas_tramo") or []
                    if not any(
                            str(p.get("estado_pedido") or "").strip()
                            not in ("Entregado", "Cancelado")
                            for p in paradas_tramo):
                        continue
                bloque = str(r.get("bloque") or "").strip()
                viaje = "V%s" % (r.get("viaje_num") or 1)
                viaje = (bloque + " · " + viaje).strip(" ·")
                revisar = sum(
                    1 for p in (r.get("paradas") or [])
                    if str(p.get("ubicacion_estado") or "").strip().lower()
                    == "revisar")
                aproximadas = sum(
                    1 for p in (r.get("paradas") or [])
                    if str(p.get("ubicacion_estado") or "").strip().lower()
                    == "validada_aproximada")
                avisos = []
                if revisar:
                    avisos.append("%d por revisar" % revisar)
                if aproximadas:
                    avisos.append("%d aprox." % aproximadas)
                aviso = ("⚠ " + " · ".join(avisos)) if avisos else "OK"
                visibles.append((indice, viaje, aviso))
            if orden_columna:
                visibles.sort(
                    key=lambda item: _clave_orden(elementos[item[0]], orden_columna),
                    reverse=orden_desc)
            for indice, viaje, aviso in visibles:
                r = elementos[indice]["ruta"]
                t = elementos[indice]["tramo"]
                tree.insert(
                    "", "end", iid=str(indice),
                    values=(
                        _fecha_visible(r.get("fecha_entrega")),
                        r.get("placa") or ("Vehículo %s" % r.get("id_vehiculo")),
                        viaje,
                        "%s/%s" % (t.get("numero"), t.get("total")),
                        _hora_visible(r.get("salida")),
                        _hora_visible(r.get("regreso")),
                        str(t.get("paradas_nuevas") or "—"),
                        t.get("resumen") or "",
                        aviso,
                    ))
            filas = tree.get_children()
            lbl_conteo.configure(text="%d tramo(s) para abrir" % len(filas))
            if filas:
                tree.selection_set(filas[0])
                tree.focus(filas[0])

        def ordenar_por(columna):
            nonlocal orden_columna, orden_desc
            if orden_columna == columna:
                orden_desc = not orden_desc
            else:
                orden_columna = columna
                orden_desc = False
            for clave, titulo in titulos_columnas.items():
                marca = ""
                if clave == orden_columna:
                    marca = " ▼" if orden_desc else " ▲"
                tree.heading(clave, text=titulo + marca)
            pintar()

        def abrir():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo(
                    "Recorrido en Google Maps",
                    "Selecciona una fila de la lista.", parent=win)
                return
            el = elementos[int(sel[0])]
            import webbrowser
            try:
                webbrowser.open(el["url"], new=2)
                lbl_estado.configure(
                    text="Se abrió el tramo %s/%s de %s en Google Maps." % (
                        el["tramo"].get("numero"), el["tramo"].get("total"),
                        el["ruta"].get("placa") or "la unidad"),
                    text_color="#1e7c2b")
            except Exception as e:
                messagebox.showerror(
                    "Recorrido en Google Maps",
                    "No se pudo abrir el navegador:\n%s" % e, parent=win)

        def ver_ubicacion_actual():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo(
                    "Ubicación actual",
                    "Selecciona una fila de la unidad que deseas ubicar.",
                    parent=win)
                return
            el = elementos[int(sel[0])]
            ruta = el["ruta"]
            id_vehiculo = ruta.get("id_vehiculo")
            placa = str(ruta.get("placa") or "La unidad")
            if id_vehiculo is None:
                messagebox.showwarning(
                    "Ubicación actual",
                    "La ruta seleccionada no tiene una unidad válida.",
                    parent=win)
                return
            pos = db.obtener_ultima_posicion_unidad(id_vehiculo)
            if not pos or pos.get("latitud") is None or pos.get("longitud") is None:
                messagebox.showinfo(
                    "Sin ubicación GPS",
                    "No hay una ubicación GPS registrada para %s.\n\n"
                    "La unidad debe haber abierto la APP con el GPS activo."
                    % placa, parent=win)
                return
            lat = float(pos["latitud"])
            lng = float(pos["longitud"])
            creado = pos.get("creado_en") or pos.get("fecha_hora_cliente")
            minutos = None
            sello = ""
            try:
                ahora = datetime.now(creado.tzinfo) if creado.tzinfo else datetime.now()
                minutos = max(0, int((ahora - creado).total_seconds() // 60))
                sello = creado.astimezone().strftime("%d/%m/%Y %H:%M:%S") \
                    if creado.tzinfo else creado.strftime("%d/%m/%Y %H:%M:%S")
            except Exception:
                creado = None
            if creado is None or minutos is None or minutos > 2:
                detalle = []
                if sello:
                    detalle.append("Última señal: %s (hace %d min)." % (sello, minutos))
                else:
                    detalle.append("La última señal no tiene una fecha válida.")
                if pos.get("precision_gps") is not None:
                    detalle.append("Precisión: ±%s m." % (
                        ("%g" % float(pos["precision_gps"]))))
                detalle.append("¿Deseas abrir esa ubicación en Google Maps?")
                if not messagebox.askyesno(
                        "Ubicación GPS desactualizada",
                        "La ubicación de %s puede estar atrasada.\n\n%s"
                        % (placa, "\n".join(detalle)), parent=win):
                    return
            try:
                import webbrowser
                webbrowser.open(
                    "https://www.google.com/maps/search/?api=1&query=%.7f,%.7f"
                    % (lat, lng), new=2)
                lbl_estado.configure(
                    text="Se abrió la última ubicación GPS de %s%s." % (
                        placa, (" (señal de las %s)" % sello) if sello else ""),
                    text_color="#117a65")
            except Exception as e:
                messagebox.showerror(
                    "Ubicación actual",
                    "No se pudo abrir Google Maps:\n%s" % e, parent=win)

        def ver_ruta_actual():
            sel = tree.selection()
            if not sel:
                messagebox.showinfo(
                    "Ruta actual",
                    "Selecciona una fila de la unidad que deseas seguir.",
                    parent=win)
                return
            el = elementos[int(sel[0])]
            ruta = el["ruta"]
            id_vehiculo = ruta.get("id_vehiculo")
            placa = str(ruta.get("placa") or "La unidad")
            if id_vehiculo is None:
                messagebox.showwarning(
                    "Ruta actual", "La ruta seleccionada no tiene unidad válida.",
                    parent=win)
                return
            cerradas = {
                "Entregado", "Entrega fallida", "Cancelado", "Reprogramado",
            }
            pendientes = [
                p for p in (ruta.get("paradas") or [])
                if str(p.get("estado_pedido") or "").strip() not in cerradas
            ]
            if not pendientes:
                messagebox.showinfo(
                    "Ruta actual",
                    "La ruta de %s no tiene paradas pendientes." % placa,
                    parent=win)
                return
            sin_coord = [
                str(p.get("numero_pedido") or "—") for p in pendientes
                if p.get("latitud") is None or p.get("longitud") is None
            ]
            if sin_coord:
                messagebox.showwarning(
                    "Ruta actual",
                    "Faltan coordenadas para: %s." % ", ".join(sin_coord[:8]),
                    parent=win)
                return
            pos = db.obtener_ultima_posicion_unidad(id_vehiculo)
            if not pos or pos.get("latitud") is None or pos.get("longitud") is None:
                messagebox.showinfo(
                    "Sin ubicación GPS",
                    "No hay una ubicación GPS registrada para %s.\n\n"
                    "La unidad debe haber abierto la APP con el GPS activo."
                    % placa, parent=win)
                return
            lat = float(pos["latitud"])
            lng = float(pos["longitud"])
            origen = {"lat": lat, "lng": lng, "nombre": "Ubicación actual"}
            try:
                tramos = recorrido_maps.dividir_tramos(
                    origen, pendientes, base_tramos)
            except Exception as e:
                messagebox.showerror(
                    "Ruta actual",
                    "No se pudo armar la ruta pendiente:\n%s" % e, parent=win)
                return
            proxima = pendientes[0]
            eta_txt = ""
            try:
                matriz = google_maps.matriz_rutas(
                    [(lat, lng)],
                    [(float(proxima["latitud"]), float(proxima["longitud"]))],
                )
                dato = matriz[0][0] if matriz and matriz[0] else None
                if dato:
                    eta = (datetime.now() + timedelta(
                        seconds=int(dato.get("duration_sec") or 0))).strftime("%H:%M")
                    if dato.get("estimado_local"):
                        eta_txt = ("ETA referencial por Haversine (sin ORS "
                                   "ni tráfico): %s" % eta)
                    else:
                        eta_txt = "ETA estimada por el motor de mapas: %s" % eta
            except Exception:
                eta_txt = ""
            if not eta_txt:
                hora_plan = _hora_visible(proxima.get("llegada"))
                eta_txt = ("ETA según planificación: %s" % hora_plan
                           if hora_plan else "ETA no disponible.")
            creado = pos.get("creado_en") or pos.get("fecha_hora_cliente")
            sello = ""
            minutos = None
            try:
                ahora = datetime.now(creado.tzinfo) if creado.tzinfo else datetime.now()
                minutos = max(0, int((ahora - creado).total_seconds() // 60))
                sello = creado.astimezone().strftime("%d/%m/%Y %H:%M:%S") \
                    if creado.tzinfo else creado.strftime("%d/%m/%Y %H:%M:%S")
            except Exception:
                creado = None
            aviso = ""
            if creado is None or minutos is None:
                aviso = ("⚠ No se pudo verificar la hora de la última señal GPS.\n\n")
            elif minutos > 2:
                aviso = (
                    "⚠ La última señal GPS tiene %d min de antigüedad. "
                    "La ubicación mostrada puede no ser la actual.\n\n" % minutos)
            partes = [
                "Unidad: %s" % placa,
                "Última señal GPS: %s%s" % (
                    sello or "sin fecha",
                    (" (hace %d min)" % minutos) if minutos is not None else ""),
                "",
                "PRÓXIMA LLEGADA",
                "Pedido %s — %s" % (
                    proxima.get("numero_pedido") or "—",
                    proxima.get("cliente_nombre") or "—"),
                "%s, %s" % (
                    proxima.get("direccion") or "—",
                    proxima.get("distrito") or "—"),
                eta_txt,
                "",
                "Paradas pendientes: %d de %d" % (
                    len(pendientes), len(ruta.get("paradas") or [])),
            ]
            if len(tramos) > 1:
                partes.append(
                    "Google Maps la dividirá en %d tramos (máximo 9 paradas "
                    "intermedias por tramo)." % len(tramos))
            partes.extend([
                "",
                "Se abrirá Google Maps desde la ubicación actual, pasando por "
                "las paradas pendientes en orden y terminando en %s." % (
                    base_tramos.get("nombre") or "la tienda"),
                "",
                "¿Abrir esta ruta en Google Maps?",
            ])
            if not messagebox.askyesno(
                    ("Ruta actual · GPS desactualizado" if aviso else "Ruta actual"),
                    aviso + "\n".join(partes), parent=win):
                return
            try:
                import webbrowser
                for tramo in tramos:
                    webbrowser.open(
                        recorrido_maps.url_google_maps(tramo), new=2)
                lbl_estado.configure(
                    text="🗺 Ruta actual de %s abierta · Próxima llegada: "
                         "pedido %s · %s" % (
                             placa, proxima.get("numero_pedido") or "—", eta_txt),
                    text_color="#117a65")
            except Exception as e:
                messagebox.showerror(
                    "Ruta actual",
                    "No se pudo abrir Google Maps:\n%s" % e, parent=win)

        def recalcular_trafico():
            if getattr(self, "_calculando_ruta", False):
                messagebox.showwarning(
                    "Operación en curso",
                    "Espera a que termine el cálculo actual.", parent=win)
                return
            sel = tree.selection()
            if not sel:
                messagebox.showinfo(
                    "Recalcular ruta",
                    "Selecciona una fila de la ruta que deseas recalcular.",
                    parent=win)
                return
            el = elementos[int(sel[0])]
            ruta = el["ruta"]
            try:
                id_ruta = int(ruta.get("id"))
            except Exception:
                messagebox.showerror(
                    "Recalcular ruta", "La ruta seleccionada no es válida.",
                    parent=win)
                return
            bloque = str(ruta.get("bloque") or "").strip()
            viaje_txt = " · ".join(x for x in (
                bloque, "V%s" % (ruta.get("viaje_num") or 1)) if x)
            etiqueta = "%s · %s" % (
                ruta.get("placa") or "Unidad", viaje_txt)
            if not messagebox.askyesno(
                    "Recalcular ruta",
                    "¿Recalcular la ruta %s con los tiempos actuales del motor?\n\n"
                    "Se mantiene la hora de salida programada (%s) y se "
                    "reoptimiza el orden de las mismas paradas.\n\n"
                    "Se mostrará la comparación antes de aplicar."
                    % (etiqueta, _hora_visible(ruta.get("salida")) or "—"),
                    parent=win):
                return
            self._calculando_ruta = True
            lbl_estado.configure(
                text="⏳ Consultando tiempos con OpenRouteService...",
                text_color="#1f538d")

            def tarea(estado):
                estado["res"] = recalcular_ruta.recalcular_ruta_por_trafico(
                    id_ruta, usuario=self.usuario_activo)

            def terminar(estado):
                self._calculando_ruta = False
                try:
                    if not win.winfo_exists():
                        return
                except Exception:
                    return
                if estado.get("error"):
                    messagebox.showerror(
                        "No se pudo recalcular la ruta",
                        str(estado["error"]), parent=win)
                    return
                mostrar_comparacion(estado.get("res") or {})

            ejecutar_en_hilo(win, tarea, al_terminar=terminar)

        def mostrar_comparacion(resultado):
            antes = resultado.get("antes") or {}
            despues = resultado.get("despues") or {}
            bloque = str(antes.get("bloque") or "").strip()
            viaje_txt = " · ".join(x for x in (
                bloque, "V%s" % (antes.get("viaje_num") or 1)) if x)
            etiqueta = "%s · %s" % (antes.get("placa") or "Unidad", viaje_txt)
            if antes == despues:
                messagebox.showinfo(
                    "Recalcular ruta",
                    "La ruta %s ya está en el mejor orden con los tiempos "
                    "del motor; no hay cambios para aplicar." % etiqueta,
                    parent=win)
                return
            lineas = [
                "Ruta: %s" % etiqueta,
                "",
                "ANTES",
                "Regreso: %s   ·   Duración: %d min   ·   Carga: %d min"
                % (antes.get("regreso") or "—",
                   int(antes.get("duracion_min") or 0),
                   int(antes.get("carga_min") or 0)),
                "Distancia: %.2f km" % float(antes.get("distancia_km") or 0),
                "Orden: " + " → ".join(antes.get("orden") or []),
                "",
                "CON LOS TIEMPOS ACTUALES",
                "Regreso: %s   ·   Duración: %d min   ·   Carga: %d min"
                % (despues.get("regreso") or "—",
                   int(despues.get("duracion_min") or 0),
                   int(despues.get("carga_min") or 0)),
                "Distancia: %.2f km" % float(despues.get("distancia_km") or 0),
                "Nuevo orden: " + " → ".join(despues.get("orden") or []),
            ]
            carga = int(despues.get("carga_min") or 0)
            if carga > 120:
                lineas.append("")
                lineas.append(
                    "AVISO: la nueva ruta supera el objetivo de 120 min "
                    "con carga%s." %
                    (" y el máximo de 150 min" if carga > 150 else ""))
            if (resultado.get("plan") or {}).get("matriz_estimada"):
                lineas.extend(["", "⚠ AVISO: este recálculo usa una "
                               "estimación local Haversine porque el motor de "
                               "mapas no respondió. No son tiempos reales de "
                               "OpenRouteService ni incluyen tráfico."])
            lineas.extend(["", "¿Aplicar la ruta recalculada?",
                           "Se mantiene la hora de salida programada."])
            if not messagebox.askyesno(
                    "Aplicar ruta recalculada", "\n".join(lineas), parent=win):
                return
            try:
                recalcular_ruta.aplicar_recalculo(
                    resultado.get("id_ruta"), resultado.get("plan"),
                    usuario=self.usuario_activo)
            except Exception as e:
                messagebox.showerror(
                    "No se pudo aplicar la ruta recalculada", str(e),
                    parent=win)
                return
            self.cargar_datos()
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho",
                    "Recalculó con los tiempos actuales la ruta %s: %s → %s"
                    % (etiqueta, antes.get("regreso") or "—",
                       despues.get("regreso") or "—"))
            except Exception:
                pass
            messagebox.showinfo(
                "Ruta recalculada",
                "La ruta %s fue actualizada. La APP la recibirá en el "
                "siguiente refresco." % etiqueta, parent=win)
            self._recorrido_win = None
            try:
                win.destroy()
            except Exception:
                pass
            self._abrir_recorrido_google_maps()

        cmb_fecha.configure(command=lambda _v=None: pintar())
        cmb_unidad.configure(command=lambda _v=None: pintar())
        tree.bind("<Double-1>", lambda _e: abrir())

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(4, 12))
        ctk.CTkButton(
            pie, text="🌐 Abrir en Google Maps", width=210, height=34,
            font=("Arial", 11, "bold"), fg_color="#1a73e8",
            hover_color="#1558b0", command=abrir
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="📍 Ver ubicación actual", width=205, height=34,
            font=("Arial", 11, "bold"), fg_color="#0f766e",
            hover_color="#115e59", command=ver_ubicacion_actual
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            pie, text="🧭 Ruta y llegada actual", width=220, height=34,
            font=("Arial", 11, "bold"), fg_color="#117a65",
            hover_color="#0e5f50", command=ver_ruta_actual
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            pie, text="🔄 Recalcular ruta", width=190, height=34,
            font=("Arial", 11, "bold"), fg_color="#b9770e",
            hover_color="#935e0b", command=recalcular_trafico
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            pie, text="Cerrar", width=95, height=34,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=cerrar
        ).pack(side="right")
        if errores:
            lbl_estado.configure(
                text="No se pudieron incluir algunas rutas: " + "; ".join(errores[:4]))
        pintar()
        try:
            win.lift()
            win.focus_force()
        except Exception:
            pass

    def _abrir_pdf_pedidos(self):
        """Genera el PDF de preparación para el departamento de Pedidos."""
        try:
            rutas = db.listar_rutas_activas_para_recorrido()
        except Exception as e:
            messagebox.showerror(
                "PDF de Pedidos", str(e), parent=self.winfo_toplevel())
            return
        if not rutas:
            messagebox.showinfo(
                "PDF de Pedidos",
                "No hay rutas activas para generar el PDF.\n\n"
                "Primero genera o aplica una asignación.",
                parent=self.winfo_toplevel())
            return
        fechas_map = {}
        for r in rutas:
            fecha = str(r.get("fecha_entrega") or "")[:10]
            if not fecha:
                continue
            try:
                etiqueta = datetime.strptime(fecha, "%Y-%m-%d").strftime("%d/%m/%Y")
            except Exception:
                etiqueta = fecha
            fechas_map[etiqueta] = fecha
        if not fechas_map:
            messagebox.showinfo(
                "PDF de Pedidos", "Las rutas activas no tienen fecha.",
                parent=self.winfo_toplevel())
            return

        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("PDF para el departamento de Pedidos")
        self._ajustar_ventana(win, 700, 380, minimo_ancho=620, minimo_alto=340)
        try:
            win.transient(self.winfo_toplevel())
            win.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(
            win, text="📄 PDF PARA EL DEPARTAMENTO DE PEDIDOS",
            font=("Arial", 16, "bold"), text_color="#117a65"
        ).pack(anchor="w", padx=16, pady=(14, 4))
        ctk.CTkLabel(
            win,
            text="Genera un PDF por fecha, ordenado por hora de salida. Incluye un "
                 "resumen de viajes y una hoja por unidad/viaje con la hora límite "
                 "de preparación, los pedidos en el orden de entrega, sus productos "
                 "y cantidades.",
            font=("Arial", 10), text_color="#4d5656", justify="left",
            wraplength=660
        ).pack(anchor="w", padx=16, pady=(0, 12))
        barra = ctk.CTkFrame(win, fg_color="transparent")
        barra.pack(fill="x", padx=16, pady=(0, 6))
        ctk.CTkLabel(barra, text="Fecha:", font=("Arial", 11, "bold")
                     ).pack(side="left")
        cmb_fecha = ctk.CTkOptionMenu(
            barra, values=list(fechas_map), width=150, height=32)
        cmb_fecha.pack(side="left", padx=(8, 0))
        cmb_fecha.set(list(fechas_map)[0])
        lbl_info = ctk.CTkLabel(
            win, text="", font=("Arial", 10, "bold"), text_color="#117a65",
            justify="left", wraplength=660, anchor="w")
        lbl_info.pack(fill="x", padx=16, pady=(6, 8))

        def filtrar():
            fecha_iso = fechas_map.get(cmb_fecha.get(), "")
            return [
                r for r in rutas
                if str(r.get("fecha_entrega") or "")[:10] == fecha_iso
            ]

        def actualizar_info():
            rr = filtrar()
            pedidos = sum(len(r.get("paradas") or []) for r in rr)
            productos = sum(
                len(p.get("detalles") or [])
                for r in rr for p in (r.get("paradas") or []))
            unidades = 0.0
            for r in rr:
                for p in r.get("paradas") or []:
                    for d in p.get("detalles") or []:
                        try:
                            unidades += float(d.get("cantidad") or 0)
                        except Exception:
                            pass
            lbl_info.configure(
                text="%d viaje(s) · %d pedido(s) · %d producto(s) · %s unidad(es).\n"
                     "La hora límite de preparación será la hora de salida de cada unidad."
                     % (len(rr), pedidos, productos, ("%g" % unidades)))

        def cerrar():
            try:
                win.grab_release()
            except Exception:
                pass
            try:
                if win.winfo_exists():
                    win.destroy()
            except Exception:
                pass

        def guardar_pdf():
            fecha_iso = fechas_map.get(cmb_fecha.get(), "")
            try:
                datos_frescos = db.listar_rutas_activas_para_recorrido()
            except Exception as e:
                messagebox.showerror(
                    "PDF de Pedidos", "No se pudieron leer las rutas actuales:\n%s" % e,
                    parent=win)
                return
            rr = [
                r for r in datos_frescos
                if str(r.get("fecha_entrega") or "")[:10] == fecha_iso
            ]
            if not rr:
                messagebox.showinfo(
                    "PDF de Pedidos", "No hay rutas para la fecha seleccionada.",
                    parent=win)
                return
            from tkinter import filedialog
            from pathlib import Path
            etiqueta = cmb_fecha.get()
            sello = datetime.now().strftime("%H-%M-%S")
            nombre = "Preparacion_pedidos_%s_%s.pdf" % (
                etiqueta.replace("/", "-"), sello)
            carpeta = Path.home() / "Downloads"
            directorio = str(carpeta) if carpeta.is_dir() else str(Path.home())
            ruta = filedialog.asksaveasfilename(
                parent=win, title="Guardar PDF para el departamento de Pedidos",
                initialdir=directorio, initialfile=nombre,
                defaultextension=".pdf", filetypes=[("Archivo PDF", "*.pdf")])
            if not ruta:
                return
            ruta_original = ruta
            try:
                destino = Path(ruta)
                if destino.exists():
                    sufijo = datetime.now().strftime("%H-%M-%S")
                    base = destino.with_suffix("")
                    candidato = Path("%s_%s%s" % (base, sufijo, destino.suffix or ".pdf"))
                    contador = 2
                    while candidato.exists():
                        candidato = Path("%s_%s_%d%s" % (
                            base, sufijo, contador, destino.suffix or ".pdf"))
                        contador += 1
                    ruta = str(candidato)
                    aviso_version = (
                        "El archivo elegido ya existía. Para que el visor no "
                        "muestre la copia anterior, esta versión se guardó como:\n%s"
                        % ruta)
                else:
                    aviso_version = ""
            except Exception:
                ruta = ruta_original
                aviso_version = ""
            try:
                import despacho_pdf_pedidos as pdf_pedidos
                resultado = pdf_pedidos.generar_pdf_pedidos(
                    ruta, fecha_iso, rr)
            except Exception as e:
                messagebox.showerror(
                    "PDF de Pedidos",
                    "No se pudo generar el PDF:\n%s" % e, parent=win)
                return
            abrir = messagebox.askyesno(
                "PDF guardado",
                "Se generó el PDF con %d viaje(s) y %d pedido(s):\n\n%s\n\n"
                "%s\n\n¿Deseas abrirlo ahora?" % (
                    resultado.get("rutas", 0), resultado.get("pedidos", 0),
                    resultado.get("ruta", ruta), aviso_version),
                parent=win)
            if abrir:
                try:
                    import webbrowser
                    webbrowser.open(
                        Path(resultado["ruta"]).resolve().as_uri(), new=2)
                except Exception:
                    pass
            cerrar()

        cmb_fecha.configure(command=lambda _v=None: actualizar_info())
        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(8, 12))
        ctk.CTkButton(
            pie, text="📄 Guardar PDF", width=170, height=34,
            font=("Arial", 11, "bold"), fg_color="#117a65",
            hover_color="#0e5f50", command=guardar_pdf
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="Cerrar", width=95, height=34,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=cerrar
        ).pack(side="right")
        win.protocol("WM_DELETE_WINDOW", cerrar)
        actualizar_info()
        try:
            win.focus_force()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Planificación de rutas con OpenRouteService (tiempo base de la red)
    # ------------------------------------------------------------------
    def _cerrar_planificador_rutas(self):
        if self._calculando_ruta:
            try:
                if not messagebox.askyesno(
                        "Cálculo en curso",
                        "Se está calculando una ruta. ¿Cerrar la ventana de todos modos?",
                        parent=self._ruta_win or self.winfo_toplevel()):
                    return
            except Exception:
                return
            self._calculando_ruta = False
        win = self._ruta_win
        self._ruta_win = None
        self._ruta_resultados = None
        self._ruta_btn_calcular = None
        self._ruta_lbl_estado = None
        try:
            if win is not None and win.winfo_exists():
                win.destroy()
        except Exception:
            pass

    def _abrir_planificador_rutas(self):
        """Ventana para ordenar las paradas de cada móvil y fecha."""
        if self._ruta_win is not None:
            try:
                if self._ruta_win.winfo_exists():
                    self._ruta_win.deiconify()
                    self._ruta_win.lift()
                    self._ruta_win.focus_force()
                    return
            except Exception:
                pass
        pedidos = db.listar_pedidos_para_ruta()
        if not pedidos:
            messagebox.showinfo(
                "Planificar rutas",
                "No hay pedidos pendientes asignados a móviles. "
                "Asigne primero los pedidos a una unidad.",
                parent=self.winfo_toplevel())
            return

        def iso_fecha(valor):
            try:
                return valor.isoformat()[:10]
            except Exception:
                return str(valor or "")[:10]

        fechas = sorted({iso_fecha(p.get("fecha_entrega")) for p in pedidos
                         if p.get("fecha_entrega")})
        unidades = sorted({str(p.get("placa") or "") for p in pedidos
                           if p.get("placa")})
        if not fechas or not unidades:
            messagebox.showinfo(
                "Planificar rutas",
                "No hay pedidos con fecha y móvil para planificar.",
                parent=self.winfo_toplevel())
            return
        etiqueta_fecha = {}
        for f in fechas:
            try:
                etiqueta_fecha[f] = _fecha_visible(datetime.strptime(f, "%Y-%m-%d").date())
            except Exception:
                etiqueta_fecha[f] = f

        win = ctk.CTkToplevel(self.winfo_toplevel())
        self._ruta_win = win
        win.title("Planificación de rutas")
        self._ajustar_ventana(win, 1280, 760, minimo_ancho=1040, minimo_alto=620)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass
        win.protocol("WM_DELETE_WINDOW", self._cerrar_planificador_rutas)

        ctk.CTkLabel(
            win, text="🗺 PLANIFICACIÓN DE RUTAS",
            font=("Arial", 17, "bold"), text_color="#d35400"
        ).pack(anchor="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="OpenRouteService calcula los tiempos de viaje (sin tráfico en vivo). La salida se calcula "
                 "hacia atrás para ubicar las entregas dentro de la jornada "
                 "flexible. Las horas del archivo son solo referencia, no una "
                 "obligación. Para llegar a la primera entrega, el móvil puede "
                 "salir antes del inicio de la jornada. "
                 "Cada viaje dura como máximo 2 horas desde la salida hasta "
                 "terminar la última entrega; si hace falta, el móvil regresa "
                 "a la tienda a cargar y sale en otro viaje.",
            font=("Arial", 10), text_color="#4d5656", justify="left",
            wraplength=1200
        ).pack(anchor="w", padx=16, pady=(0, 10))

        filtros = ctk.CTkFrame(win, fg_color="transparent")
        filtros.pack(fill="x", padx=16, pady=(0, 6))
        ctk.CTkLabel(filtros, text="Fecha:", font=("Arial", 10, "bold")
                     ).pack(side="left")
        cmb_fecha = ctk.CTkOptionMenu(
            filtros, values=[etiqueta_fecha[f] for f in fechas],
            width=125, height=30)
        hoy_iso = datetime.now().date().isoformat()
        fecha_inicial = hoy_iso if hoy_iso in fechas else fechas[0]
        cmb_fecha.set(etiqueta_fecha[fecha_inicial])
        cmb_fecha.pack(side="left", padx=(6, 16))
        ctk.CTkLabel(filtros, text="Móvil:", font=("Arial", 10, "bold")
                     ).pack(side="left")
        cmb_unidad = ctk.CTkOptionMenu(
            filtros, values=["Todos"] + unidades, width=145, height=30)
        cmb_unidad.set("Todos")
        cmb_unidad.pack(side="left", padx=(6, 16))
        ctk.CTkLabel(filtros, text="Jornada flexible:", font=("Arial", 10, "bold")
                     ).pack(side="left")
        cmb_jornada = ctk.CTkOptionMenu(
            filtros, values=["08:00 a 20:00", "07:00 a 21:00",
                             "06:00 a 22:00", "00:00 a 23:59"],
            width=132, height=30)
        cmb_jornada.set("08:00 a 20:00")
        cmb_jornada.pack(side="left", padx=(6, 10))
        ctk.CTkLabel(filtros, text="Servicio:",
                     font=("Arial", 10)).pack(side="left")
        cmb_serv = ctk.CTkOptionMenu(
            filtros, values=["5", "10", "15"], width=68, height=30)
        cmb_serv.set("5")
        cmb_serv.pack(side="left", padx=(6, 4))
        ctk.CTkLabel(filtros, text="min por parada",
                     font=("Arial", 10)).pack(side="left")
        btn_calc = ctk.CTkButton(
            filtros, text="🧭 Calcular rutas", width=150, height=32,
            font=("Arial", 10, "bold"), fg_color="#d35400",
            hover_color="#a04000")
        btn_calc.pack(side="right")
        self._ruta_btn_calcular = btn_calc

        self._ruta_lbl_estado = ctk.CTkLabel(
            win, text="", font=("Arial", 10, "bold"), text_color="#1f538d"
        )
        self._ruta_lbl_estado.pack(anchor="w", padx=16, pady=(2, 6))
        self._ruta_resultados = ctk.CTkScrollableFrame(
            win, fg_color="#eef2f5", corner_radius=8)
        self._ruta_resultados.pack(fill="both", expand=True, padx=14, pady=(0, 8))

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(0, 10))
        ctk.CTkLabel(
            pie,
            text="Hora ref. = hora del archivo, solo referencia en jornada flexible · "
                 "Llega = ETA del motor de mapas · Entrega = inicio de descarga. "
                 "La ruta es una propuesta; no guarda ni modifica pedidos.",
            font=("Arial", 9, "italic"), text_color="#6c757d"
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="Cerrar", width=95, height=28,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=self._cerrar_planificador_rutas
        ).pack(side="right")

        self._ruta_datos_pedidos = pedidos

        def pintar_ayuda():
            cont = self._ruta_resultados
            if cont is None:
                return
            for w in cont.winfo_children():
                w.destroy()
            ctk.CTkLabel(
                cont,
                text="Seleccione la fecha y el móvil y pulse «🧭 Calcular rutas».\n\n"
                     "· La ruta empieza y termina en la tienda central.\n"
                     "· Solo se incluyen pedidos asignados y todavía no entregados.\n"
                     "· Las ubicaciones «revisar» se incluyen y se avisan; "
                     "las aproximadas usan calle/distrito, sin número.\n"
                     "· Se consume cuota de OpenRouteService por la matriz de tiempos.",
                font=("Arial", 11), justify="left", text_color="#34495e"
            ).pack(anchor="w", padx=18, pady=18)

        def calcular():
            if self._calculando_ruta:
                return
            etiqueta = cmb_fecha.get()
            fecha_iso = next((f for f in fechas if etiqueta_fecha[f] == etiqueta), "")
            if not fecha_iso:
                messagebox.showwarning("Fecha", "Seleccione una fecha válida.", parent=win)
                return
            placa_sel = cmb_unidad.get()
            sel = [p for p in self._ruta_datos_pedidos
                   if iso_fecha(p.get("fecha_entrega")) == fecha_iso
                   and (placa_sel == "Todos" or p.get("placa") == placa_sel)]
            if not sel:
                messagebox.showinfo(
                    "Sin pedidos",
                    "No hay pedidos pendientes asignados para esa fecha y móvil.",
                    parent=win)
                return
            grupos_dict = {}
            for p in sel:
                grupos_dict.setdefault(str(p.get("placa") or ""), []).append(p)
            grupos = []
            try:
                fecha_obj = datetime.strptime(fecha_iso, "%Y-%m-%d").date()
            except Exception:
                fecha_obj = None
            for placa, lista in sorted(grupos_dict.items()):
                grupos.append({
                    "placa": placa, "paradas": lista, "fecha": fecha_obj,
                    "departure_time": rutas.hora_para_trafico(fecha_obj, lista)
                    if fecha_obj else None,
                })
            base = None
            for punto in db.listar_puntos_partida():
                if punto.get("latitud") is None or punto.get("longitud") is None:
                    continue
                if base is None or punto.get("es_principal"):
                    base = punto
            if base is None:
                messagebox.showwarning(
                    "Punto de partida",
                    "No hay un punto de partida con coordenadas. "
                    "Configúrelo en «Unidades de despacho».",
                    parent=win)
                return
            serv = int(cmb_serv.get())
            try:
                ji, jf = [x.strip() for x in cmb_jornada.get().split(" a ", 1)]
            except Exception:
                messagebox.showwarning("Jornada", "Seleccione una jornada válida.",
                                       parent=win)
                return
            elementos = sum((len(g["paradas"]) + 1) ** 2 for g in grupos)
            texto = (
                "Se consultará OpenRouteService para %d ruta(s) y %d parada(s).\n"
                "Matriz aproximada: %d elementos.\n\n"
                "Puede consumir cuota de OpenRouteService.\n"
                "Si el servicio no responde, se usará una estimación local "
                "Haversine y se avisará en los resultados."
                % (len(grupos), len(sel), elementos))
            if fecha_obj is not None and fecha_obj < datetime.now().date():
                texto += (
                    "\n\n⚠ La fecha ya pasó: se usarán los tiempos base "
                    "actuales del motor, no los de esa fecha.")
            if not messagebox.askyesno(
                    "Calcular rutas con OpenRouteService", texto, parent=win):
                return

            self._calculando_ruta = True
            try:
                btn_calc.configure(state="disabled")
            except Exception:
                pass
            self._ruta_lbl_estado.configure(
                text="⏳ Calculando ruta(s) con OpenRouteService...",
                text_color="#1f538d")
            for w in self._ruta_resultados.winfo_children():
                w.destroy()
            ctk.CTkLabel(
                self._ruta_resultados,
                text="Consultando tiempos y optimizando la secuencia...",
                font=("Arial", 11), text_color="#1f538d"
            ).pack(anchor="w", padx=18, pady=18)

            def tarea(estado):
                resultados = []
                for i, g in enumerate(grupos):
                    estado["actual"] = g["placa"]
                    estado["progreso"] = i + 1
                    estado["total"] = len(grupos)
                    try:
                        jornada = rutas.planificar_jornada(
                            base, g["paradas"], fecha=g["fecha"],
                            servicio_min=serv, jornada_inicio=ji,
                            jornada_fin=jf,
                            departure_time=g.get("departure_time"))
                        for viaje in jornada.get("viajes") or []:
                            viaje["placa"] = g["placa"]
                            viaje["trafico_previsto"] = bool(g.get("departure_time"))
                            viaje["servicio"] = serv
                            resultados.append({"ok": True, "resultado": viaje,
                                               "placa": g["placa"]})
                    except Exception as e:
                        resultados.append({
                            "ok": False, "placa": g["placa"],
                            "error": str(e), "fecha": g["fecha"]})
                estado["resultados"] = resultados

            def aplicar(estado):
                try:
                    self._ruta_lbl_estado.configure(
                        text="⏳ Calculando ruta %d de %d: %s..." % (
                            estado.get("progreso") or 0,
                            estado.get("total") or len(grupos),
                            estado.get("actual") or ""),
                        text_color="#1f538d")
                except Exception:
                    pass

            def terminar(estado):
                self._calculando_ruta = False
                try:
                    if win.winfo_exists():
                        btn_calc.configure(state="normal")
                except Exception:
                    pass
                if not win.winfo_exists():
                    return
                if estado.get("error"):
                    self._ruta_lbl_estado.configure(
                        text="Error calculando rutas: " + str(estado["error"]),
                        text_color="#c0392b")
                    messagebox.showerror(
                        "Error de rutas", str(estado["error"]), parent=win)
                    return
                resultados = estado.get("resultados") or []
                self._pintar_resultados_rutas(resultados, win)

            ejecutar_en_hilo(win, tarea, aplicar=aplicar, al_terminar=terminar)

        btn_calc.configure(command=calcular)
        pintar_ayuda()
        try:
            win.lift()
            win.focus_force()
        except Exception:
            pass

    def _pintar_resultados_rutas(self, resultados, win):
        """Dibuja las tarjetas de rutas devueltas por el hilo de cálculo."""
        cont = self._ruta_resultados
        if cont is None or not win.winfo_exists():
            return
        for w in cont.winfo_children():
            w.destroy()
        if not resultados:
            ctk.CTkLabel(cont, text="No se obtuvieron resultados.",
                         font=("Arial", 11), text_color="#c0392b"
                         ).pack(anchor="w", padx=18, pady=18)
            return
        exitos = sum(1 for x in resultados if x.get("ok"))
        moviles = sorted({str(x.get("placa") or "") for x in resultados
                          if x.get("ok")})
        self._ruta_lbl_estado.configure(
            text="Cálculo terminado: %d viaje(s) en %d móvil(es), %d resultado(s)."
                 % (exitos, len(moviles), len(resultados)),
            text_color="#1e7c2b" if exitos == len(resultados) else "#a04000")
        estimados_local = sum(
            1 for item in resultados
            if item.get("ok")
            and (item.get("resultado") or {}).get("matriz_estimada"))
        if estimados_local:
            ctk.CTkLabel(
                cont,
                text="⚠ %d viaje(s) usaron una estimación local Haversine "
                     "porque el motor de mapas no respondió. Son tiempos "
                     "referenciales, no de OpenRouteService ni con tráfico; "
                     "revisa antes de usarlos." % estimados_local,
                font=("Arial", 10, "bold"), text_color="#9a6700",
                justify="left", wraplength=1120
            ).pack(anchor="w", padx=8, pady=(0, 6))

        for item in resultados:
            if not item.get("ok"):
                card = ctk.CTkFrame(cont, fg_color="#fff4f0", corner_radius=8)
                card.pack(fill="x", padx=6, pady=(4, 8))
                ctk.CTkLabel(
                    card, text="❌ %s — no se pudo calcular la ruta" %
                               (item.get("placa") or ""),
                    font=("Arial", 13, "bold"), text_color="#c0392b"
                ).pack(anchor="w", padx=14, pady=(12, 3))
                ctk.CTkLabel(
                    card, text=str(item.get("error") or "Error desconocido"),
                    font=("Arial", 10), justify="left", wraplength=1120,
                    text_color="#7b241c"
                ).pack(anchor="w", padx=14, pady=(0, 12))
                continue

            r = item.get("resultado") or {}
            card = ctk.CTkFrame(cont, fg_color="#ffffff", corner_radius=8)
            card.pack(fill="x", padx=6, pady=(4, 10))
            encabezado = ctk.CTkFrame(card, fg_color="transparent")
            encabezado.pack(fill="x", padx=14, pady=(10, 0))
            ctk.CTkLabel(
                encabezado,
                text="🚚 %s · Viaje %s/%s · %s · %d paradas" % (
                    r.get("placa") or "", r.get("viaje_num") or 1,
                    r.get("total_viajes") or 1, _fecha_visible(r.get("fecha")),
                    len(r.get("paradas") or [])),
                font=("Arial", 14, "bold"), text_color="#1f538d"
            ).pack(side="left")
            ctk.CTkLabel(
                encabezado,
                text="Salida recomendada: %s  →  Regreso aprox.: %s" % (
                    r.get("salida") or "", r.get("regreso") or ""),
                font=("Arial", 12, "bold"), text_color="#d35400"
            ).pack(side="right")

            resumen = (
                "Tiempo con carga: %s min (máx. %s min)  ·  "
                "Duración con regreso: %d min  ·  Distancia: %.1f km  ·  "
                "Tiempo base: %s  ·  Jornada: %s a %s  ·  Servicio: %s min"
                % (r.get("carga_min", 0),
                   r.get("limite_carga_min") or 120,
                   int(r.get("duracion_min") or 0),
                   float(r.get("distancia_km") or 0),
                   ("estimación local Haversine" if r.get("matriz_estimada")
                    else ("sin tráfico en vivo" if r.get("trafico_previsto")
                          else "del motor de mapas")),
                   r.get("jornada_inicio") or "08:00",
                   r.get("jornada_fin") or "20:00",
                   r.get("servicio")))
            ctk.CTkLabel(
                card, text=resumen, font=("Arial", 10),
                text_color="#4d5656", justify="left", wraplength=1150
            ).pack(anchor="w", padx=14, pady=(3, 2))
            if (r.get("revisar") or 0) > 0:
                ctk.CTkLabel(
                    card,
                    text="⚠ %d dirección(es) marcada(s) «revisar»: los tiempos "
                         "de esas paradas son referenciales. Corríjalas antes de salir."
                         % int(r.get("revisar") or 0),
                    font=("Arial", 10, "bold"), text_color="#9a6700"
                ).pack(anchor="w", padx=14, pady=(0, 3))
            if (r.get("aproximadas") or 0) > 0:
                ctk.CTkLabel(
                    card,
                    text="⚠ %d dirección(es) tienen ubicación aproximada "
                         "(calle y distrito, sin número de puerta): los tiempos "
                         "son referenciales. Confirma el pin antes de salir." %
                         int(r.get("aproximadas") or 0),
                    font=("Arial", 10, "bold"), text_color="#9a6700"
                ).pack(anchor="w", padx=14, pady=(0, 3))

            contenedor = tk.Frame(card, background="#ffffff")
            contenedor.pack(fill="x", padx=12, pady=(3, 10))
            columnas = ("n", "pedido", "cliente", "distrito", "cita",
                        "llega", "entrega", "viaje", "espera", "geo")
            encabezados = ("#", "Pedido", "Cliente", "Distrito", "Hora ref.",
                           "Llega", "Entrega", "Viaje", "Espera", "Ubicación")
            anchos = (36, 100, 220, 125, 72, 58, 68, 58, 58, 80)
            tree = ttk.Treeview(contenedor, columns=columnas, show="headings",
                                height=min(len(r.get("paradas") or []), 14),
                                style="Despacho.Treeview")
            for col, titulo, ancho in zip(columnas, encabezados, anchos):
                tree.heading(col, text=titulo)
                tree.column(col, width=ancho, anchor="w",
                            stretch=(col in ("cliente", "distrito")))
            tree.tag_configure("revisar", background="#fff3cd", foreground="#7a4b00")
            tree.tag_configure("ubicacion_aproximada", background="#fff3cd",
                               foreground="#7a4b00")
            sb = ttk.Scrollbar(contenedor, orient="vertical", command=tree.yview)
            tree.configure(yscrollcommand=sb.set)
            tree.pack(side="left", fill="x", expand=True)
            sb.pack(side="right", fill="y")
            for x in r.get("paradas") or []:
                tree.insert("", tk.END, values=(
                    x.get("orden"), x.get("numero_pedido"),
                    str(x.get("cliente_nombre") or "")[:32],
                    str(x.get("distrito") or "")[:20], x.get("hora_cita"),
                    x.get("llegada"), x.get("inicio_entrega"),
                    "%s min" % x.get("viaje_min"),
                    "%s min" % x.get("espera_min"),
                    "Aprox." if x.get("aproximada") else (
                        "Revisar" if x.get("revisar") else "OK"),
                ), tags=(
                    ("ubicacion_aproximada",) if x.get("aproximada")
                    else (("revisar",) if x.get("revisar") else ())))
        ctk.CTkLabel(
            cont,
            text="El orden mostrado es la secuencia calculada. La salida es la más "
                 "tardía que todavía permite llegar a todas las citas. Cada viaje "
                 "empieza y termina en la tienda; el regreso no cuenta dentro del "
                 "límite de 2 h de comida.",
            font=("Arial", 9, "italic"), text_color="#6c757d"
        ).pack(anchor="w", padx=8, pady=(0, 10))

    # ------------------------------------------------------------------
    # Seguimiento de eventos y fotos enviadas por la app
    # ------------------------------------------------------------------
    def _fecha_hora_local(self, valor):
        if not valor:
            return ""
        try:
            if isinstance(valor, datetime):
                if valor.tzinfo is not None:
                    valor = valor.astimezone()
                return valor.strftime("%d/%m/%Y %H:%M:%S")
            return str(valor)
        except Exception:
            return str(valor)

    def _abrir_seguimiento(self):
        if self._seg_win is not None and self._seg_win.winfo_exists():
            self._seg_win.deiconify()
            self._seg_win.lift()
            self._seg_win.focus_force()
            self._seg_cargar()
            return

        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("Seguimiento de pedidos y evidencias")
        self._seg_win = win
        self._ajustar_ventana(win, 1220, 720, minimo_ancho=1000, minimo_alto=600)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass
        win.protocol("WM_DELETE_WINDOW", self._cerrar_seguimiento)

        ctk.CTkLabel(
            win, text="SEGUIMIENTO DE PEDIDOS Y EVIDENCIAS",
            font=("Arial", 17, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(
            win,
            text="Un pedido por fila. La llegada guarda la foto; la entrega y el fallo aparecen en la misma fila.",
            font=("Arial", 10), text_color="#6c757d"
        ).pack(anchor="w", padx=16, pady=(0, 8))

        barra = ctk.CTkFrame(win, fg_color="transparent")
        barra.pack(fill="x", padx=16, pady=(0, 6))
        ctk.CTkLabel(barra, text="Evento:",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(0, 4))
        self._seg_filtro_tipo = ctk.CTkOptionMenu(
            barra, values=["Todos", "Llegada", "Entrega", "Fallo", "Incidencia"],
            width=145, height=30, command=lambda _v=None: self._seg_cargar()
        )
        self._seg_filtro_tipo.set("Todos")
        self._seg_filtro_tipo.pack(side="left", padx=(0, 14))
        ctk.CTkLabel(barra, text="Móvil:",
                     font=("Arial", 10, "bold")).pack(side="left", padx=(0, 4))
        placas = ["Todas"]
        for u in self._moviles_despacho or []:
            placa = str(u.get("placa") or "").strip()
            if placa and placa not in placas:
                placas.append(placa)
        self._seg_filtro_movil = ctk.CTkOptionMenu(
            barra, values=placas, width=190, height=30,
            command=lambda _v=None: self._seg_cargar()
        )
        self._seg_filtro_movil.set("Todas")
        self._seg_filtro_movil.pack(side="left", padx=(0, 14))
        ctk.CTkButton(
            barra, text="🔄 Actualizar", width=125, height=30,
            fg_color="#1f538d", hover_color="#163b65",
            command=self._seg_cargar
        ).pack(side="left")
        self._seg_resumen = ctk.CTkLabel(
            barra, text="", font=("Arial", 10), text_color="#495057"
        )
        self._seg_resumen.pack(side="left", padx=(14, 0))

        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=16, pady=(0, 6))
        columnas = ("ultima", "pedido", "cliente", "movil", "ultimo",
                    "estado", "llegada", "cierre", "observacion", "foto")
        self._seg_tree = ttk.Treeview(
            marco, columns=columnas, show="headings",
            style="Despacho.Treeview", selectmode="browse"
        )
        definiciones = (
            ("ultima", "Último cambio", 145, "center"),
            ("pedido", "Pedido", 105, "center"),
            ("cliente", "Cliente", 180, "w"),
            ("movil", "Móvil", 85, "center"),
            ("ultimo", "Último evento", 95, "center"),
            ("estado", "Estado", 95, "center"),
            ("llegada", "Llegada", 85, "center"),
            ("cierre", "Entrega/Fallo", 90, "center"),
            ("observacion", "Observación", 205, "w"),
            ("foto", "Foto", 50, "center"),
        )
        for clave, titulo, ancho, alineacion in definiciones:
            self._seg_tree.heading(clave, text=titulo, anchor="center")
            self._seg_tree.column(clave, width=ancho, anchor=alineacion,
                                  stretch=(clave == "observacion"))
        scroll = ttk.Scrollbar(marco, orient="vertical",
                               command=self._seg_tree.yview)
        self._seg_tree.configure(yscrollcommand=scroll.set)
        self._seg_tree.pack(side="left", fill="both", expand=True)
        scroll.pack(side="right", fill="y")
        self._seg_tree.bind("<Double-1>", lambda _e: self._seg_ver_foto())
        self._seg_tree.bind("<Return>", lambda _e: self._seg_ver_foto())

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(0, 12))
        ctk.CTkButton(
            pie, text="📸 Ver foto", width=135, height=32,
            fg_color="#8e44ad", hover_color="#732d91",
            command=self._seg_ver_foto
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="💾 Guardar foto", width=140, height=32,
            fg_color="#0f766e", hover_color="#115e59",
            command=self._seg_guardar_foto_seleccionada
        ).pack(side="left", padx=(8, 0))
        ctk.CTkLabel(
            pie, text="Doble clic en una fila para ver la evidencia.",
            font=("Arial", 10), text_color="#6c757d"
        ).pack(side="left", padx=(14, 0))
        ctk.CTkButton(
            pie, text="Cerrar", width=95, height=32,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=self._cerrar_seguimiento
        ).pack(side="right")

        self._seg_cargar()
        self._seg_programar()
        try:
            win.focus_force()
        except Exception:
            pass

    def _cerrar_seguimiento(self):
        if self._seg_after is not None and self._seg_win is not None:
            try:
                self._seg_win.after_cancel(self._seg_after)
            except Exception:
                pass
        self._seg_after = None
        if self._seg_win is not None:
            try:
                self._seg_win.destroy()
            except Exception:
                pass
        self._seg_win = None
        self._seg_tree = None
        self._seg_eventos = {}

    def _seg_programar(self):
        if self._seg_win is None:
            return
        try:
            self._seg_after = self._seg_win.after(10000, self._seg_auto)
        except Exception:
            self._seg_after = None

    def _seg_auto(self):
        if self._seg_win is None or not self._seg_win.winfo_exists():
            return
        self._seg_cargar()
        self._seg_programar()

    def _seg_ts(self, evento):
        valor = (evento or {}).get("creado_en") or (evento or {}).get("fecha_hora")
        if isinstance(valor, datetime):
            if valor.tzinfo is None:
                valor = valor.replace(tzinfo=timezone.utc)
            return valor
        return datetime.min.replace(tzinfo=timezone.utc)

    def _seg_hora(self, evento):
        if not evento:
            return "—"
        valor = evento.get("fecha_hora") or evento.get("creado_en")
        if isinstance(valor, datetime):
            if valor.tzinfo is not None:
                valor = valor.astimezone()
            return valor.strftime("%H:%M:%S")
        return "—"

    def _seg_cargar(self):
        if self._seg_tree is None or self._seg_win is None:
            return
        if not self._seg_win.winfo_exists():
            return
        map_tipos = {
            "Llegada": "llegada", "Entrega": "entrega",
            "Fallo": "fallo", "Incidencia": "incidencia",
        }
        tipo_filtro = map_tipos.get(
            self._seg_filtro_tipo.get() if self._seg_filtro_tipo else "Todos", "")
        placa = self._seg_filtro_movil.get() if self._seg_filtro_movil else "Todas"
        eventos = db.listar_eventos_app(limite=1000)
        if placa and placa != "Todas":
            eventos = [e for e in eventos if (e.get("placa") or "") == placa]

        # Un pedido puede tener varios eventos (llegada y entrega). En esta
        # vista se muestra UNA fila por pedido, con las horas de cada evento.
        grupos = {}
        for evento in eventos:
            if evento.get("id_pedido"):
                clave = "p-%s" % evento["id_pedido"]
            else:
                clave = "e-%s" % evento["id"]
            grupos.setdefault(clave, []).append(evento)

        etiquetas = {
            "llegada": "Llegada", "entrega": "Entrega", "fallo": "Fallo",
            "incidencia": "Incidencia", "inicio_ruta": "Inicio ruta",
        }
        filas = []
        for clave, lista in grupos.items():
            ordenados = sorted(lista, key=self._seg_ts, reverse=True)
            ultimo = ordenados[0]
            por_tipo = {}
            for ev in ordenados:
                por_tipo.setdefault(ev.get("tipo") or "", ev)
            if tipo_filtro and tipo_filtro not in por_tipo:
                continue
            llegada = por_tipo.get("llegada")
            cierre = por_tipo.get("entrega") or por_tipo.get("fallo")
            foto_evento = next(
                (ev for ev in ordenados if ev.get("tiene_foto")), None)
            observacion = ""
            for ev in ordenados:
                if (ev.get("observacion") or "").strip():
                    observacion = ev["observacion"].strip()
                    break
            filas.append({
                "clave": clave,
                "id_pedido": ultimo.get("id_pedido"),
                "numero_pedido": ultimo.get("numero_pedido") or "",
                "cliente_nombre": next(
                    (e.get("cliente_nombre") for e in ordenados
                     if e.get("cliente_nombre")), "") or "",
                "placa": next(
                    (e.get("placa") or e.get("username") for e in ordenados
                     if e.get("placa") or e.get("username")), "") or "",
                "estado_pedido": ultimo.get("estado_pedido") or "",
                "ultimo": ultimo,
                "ultimo_tipo": ultimo.get("tipo") or "",
                "llegada": llegada,
                "cierre": cierre,
                "observacion": observacion,
                "tiene_foto": bool(foto_evento),
                "foto_evento_id": foto_evento["id"] if foto_evento else None,
                "tipos": set(por_tipo.keys()),
                "eventos": ordenados,
            })
        filas.sort(key=lambda f: self._seg_ts(f["ultimo"]), reverse=True)

        seleccion = ""
        try:
            sel = self._seg_tree.selection()
            seleccion = sel[0] if sel else ""
        except Exception:
            pass
        for iid in self._seg_tree.get_children():
            self._seg_tree.delete(iid)
        self._seg_eventos = {}
        for fila in filas:
            iid = fila["clave"]
            self._seg_eventos[iid] = fila
            observacion = (fila.get("observacion") or "").strip()
            if len(observacion) > 70:
                observacion = observacion[:69] + "…"
            self._seg_tree.insert(
                "", "end", iid=iid,
                values=(
                    self._fecha_hora_local(fila["ultimo"].get("fecha_hora")),
                    ("#" + fila["numero_pedido"]) if fila.get("numero_pedido") else "—",
                    fila.get("cliente_nombre") or "—",
                    fila.get("placa") or "—",
                    etiquetas.get(fila.get("ultimo_tipo") or "",
                                  fila.get("ultimo_tipo") or ""),
                    fila.get("estado_pedido") or "—",
                    self._seg_hora(fila.get("llegada")),
                    self._seg_hora(fila.get("cierre")),
                    observacion or "—",
                    "Sí" if fila.get("tiene_foto") else "No",
                ),
            )
        if seleccion and self._seg_tree.exists(seleccion):
            self._seg_tree.selection_set(seleccion)

        entregas = sum(1 for f in filas if "entrega" in f["tipos"])
        llegadas = sum(1 for f in filas if "llegada" in f["tipos"])
        fotos = sum(1 for f in filas if f.get("tiene_foto"))
        total_eventos = sum(len(f["eventos"]) for f in filas)
        self._seg_resumen.configure(
            text="Pedidos: %d · Eventos: %d · Entregas: %d · Llegadas: %d · Fotos: %d"
                 % (len(filas), total_eventos, entregas, llegadas, fotos)
        )

    def _seg_evento_seleccionado(self):
        if self._seg_tree is None:
            return None
        sel = self._seg_tree.selection()
        if not sel:
            return None
        return self._seg_eventos.get(sel[0])

    def _seg_ver_foto(self):
        fila = self._seg_evento_seleccionado()
        if not fila:
            messagebox.showinfo("Seguimiento",
                                "Selecciona un pedido de la tabla.",
                                parent=self._seg_win or self.winfo_toplevel())
            return
        if not fila.get("tiene_foto"):
            messagebox.showinfo(
                "Seguimiento",
                "Este pedido no tiene foto. La llegada es la que guarda la evidencia fotográfica.",
                parent=self._seg_win or self.winfo_toplevel())
            return
        datos = db.obtener_foto_evento(fila.get("foto_evento_id"))
        if not datos or not datos.get("foto_base64"):
            messagebox.showwarning("Seguimiento",
                                   "La foto ya no está disponible en Supabase.",
                                   parent=self._seg_win or self.winfo_toplevel())
            return
        self._mostrar_visor_foto(datos)

    def _seg_decodificar_foto(self, datos):
        foto = str(datos.get("foto_base64") or "").strip()
        if foto.startswith("data:") and "," in foto:
            foto = foto.split(",", 1)[1]
        return base64.b64decode(foto)

    def _mostrar_visor_foto(self, datos, parent=None):
        padre = parent or self._seg_win or self.winfo_toplevel()
        try:
            raw = self._seg_decodificar_foto(datos)
            imagen = Image.open(io.BytesIO(raw))
            imagen = ImageOps.exif_transpose(imagen).convert("RGB")
            imagen.thumbnail((900, 560))
        except Exception as e:
            messagebox.showerror("Seguimiento",
                                 "No se pudo abrir la foto: %s" % e,
                                 parent=padre)
            return

        visor = ctk.CTkToplevel(padre)
        visor.title("Evidencia fotográfica")
        self._ajustar_ventana(visor, 980, 760, minimo_ancho=800, minimo_alto=620)
        try:
            visor.transient(padre)
        except Exception:
            pass
        ctk.CTkLabel(
            visor, text="EVIDENCIA FOTOGRÁFICA",
            font=("Arial", 17, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=16, pady=(14, 4))
        ctk.CTkLabel(
            visor,
            text="#%s · %s · %s · %s" % (
                datos.get("numero_pedido") or "Sin pedido",
                datos.get("cliente_nombre") or "Sin cliente",
                datos.get("tipo") or "",
                self._fecha_hora_local(datos.get("fecha_hora"))),
            font=("Arial", 11, "bold"), text_color="#495057"
        ).pack(anchor="w", padx=16, pady=(0, 8))
        ctk_img = ctk.CTkImage(
            light_image=imagen, dark_image=imagen,
            size=(imagen.width, imagen.height))
        visor._imagen = ctk_img
        ctk.CTkLabel(visor, image=ctk_img, text="").pack(
            padx=16, pady=(0, 8))
        if datos.get("observacion"):
            ctk.CTkLabel(
                visor, text="Observación: " + str(datos.get("observacion")),
                font=("Arial", 11), text_color="#495057", wraplength=900
            ).pack(anchor="w", padx=16, pady=(0, 8))

        info = ctk.CTkLabel(
            visor, text="", font=("Arial", 10), text_color="#6c757d",
            wraplength=900
        )
        info.pack(anchor="w", padx=16, pady=(0, 6))

        def guardar(eliminar=False):
            ruta = self._seg_guardar_foto(datos, raw)
            if not ruta:
                return
            if eliminar:
                confirmar = messagebox.askyesno(
                    "Liberar Supabase",
                    "La copia se guardó en:\n%s\n\n¿Eliminar la foto de Supabase?"
                    % ruta, parent=visor)
                if confirmar:
                    if db.eliminar_foto_evento(datos["id"]):
                        info.configure(
                            text="Foto guardada y eliminada de Supabase.")
                        try:
                            self.cargar_datos(automatico=True)
                        except Exception:
                            pass
                    else:
                        messagebox.showerror(
                            "Seguimiento",
                            "No se pudo eliminar la foto de Supabase.",
                            parent=visor)
            else:
                info.configure(text="Copia guardada en: " + ruta)

        pie = ctk.CTkFrame(visor, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(4, 12))
        ctk.CTkButton(
            pie, text="💾 Guardar copia", width=140, height=32,
            fg_color="#27ae60", hover_color="#1e8449",
            command=lambda: guardar(False)
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="🧹 Guardar y liberar Supabase", width=230, height=32,
            fg_color="#c0392b", hover_color="#922b21",
            command=lambda: guardar(True)
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            pie, text="Cerrar", width=90, height=32,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=lambda: (visor.grab_release(), visor.destroy())
        ).pack(side="right")
        try:
            visor.focus_force()
        except Exception:
            pass

    def _seg_guardar_foto(self, datos, raw):
        try:
            from app_paths import DATA_DIR
            carpeta = os.path.join(str(DATA_DIR), "evidencias")
            os.makedirs(carpeta, exist_ok=True)
            fecha = datos.get("fecha_hora")
            try:
                if isinstance(fecha, datetime):
                    if fecha.tzinfo is not None:
                        fecha = fecha.astimezone()
                    sello = fecha.strftime("%Y%m%d_%H%M%S")
                else:
                    sello = datetime.now().strftime("%Y%m%d_%H%M%S")
            except Exception:
                sello = datetime.now().strftime("%Y%m%d_%H%M%S")
            pedido = "".join(
                c for c in str(datos.get("numero_pedido") or "sin_pedido")
                if c.isalnum() or c in "-_") or "sin_pedido"
            mime = str(datos.get("foto_mime") or "").lower()
            extension = ".png" if "png" in mime else ".jpg"
            nombre = "%s_%s_%s_%s%s" % (
                sello, pedido, datos.get("tipo") or "evento",
                datos.get("id") or "0", extension)
            ruta = os.path.join(carpeta, nombre)
            with open(ruta, "wb") as archivo:
                archivo.write(raw)
            return ruta
        except Exception as e:
            messagebox.showerror(
                "Seguimiento", "No se pudo guardar la foto: %s" % e,
                parent=self._seg_win or self.winfo_toplevel())
            return None

    def _seg_guardar_foto_seleccionada(self):
        fila = self._seg_evento_seleccionado()
        if not fila:
            messagebox.showinfo("Seguimiento",
                                "Selecciona un pedido de la tabla.",
                                parent=self._seg_win or self.winfo_toplevel())
            return
        if not fila.get("tiene_foto"):
            messagebox.showinfo("Seguimiento",
                                "Este pedido no tiene foto.",
                                parent=self._seg_win or self.winfo_toplevel())
            return
        datos = db.obtener_foto_evento(fila.get("foto_evento_id"))
        if not datos or not datos.get("foto_base64"):
            messagebox.showwarning("Seguimiento",
                                   "La foto ya no está disponible en Supabase.",
                                   parent=self._seg_win or self.winfo_toplevel())
            return
        try:
            raw = self._seg_decodificar_foto(datos)
        except Exception as e:
            messagebox.showerror("Seguimiento",
                                 "No se pudo decodificar la foto: %s" % e,
                                 parent=self._seg_win or self.winfo_toplevel())
            return
        ruta = self._seg_guardar_foto(datos, raw)
        if ruta:
            messagebox.showinfo("Seguimiento",
                                "Foto guardada en:\n%s" % ruta,
                                parent=self._seg_win or self.winfo_toplevel())

    def abrir_detalle(self):
        r = self._seleccionado()
        if not r:
            messagebox.showwarning("Aviso", "Selecciona un pedido.", parent=self.winfo_toplevel())
            return
        pedido = db.cargar_pedido(r["id"])
        if not pedido:
            messagebox.showerror("Error", "No se pudo cargar el pedido.", parent=self.winfo_toplevel())
            return
        self._mostrar_pedido(pedido, "Pedido " + str(pedido.get("numero_pedido") or ""))

    def _mostrar_pedido(self, pedido, titulo):
        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title(titulo)
        win.geometry("980x650")
        win.minsize(820, 520)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass

        cabeza = ctk.CTkFrame(win, fg_color="#f8f9fa", corner_radius=8,
                              border_width=1, border_color="#e0e0e0")
        cabeza.pack(fill="x", padx=15, pady=(15, 8))
        ub = pedido.get("ubicacion") or {}
        estado_ub = {
            "validada": "Validada", "revisar": "Por revisar",
            "validada_aproximada": "Validada aproximada (calle/distrito)",
            "sin_resultado": "Sin resultado", "pendiente": "Pendiente",
            "error": "Error de geocodificación",
        }.get(str(ub.get("estado") or "pendiente"), str(ub.get("estado") or "pendiente"))
        if ub.get("pin_manual"):
            estado_ub += " (pin manual)"
        if ub.get("precision"):
            estado_ub += " · " + str(ub.get("precision"))
        dir_original = str(pedido.get("direccion") or "").strip()
        dir_completada = _direccion_completada_pedido(pedido)
        if _direccion_es_complementada(pedido):
            campos_direccion = [
                ("Dirección (completada por Internet)", dir_completada),
                ("Dirección original (registrada)", dir_original),
            ]
        else:
            campos_direccion = [
                ("Dirección", dir_original or dir_completada),
            ]
        campos = [
            ("Nro Pedido", pedido.get("numero_pedido")),
            ("Fecha de entrega", _fecha_visible(pedido.get("fecha_entrega"))),
            ("Hora de entrega", _hora_visible(pedido.get("hora_comprometida"))),
            ("Cliente", pedido.get("cliente_nombre")),
            ("RUC", pedido.get("cliente_ruc")),
            ("Código cliente", pedido.get("cliente_codigo")),
            ("Nombre de contacto", pedido.get("contacto_nombre")),
            ("Teléfono", pedido.get("contacto_telefono")),
        ] + campos_direccion + [
            ("Distrito", pedido.get("distrito")),
            ("Referencia", pedido.get("referencia")),
            ("Estado", pedido.get("estado")),
            ("Ubicación", estado_ub),
        ]
        for idx, (nombre, valor) in enumerate(campos):
            ctk.CTkLabel(cabeza, text=str(nombre) + ":", font=("Arial", 10, "bold"),
                         text_color="#34495e").grid(row=idx // 2, column=(idx % 2) * 2,
                                                    sticky="nw", padx=(12, 4), pady=3)
            ctk.CTkLabel(cabeza, text=_texto(valor) or "—", font=("Arial", 10),
                         justify="left", wraplength=310, anchor="w"
                         ).grid(row=idx // 2, column=(idx % 2) * 2 + 1,
                                sticky="nw", padx=(0, 10), pady=3)

        pie_detalle = ctk.CTkFrame(win, fg_color="transparent")
        pie_detalle.pack(side="bottom", fill="x", padx=15, pady=(0, 12))
        ctk.CTkButton(
            pie_detalle, text="📍 Validar / corregir ubicación", width=250,
            height=32, font=("Arial", 10, "bold"), fg_color="#1f7a8c",
            hover_color="#145e6d",
            command=lambda: self._abrir_validacion_manual_ubicacion(pedido, win)
        ).pack(side="left")
        ctk.CTkButton(
            pie_detalle, text="✏️ Corregir dirección (aprender)", width=260,
            height=32, font=("Arial", 10, "bold"), fg_color="#8e44ad",
            hover_color="#732d91",
            command=lambda: self._abrir_correccion_aprendida(pedido, win)
        ).pack(side="left", padx=(8, 0))
        ctk.CTkButton(
            pie_detalle, text="Cerrar", width=100, command=win.destroy,
            fg_color="#7f8c8d"
        ).pack(side="right")

        ctk.CTkLabel(win, text="Productos", font=("Arial", 12, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=20, pady=(8, 3))
        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=15, pady=(0, 10))
        tabla = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("linea", "descripcion", "categoria", "cantidad"),
            show="headings", height=6
        )
        for clave, titulo_col, ancho, alin in (
            ("linea", "Línea", 60, "center"),
            ("descripcion", "Descripción", 430, "w"),
            ("categoria", "Categoría", 200, "w"),
            ("cantidad", "Cantidad", 80, "center"),
        ):
            tabla.heading(clave, text=titulo_col)
            tabla.column(clave, width=ancho, anchor=alin, stretch=False)
        sy = ttk.Scrollbar(marco, orient="vertical", command=tabla.yview)
        tabla.configure(yscrollcommand=sy.set)
        tabla.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        for d in pedido.get("detalles") or []:
            tabla.insert("", "end", values=(
                d.get("linea_origen") or "",
                d.get("descripcion_producto") or "",
                d.get("categoria") or "",
                "%g" % float(d.get("cantidad") or 0),
            ))
    def _abrir_atribucion_locationiq(self, _evento=None):
        import webbrowser
        try:
            webbrowser.open(
                "https://locationiq.com/?ref=link-back", new=2)
        except Exception as e:
            messagebox.showwarning(
                "LocationIQ",
                "No se pudo abrir el enlace de atribución: %s" % e,
                parent=self.winfo_toplevel())

    def _abrir_en_google_maps(self, direccion="", distrito="",
                              lat=None, lng=None, usar_coords=True):
        import webbrowser
        from urllib.parse import quote
        if usar_coords and lat is not None and lng is not None:
            consulta = "%s,%s" % (lat, lng)
        else:
            consulta = ", ".join(
                x for x in (str(direccion or "").strip(),
                            str(distrito or "").strip(), "Lima", "Perú") if x)
        try:
            webbrowser.open(
                "https://www.google.com/maps/search/?api=1&query="
                + quote(consulta))
        except Exception as e:
            messagebox.showerror(
                "Google Maps", str(e), parent=self.winfo_toplevel())

    def _abrir_correccion_aprendida(self, pedido, ventana_detalle=None):
        """Enseña al sistema una corrección de dirección para futuros pedidos."""
        original = str(pedido.get("direccion") or "").strip()
        distrito = str(pedido.get("distrito") or "").strip()
        actual = _direccion_visible_pedido(pedido)
        ub = pedido.get("ubicacion") or {}
        lat = ub.get("latitud")
        lng = ub.get("longitud")
        if lat is None or lng is None:
            messagebox.showwarning(
                "Corrección aprendida",
                "Este pedido no tiene coordenadas. Primero geocodifica o "
                "valida su ubicación.",
                parent=self.winfo_toplevel())
            return
        nueva = simpledialog.askstring(
            "Corrección aprendida",
            "Dirección original:\n%s\n\n"
            "Escribe la dirección correcta. Se aplicará automáticamente a "
            "futuros pedidos con la misma dirección original y distrito. "
            "Se verificará que pertenezca al distrito %s. No cambia la "
            "dirección original ni el pin."
            % (original or "—", distrito),
            initialvalue=actual,
            parent=self.winfo_toplevel())
        if nueva is None:
            return
        nueva = " ".join(str(nueva).split())
        if not nueva:
            messagebox.showwarning(
                "Corrección aprendida", "La dirección no puede estar vacía.",
                parent=self.winfo_toplevel())
            return
        if (google_maps.normalizar_texto(nueva)
                == google_maps.normalizar_texto(actual)):
            messagebox.showinfo(
                "Corrección aprendida",
                "La dirección es la misma que ya muestra el sistema.",
                parent=self.winfo_toplevel())
            return
        try:
            res = db.guardar_correccion_aprendida(
                original, distrito, nueva,
                latitud=lat, longitud=lng,
                precision=ub.get("precision") or "",
                direccion_normalizada=ub.get("direccion_normalizada") or "",
                origen="manual")
        except Exception as e:
            messagebox.showerror(
                "Corrección aprendida",
                "No se pudo guardar la corrección:\n%s" % e,
                parent=self.winfo_toplevel())
            return
        try:
            if ventana_detalle is not None and ventana_detalle.winfo_exists():
                ventana_detalle.destroy()
        except Exception:
            pass
        self.cargar_datos()
        try:
            self.lbl_estado.configure(
                text="Corrección aprendida; se aplicará a futuros pedidos "
                     "con la misma dirección original y distrito.",
                text_color="#1e7c2b")
        except Exception:
            pass
        try:
            registrar_auditoria(
                self.usuario_activo, "Planificación de Despacho",
                "Aprendió corrección de dirección: %s → %s (distrito %s; "
                "%d pedido(s) actualizados)."
                % (original, nueva, distrito,
                   res.get("pedidos_actualizados", 0)))
        except Exception:
            pass
        messagebox.showinfo(
            "Corrección aprendida",
            "Se aprendió la corrección:\n\n%s\n→ %s\n\n"
            "Se actualizaron %d pedido(s) existentes y se aplicará "
            "automáticamente a futuros pedidos con la misma dirección "
            "original y distrito."
            % (original, nueva, res.get("pedidos_actualizados", 0)),
            parent=self.winfo_toplevel())

    def _abrir_validacion_manual_ubicacion(self, pedido, ventana_detalle=None):
        """Diálogo para validar un pin o corregir dirección/coordenadas."""
        ub = pedido.get("ubicacion") or {}
        dir_orig = str(pedido.get("direccion") or "").strip()
        dist_orig = str(pedido.get("distrito") or "").strip()
        lat_orig = ub.get("latitud")
        lng_orig = ub.get("longitud")

        def _coord(v):
            if v is None or str(v).strip() == "":
                return ""
            try:
                return ("%.8f" % float(v)).rstrip("0").rstrip(".")
            except Exception:
                return str(v)

        dlg = ctk.CTkToplevel(self.winfo_toplevel())
        dlg.title("Validar / corregir ubicación")
        self._ajustar_ventana(dlg, 790, 540, minimo_ancho=680, minimo_alto=480)
        master_dlg = self.winfo_toplevel()
        if ventana_detalle is not None:
            try:
                if ventana_detalle.winfo_exists():
                    master_dlg = ventana_detalle
            except Exception:
                pass
        try:
            dlg.transient(master_dlg)
        except Exception:
            pass
        ctk.CTkLabel(
            dlg, text="📍 VALIDAR / CORREGIR UBICACIÓN",
            font=("Arial", 16, "bold"), text_color="#1f7a8c"
        ).pack(anchor="w", padx=16, pady=(12, 2))
        ctk.CTkLabel(
            dlg, text="Pedido %s · %s" % (
                pedido.get("numero_pedido") or "", pedido.get("cliente_nombre") or ""),
            font=("Arial", 10), text_color="#4d5656"
        ).pack(anchor="w", padx=16, pady=(0, 8))
        if ub:
            ctk.CTkLabel(
                dlg,
                text="Estado actual: %s · precisión: %s%s" % (
                    ub.get("estado") or "pendiente",
                    ub.get("precision") or "—",
                    " · pin manual" if ub.get("pin_manual") else ""),
                font=("Arial", 10, "bold"), text_color="#34495e"
            ).pack(anchor="w", padx=16, pady=(0, 8))

        form = ctk.CTkFrame(dlg, fg_color="#f8f9fa", corner_radius=8)
        form.pack(fill="x", padx=16, pady=(0, 8))
        ctk.CTkLabel(form, text="Dirección:", font=("Arial", 10, "bold")
                     ).grid(row=0, column=0, sticky="w", padx=(12, 6), pady=(10, 4))
        ent_dir = ctk.CTkEntry(form, height=32, width=575)
        ent_dir.grid(row=0, column=1, columnspan=3, sticky="ew", padx=(0, 12),
                     pady=(10, 4))
        ent_dir.insert(0, dir_orig)
        ctk.CTkLabel(form, text="Distrito:", font=("Arial", 10, "bold")
                     ).grid(row=1, column=0, sticky="w", padx=(12, 6), pady=4)
        ent_dist = ctk.CTkEntry(form, height=32, width=220)
        ent_dist.grid(row=1, column=1, sticky="w", padx=(0, 12), pady=4)
        ent_dist.insert(0, dist_orig)
        ctk.CTkLabel(form, text="Latitud:", font=("Arial", 10, "bold")
                     ).grid(row=1, column=2, sticky="e", padx=(0, 4), pady=4)
        ent_lat = ctk.CTkEntry(form, height=32, width=145)
        ent_lat.grid(row=1, column=3, sticky="w", padx=(0, 12), pady=4)
        ent_lat.insert(0, _coord(lat_orig))
        ctk.CTkLabel(form, text="Longitud:", font=("Arial", 10, "bold")
                     ).grid(row=2, column=0, sticky="w", padx=(12, 6), pady=(4, 10))
        ent_lng = ctk.CTkEntry(form, height=32, width=220)
        ent_lng.grid(row=2, column=1, sticky="w", padx=(0, 12), pady=(4, 10))
        ent_lng.insert(0, _coord(lng_orig))
        form.grid_columnconfigure(3, weight=1)
        ctk.CTkLabel(
            dlg,
            text="Si el pin está bien, guarda tal cual. Si la dirección está mal, "
                 "corrígela y pulsa «Buscar dirección» para recalcular el pin. "
                 "También puedes pegar las coordenadas de Google Maps. El pin "
                 "guardado aquí no será sobrescrito por el geocodificador.",
            font=("Arial", 9), text_color="#6c757d", justify="left",
            wraplength=750
        ).pack(anchor="w", padx=16, pady=(0, 6))
        lbl_geo = ctk.CTkLabel(
            dlg, text="", font=("Arial", 10, "bold"), text_color="#1f538d",
            wraplength=750, justify="left"
        )
        lbl_geo.pack(anchor="w", padx=16, pady=(0, 6))

        def leer_coords():
            try:
                lat = float(ent_lat.get().strip().replace(",", "."))
                lng = float(ent_lng.get().strip().replace(",", "."))
            except Exception:
                raise ValueError(
                    "Escribe latitud y longitud válidas; puedes copiarlas de Google Maps.")
            if not (-90 <= lat <= 90) or not (-180 <= lng <= 180):
                raise ValueError("Las coordenadas están fuera de rango.")
            return lat, lng

        def abrir_maps_direccion():
            self._abrir_en_google_maps(
                direccion=ent_dir.get(), distrito=ent_dist.get(), usar_coords=False)

        def abrir_maps_pin():
            try:
                lat, lng = leer_coords()
            except Exception as e:
                messagebox.showwarning("Coordenadas", str(e), parent=dlg)
                return
            self._abrir_en_google_maps(lat=lat, lng=lng, usar_coords=True)

        def buscar_direccion():
            direccion = ent_dir.get().strip()
            distrito = ent_dist.get().strip()
            if not direccion or not distrito:
                messagebox.showwarning(
                    "Faltan datos", "Escribe la dirección y el distrito.",
                    parent=dlg)
                return
            try:
                r = google_maps.geocodificar(direccion, distrito)
            except Exception as e:
                messagebox.showerror(
                    "No se pudo buscar la dirección", str(e), parent=dlg)
                return
            candidato = r.get("elegido") or ((r.get("candidatos") or [None])[0])
            if not candidato:
                lbl_geo.configure(
                    text="El geocodificador no encontró la dirección. Intenta escribirla más completa.",
                    text_color="#c0392b")
                return
            ent_lat.delete(0, "end")
            ent_lat.insert(0, _coord(candidato.get("lat")))
            ent_lng.delete(0, "end")
            ent_lng.insert(0, _coord(candidato.get("lng")))
            proveedor_geo = str(r.get("proveedor") or "").strip()
            sufijo_proveedor = (
                " · proveedor: " + proveedor_geo if proveedor_geo else "")
            if r.get("estado") == "validada":
                lbl_geo.configure(
                    text="✅ Encontrada: %s · precisión %s%s. Revisa el pin y guarda."
                         % (candidato.get("direccion_normalizada") or "",
                            candidato.get("precision") or "",
                            sufijo_proveedor),
                    text_color="#1e7c2b")
            elif r.get("estado") == "validada_aproximada":
                lbl_geo.configure(
                    text="⚠ Ubicación aproximada: coincide calle y distrito, "
                         "pero el proveedor no devolvió el número de puerta. "
                         "Revisa el pin antes de guardar: %s%s" % (
                             candidato.get("direccion_normalizada") or "",
                             sufijo_proveedor),
                    text_color="#a04000")
            else:
                lbl_geo.configure(
                    text="⚠ El geocodificador devolvió una ubicación no confirmada: %s · %s%s. "
                         "Revísala en Google Maps antes de guardar."
                         % (candidato.get("direccion_normalizada") or "",
                            candidato.get("precision") or "",
                            sufijo_proveedor),
                    text_color="#a04000")

        fila_geo = ctk.CTkFrame(dlg, fg_color="transparent")
        fila_geo.pack(fill="x", padx=16, pady=(0, 4))
        ctk.CTkButton(
            fila_geo, text="🔎 Buscar dirección", width=160, height=30,
            fg_color="#2980b9", hover_color="#1f618d", command=buscar_direccion
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            fila_geo, text="🌐 Abrir dirección en Maps", width=205, height=30,
            fg_color="#34495e", hover_color="#2c3e50", command=abrir_maps_direccion
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            fila_geo, text="🌐 Ver pin en Maps", width=150, height=30,
            fg_color="#34495e", hover_color="#2c3e50", command=abrir_maps_pin
        ).pack(side="left")

        def guardar():
            direccion = ent_dir.get().strip()
            distrito = ent_dist.get().strip()
            if not direccion or not distrito:
                messagebox.showwarning(
                    "Faltan datos", "Escribe la dirección y el distrito.",
                    parent=dlg)
                return
            try:
                lat, lng = leer_coords()
            except Exception as e:
                messagebox.showwarning("Coordenadas", str(e), parent=dlg)
                return
            cambio_dir = (direccion != dir_orig or distrito != dist_orig)
            if not messagebox.askyesno(
                    "Validar ubicación manualmente",
                    "¿Guardar y validar esta ubicación?\n\n"
                    "Dirección: %s\nDistrito: %s\nPin: %.7f, %.7f\n\n"
                    "El pin quedará marcado como manual y la ruta lo usará "
                    "como ubicación validada."
                    % (direccion, distrito, lat, lng),
                    parent=dlg if not cambio_dir else dlg):
                return
            try:
                res = db.guardar_validacion_manual_ubicacion(
                    int(pedido["id"]), direccion, distrito, lat, lng,
                    usuario=self.usuario_activo)
            except Exception as e:
                messagebox.showerror(
                    "No se pudo guardar la ubicación", str(e), parent=dlg)
                return
            if direccion != dir_orig and distrito == dist_orig:
                try:
                    db.guardar_correccion_aprendida(
                        dir_orig, dist_orig, direccion, lat, lng,
                        "MANUAL", direccion, "manual")
                except Exception:
                    pass
            try:
                dlg.destroy()
            except Exception:
                pass
            try:
                if ventana_detalle is not None and ventana_detalle.winfo_exists():
                    ventana_detalle.destroy()
            except Exception:
                pass
            self.cargar_datos()
            try:
                self.lbl_estado.configure(
                    text="Ubicación del pedido %s validada manualmente."
                         % (pedido.get("numero_pedido") or ""),
                    text_color="#1e7c2b")
            except Exception:
                pass
            try:
                registrar_auditoria(
                    self.usuario_activo, "Planificación de Despacho",
                    "Validó manualmente la ubicación del pedido %s. "
                    "Dirección: %s. Pin: %.7f, %.7f."
                    % (pedido.get("numero_pedido") or "", direccion, lat, lng))
            except Exception:
                pass
            messagebox.showinfo(
                "Ubicación validada",
                "El pedido %s quedó con ubicación validada manualmente."
                % (pedido.get("numero_pedido") or ""),
                parent=self.winfo_toplevel())

        pie = ctk.CTkFrame(dlg, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(8, 12))
        ctk.CTkButton(
            pie, text="✅ Guardar y validar", width=180, height=34,
            font=("Arial", 11, "bold"), fg_color="#27ae60",
            hover_color="#1e8449", command=guardar
        ).pack(side="right")
        ctk.CTkButton(
            pie, text="Cancelar", width=95, height=34,
            fg_color="#7f8c8d", hover_color="#5d6d7e",
            command=dlg.destroy
        ).pack(side="right", padx=(0, 6))
        try:
            dlg.update_idletasks()
            dlg.lift()
            dlg.focus_force()
            dlg.grab_set()
            dlg.attributes("-topmost", True)
            dlg.after(350, lambda: dlg.winfo_exists() and dlg.attributes(
                "-topmost", False))
        except Exception:
            pass

    def mostrar_historial(self):
        imports = db.listar_importaciones(100)
        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("Historial de importaciones")
        win.geometry("1050x600")
        win.minsize(900, 500)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass
        ctk.CTkLabel(win, text="HISTORIAL DE IMPORTACIONES",
                     font=("Arial", 15, "bold"), text_color="#1f538d").pack(pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="La fecha de carga es cuando se importó el archivo; "
                 "la fecha de entrega es la del pedido.",
            font=("Arial", 10), text_color="#6c757d"
        ).pack(pady=(0, 8))
        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=15, pady=(0, 12))
        tabla = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("carga", "entrega", "archivo", "usuario", "filas",
                     "pedidos", "nuevos", "actualizados", "omitidos", "estado"),
            show="headings", height=12, selectmode="browse"
        )
        for clave, titulo_col, ancho, alin in (
            ("carga", "Fecha de carga", 125, "center"),
            ("entrega", "Fecha de entrega", 115, "center"),
            ("archivo", "Archivo", 230, "w"),
            ("usuario", "Usuario", 90, "w"),
            ("filas", "Filas", 50, "center"),
            ("pedidos", "Pedidos", 55, "center"),
            ("nuevos", "Nuevos", 55, "center"),
            ("actualizados", "Actualizados", 85, "center"),
            ("omitidos", "Omitidos", 55, "center"),
            ("estado", "Estado", 90, "center"),
        ):
            tabla.heading(clave, text=titulo_col)
            tabla.column(clave, width=ancho, anchor=alin, stretch=False)
        sy = ttk.Scrollbar(marco, orient="vertical", command=tabla.yview)
        tabla.configure(yscrollcommand=sy.set)
        tabla.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        for im in imports:
            tabla.insert("", "end", iid=str(im.get("id")), values=(
                _fecha_hora_lima(im.get("fecha")),
                im.get("fechas_entrega") or "",
                im.get("archivo") or "",
                im.get("usuario") or "",
                im.get("filas") or 0,
                im.get("pedidos") or 0,
                im.get("nuevos") or 0,
                im.get("actualizados") or 0,
                im.get("omitidos") or 0,
                im.get("estado") or "",
            ))
        if not imports:
            ctk.CTkLabel(win, text="Aún no hay importaciones registradas.",
                         text_color="#6c757d").pack(pady=(0, 10))

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=15, pady=(0, 12))

        def eliminar():
            seleccion = tabla.selection()
            if not seleccion:
                messagebox.showwarning(
                    "Aviso", "Selecciona la importación que deseas eliminar.",
                    parent=win)
                return
            iid = seleccion[0]
            valores = tabla.item(iid, "values")
            archivo = valores[2] if len(valores) > 2 else ""
            if not messagebox.askyesno(
                    "Eliminar importación",
                    "¿Eliminar COMPLETAMENTE la importación de:\n\n%s\n\n"
                    "Se eliminarán los pedidos creados por esta importación, "
                    "sus productos, direcciones y asignaciones actuales. "
                    "No se puede deshacer.\n\n"
                    "El archivo Excel original de tu PC no se borra."
                    % archivo,
                    parent=win):
                return
            try:
                res = db.eliminar_importacion(int(iid))
                win.destroy()
                self.cargar_datos()
                try:
                    registrar_auditoria(
                        self.usuario_activo, "Planificación de Despacho",
                        "Eliminó la importación %s: %d pedidos y %d líneas"
                        % (res.get("archivo") or "", res.get("pedidos", 0),
                           res.get("detalles", 0)))
                except Exception:
                    pass
                messagebox.showinfo(
                    "Importación eliminada",
                    "Se eliminaron %d pedido(s) y %d línea(s) de producto."
                    % (res.get("pedidos", 0), res.get("detalles", 0)),
                    parent=self.winfo_toplevel())
            except Exception as e:
                messagebox.showerror(
                    "No se pudo eliminar", str(e), parent=win)

        ctk.CTkButton(
            pie, text="🗑 Eliminar importación", width=170, height=30,
            fg_color="#c0392b", hover_color="#922b21", command=eliminar
        ).pack(side="left")
        ctk.CTkButton(
            pie, text="Cerrar", width=95, height=30,
            fg_color="#7f8c8d", hover_color="#5d6d7e", command=win.destroy
        ).pack(side="right")

    # ------------------------------------------------------------------
    # Importación y vista previa
    # ------------------------------------------------------------------
    def importar_excel(self):
        if not self._schema_ok:
            messagebox.showerror(
                "Base de datos", "No se pudo preparar la base del módulo:\n" +
                self._schema_error, parent=self.winfo_toplevel())
            return
        ruta = seleccionar_archivo_dialogo(
            "Seleccionar REPORTE PEDIDOS",
            [("Excel", "*.xlsx *.xlsm"), ("Todos los archivos", "*.*")],
            parent=self.winfo_toplevel()
        )
        if not ruta:
            return

        try:
            self.parent_frame.configure(cursor="watch")
            self.parent_frame.update_idletasks()
        except Exception:
            pass
        try:
            analisis = excel.analizar_archivo(ruta)
            excel.preparar_para_importacion(analisis)
            db.marcar_existentes(analisis)
            excel.recalcular_resumen(analisis)
        except Exception as e:
            messagebox.showerror("Error al leer el Excel",
                                 "No se pudo analizar el archivo:\n\n%s" % e,
                                 parent=self.winfo_toplevel())
            return
        finally:
            try:
                self.parent_frame.configure(cursor="")
            except Exception:
                pass

        self._analisis_preview = analisis
        self._mostrar_vista_previa()

    def _crear_metrica(self, padre, clave, titulo, columna, fila):
        card = ctk.CTkFrame(padre, fg_color="#f8f9fa", corner_radius=7,
                            border_width=1, border_color="#e0e0e0")
        card.grid(row=fila, column=columna, padx=4, pady=4, sticky="nsew")
        var = tk.StringVar(value="0")
        self._preview_metricas[clave] = var
        ctk.CTkLabel(card, text=titulo, font=("Arial", 9, "bold"),
                     text_color="#6c757d").pack(anchor="w", padx=8, pady=(5, 0))
        ctk.CTkLabel(card, textvariable=var, font=("Arial", 15, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=8, pady=(0, 5))

    def _ajustar_ventana(self, win, ancho, alto, minimo_ancho=900, minimo_alto=520):
        """Ajusta una ventana al tamaño real de la pantalla.

        En pantallas de 1366x768 una ventana de 790 px de alto deja los botones
        inferiores fuera del área visible. Se reserva espacio para la barra de
        título y la barra de tareas.
        """
        try:
            sw = win.winfo_screenwidth()
            sh = win.winfo_screenheight()
            ancho = max(minimo_ancho, min(int(ancho), sw - 40))
            alto = max(minimo_alto, min(int(alto), sh - 100))
            x = max(0, (sw - ancho) // 2)
            y = max(0, (sh - alto) // 2 - 10)
            win.geometry("%dx%d+%d+%d" % (ancho, alto, x, y))
        except Exception:
            try:
                win.geometry("%dx%d" % (int(ancho), int(alto)))
            except Exception:
                pass

    def _maximizar_ventana(self, win):
        """Maximiza la vista previa de forma compatible con Windows y macOS."""
        try:
            if sys.platform == "win32":
                try:
                    win.state("zoomed")
                    return
                except Exception:
                    pass
            ancho = win.winfo_screenwidth()
            alto = win.winfo_screenheight()
            if sys.platform == "darwin":
                win.geometry("%dx%d+0+0" % (ancho, alto - 30))
            else:
                win.geometry("%dx%d+0+0" % (ancho, alto))
        except Exception:
            pass

    def _mostrar_vista_previa(self):
        analisis = self._analisis_preview
        if not analisis:
            return
        if self._preview_win is not None:
            try:
                if self._preview_win.winfo_exists():
                    self._preview_win.destroy()
            except Exception:
                pass
        self._preview_metricas = {}
        self._preview_indice = {}
        win = ctk.CTkToplevel(self.winfo_toplevel())
        self._preview_win = win
        win.title("Vista previa de importación")
        self._ajustar_ventana(win, 1260, 790, minimo_ancho=940, minimo_alto=560)
        win.minsize(900, 520)
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass
        win.protocol("WM_DELETE_WINDOW", self._cerrar_preview)
        win.bind("<Control-Return>", lambda _e: self._confirmar_importacion())
        win.bind("<Escape>", lambda _e: self._cerrar_preview())

        r = analisis.get("resumen") or {}
        ctk.CTkLabel(win, text="VISTA PREVIA — " + str(r.get("archivo") or ""),
                     font=("Arial", 16, "bold"), text_color="#1f538d"
                     ).pack(anchor="w", padx=15, pady=(12, 2))
        ctk.CTkLabel(
            win,
            text="Hoja '%s', encabezado en fila %s. Revise antes de confirmar."
                 % (r.get("hoja") or "", r.get("fila_encabezado") or "?"),
            font=("Arial", 10), text_color="#6c757d"
        ).pack(anchor="w", padx=15, pady=(0, 6))

        metricas = ctk.CTkFrame(win, fg_color="transparent")
        metricas.pack(fill="x", padx=11, pady=(0, 4))
        for col in range(4):
            metricas.grid_columnconfigure(col, weight=1)
        self._crear_metrica(metricas, "filas", "Filas detectadas", 0, 0)
        self._crear_metrica(metricas, "pedidos", "Pedidos únicos", 1, 0)
        self._crear_metrica(metricas, "lineas", "Cantidad de productos", 2, 0)
        self._crear_metrica(metricas, "unidades", "Unidades", 3, 0)
        self._crear_metrica(metricas, "errores", "Pedidos con errores", 0, 1)
        self._crear_metrica(metricas, "incompletos", "Información incompleta", 1, 1)
        self._crear_metrica(metricas, "existentes", "Ya importados", 2, 1)
        self._crear_metrica(metricas, "fechas", "Inconsist. fecha/hora", 3, 1)

        self.lbl_aviso_preview = ctk.CTkLabel(
            win, text="", font=("Arial", 10, "bold"), justify="left",
            text_color="#a04000", wraplength=1180
        )
        self.lbl_aviso_preview.pack(anchor="w", padx=15, pady=(2, 4))

        # Bloque visible solo mientras se guarda la importación.
        self._progreso_import_frame = ctk.CTkFrame(
            win, fg_color="#e8f3fb", border_width=1,
            border_color="#a9cce3", corner_radius=6)
        self._progreso_import_lbl = ctk.CTkLabel(
            self._progreso_import_frame, text="",
            font=("Arial", 10, "bold"), text_color="#1f538d",
            anchor="w")
        self._progreso_import_lbl.pack(fill="x", padx=10, pady=(5, 2))
        self._progreso_import_bar = ctk.CTkProgressBar(
            self._progreso_import_frame, height=12)
        self._progreso_import_bar.pack(fill="x", padx=10, pady=(0, 6))
        self._progreso_import_bar.set(0)

        marco = ctk.CTkFrame(win, fg_color="transparent")
        self._preview_marco = marco
        marco.pack(fill="both", expand=True, padx=15, pady=(0, 4))
        self._preview_tree = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("estado", "numero", "filas", "fecha", "hora", "cliente",
                     "direccion", "productos", "grupo", "distrito", "lineas", "unidades",
                     "existente", "cambios"),
            show="headings", height=12, selectmode="browse"
        )
        for clave, titulo_col, ancho, alin in (
            ("estado", "Estado", 85, "center"),
            ("numero", "Nro Pedido", 100, "w"),
            ("filas", "Filas", 50, "center"),
            ("fecha", "Fecha", 82, "center"),
            ("hora", "Hora", 55, "center"),
            ("cliente", "Cliente", 220, "w"),
            ("direccion", "Dirección", 320, "w"),
            ("productos", "Productos", 300, "w"),
            ("grupo", "Grupo", 170, "w"),
            ("distrito", "Distrito", 135, "w"),
            ("lineas", "Cantidad de productos", 138, "center"),
            ("unidades", "Unidades", 70, "center"),
            ("existente", "Ya existe", 75, "center"),
            ("cambios", "Cambios", 145, "w"),
        ):
            self._preview_tree.heading(clave, text=titulo_col)
            self._preview_tree.column(clave, width=ancho, anchor=alin, stretch=False)
        self._preview_tree.tag_configure("error", background="#fdeaea")
        self._preview_tree.tag_configure("advertencia", background="#fff4df")
        self._preview_tree.tag_configure("ok", background="#f1f9f2")
        sy = ttk.Scrollbar(marco, orient="vertical", command=self._preview_tree.yview)
        sx = ttk.Scrollbar(marco, orient="horizontal", command=self._preview_tree.xview)
        self._preview_tree.configure(yscrollcommand=sy.set, xscrollcommand=sx.set)
        self._preview_tree.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        sx.pack(side="bottom", fill="x")
        self._preview_tree.bind("<<TreeviewSelect>>", self._preview_seleccion)
        self._preview_tree.bind("<Double-1>", lambda _e: self._editar_pedido_seleccionado())

        self.lbl_preview_sel = ctk.CTkLabel(
            win, text="", font=("Arial", 10), justify="left",
            text_color="#34495e", wraplength=1180
        )
        self.lbl_preview_sel.pack(anchor="w", padx=15, pady=(2, 2))

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=15, pady=(4, 12))

        self._var_actualizar = tk.BooleanVar(value=True)
        self._chk_actualizar = ctk.CTkCheckBox(
            pie, text="Actualizar pedidos existentes con cambios "
                      "(no toca móvil, estado ni planificación)",
            variable=self._var_actualizar, font=("Arial", 10)
        )
        self._chk_actualizar.pack(side="left")

        self._btn_confirmar = ctk.CTkButton(
            pie, text="✅ Confirmar importación", width=190, height=34,
            font=("Arial", 11, "bold"), fg_color="#27ae60",
            hover_color="#1e8449", command=self._confirmar_importacion
        )
        self._btn_confirmar.pack(side="right", padx=(8, 0))
        self._btn_cancelar_preview = ctk.CTkButton(
            pie, text="Cancelar", width=95, height=34,
            fg_color="#7f8c8d", hover_color="#5d6d7e", command=self._cerrar_preview
        )
        self._btn_cancelar_preview.pack(side="right", padx=(8, 0))
        self._btn_productos_preview = ctk.CTkButton(
            pie, text="🍽 Productos", width=115, height=34,
            fg_color="#8e44ad", hover_color="#732d91",
            command=self._editar_productos_seleccionado
        )
        self._btn_productos_preview.pack(side="right", padx=(8, 0))
        self._btn_editar_preview = ctk.CTkButton(
            pie, text="✏️ Editar pedido", width=130, height=34,
            fg_color="#1f538d", hover_color="#163b65",
            command=self._editar_pedido_seleccionado
        )
        self._btn_editar_preview.pack(side="right", padx=(8, 0))

        self._refrescar_preview()
        try:
            # En Windows se usa el estado nativo 'zoomed'; en macOS/Linux se
            # cubre el área disponible. Se repite por si el gestor de ventanas
            # aplica la geometría inicial después de mostrarla.
            try:
                self._maximizar_ventana(win)
            except Exception:
                pass
            win.after(80, lambda w=win: self._maximizar_ventana(w))
            win.after(320, lambda w=win: self._maximizar_ventana(w))
            win.after(700, lambda w=win: self._maximizar_ventana(w))
            win.lift()
            win.focus_force()
        except Exception:
            pass

    def _set_importando(self, activo):
        self._importando = bool(activo)
        estado = "disabled" if activo else "normal"
        for boton in (self._btn_confirmar, self._btn_cancelar_preview,
                      self._btn_productos_preview, self._btn_editar_preview):
            if boton is not None:
                try:
                    boton.configure(state=estado)
                except Exception:
                    pass
        if self._chk_actualizar is not None:
            try:
                self._chk_actualizar.configure(state=estado)
            except Exception:
                pass
        if self._btn_confirmar is not None:
            try:
                self._btn_confirmar.configure(
                    text="⏳ Importando..." if activo else "✅ Confirmar importación")
            except Exception:
                pass
        try:
            if activo:
                self._progreso_import_bar.set(0)
                self._progreso_import_lbl.configure(
                    text="⏳ Importando pedidos... no cierres esta ventana.")
                self._progreso_import_frame.pack(
                    fill="x", padx=15, pady=(0, 4),
                    before=self._preview_marco)
            else:
                self._progreso_import_frame.pack_forget()
        except Exception:
            pass

    def _cerrar_preview(self):
        if getattr(self, "_importando", False):
            messagebox.showinfo(
                "Importación en curso",
                "La importación se está guardando. Espere a que termine.",
                parent=self._preview_win or self.winfo_toplevel())
            return
        if self._preview_win is not None:
            try:
                self._preview_win.destroy()
            except Exception:
                pass
        self._preview_win = None
        self._preview_tree = None
        self._analisis_preview = None
        self._preview_marco = None
        self._progreso_import_frame = None
        self._progreso_import_lbl = None
        self._progreso_import_bar = None

    def _resumen_productos(self, pedido, max_items=2, max_len=110):
        """Resumen corto para la columna Productos de la vista previa."""
        lineas = []
        for d in pedido.get("detalles") or []:
            desc = _texto(d.get("descripcion_producto"))
            if not desc:
                continue
            try:
                cant = "%g" % float(d.get("cantidad") or 0)
            except Exception:
                cant = _texto(d.get("cantidad"))
            lineas.append(desc + (" x" + cant if cant else ""))
        if not lineas:
            return "(sin productos)"
        extra = max(0, len(lineas) - max_items)
        texto = "; ".join(lineas[:max_items])
        if extra:
            texto += " (+%d más)" % extra
        if len(texto) > max_len:
            texto = texto[:max_len - 1].rstrip() + "…"
        return texto

    def _resumen_grupos(self, pedido, max_items=2, max_len=90):
        """Resumen de categorías/grupos distintos del pedido."""
        grupos = []
        for d in pedido.get("detalles") or []:
            grupo = _texto(d.get("categoria"))
            if grupo and grupo not in grupos:
                grupos.append(grupo)
        if not grupos:
            return ""
        extra = max(0, len(grupos) - max_items)
        texto = "; ".join(grupos[:max_items])
        if extra:
            texto += " (+%d más)" % extra
        if len(texto) > max_len:
            texto = texto[:max_len - 1].rstrip() + "…"
        return texto

    def _refrescar_preview(self):
        analisis = self._analisis_preview
        if not analisis or self._preview_tree is None:
            return
        r = analisis.get("resumen") or {}
        self._preview_tree.delete(*self._preview_tree.get_children())
        self._preview_indice = {}
        for i, p in enumerate(analisis.get("pedidos") or []):
            iid = str(i)
            self._preview_indice[iid] = i
            estado = p.get("estado") or "ok"
            texto_estado = {"ok": "OK", "advertencia": "Revisar", "error": "Error"}.get(estado, estado)
            cambios = p.get("cambios") or {}
            if cambios:
                etiquetas = [v.get("etiqueta") or k for k, v in cambios.items()]
                texto_cambios = ", ".join(etiquetas)
            elif p.get("existente") and p.get("sin_cambios"):
                texto_cambios = "Sin cambios"
            else:
                texto_cambios = ""
            self._preview_tree.insert(
                "", "end", iid=iid, tags=(estado,),
                values=(
                    texto_estado,
                    p.get("numero_pedido") or "",
                    p.get("filas_origen") or 0,
                    _fecha_visible(p.get("fecha_entrega")),
                    _hora_visible(p.get("hora_comprometida")),
                    p.get("cliente_nombre") or "",
                    p.get("direccion") or "",
                    self._resumen_productos(p),
                    self._resumen_grupos(p),
                    p.get("distrito") or "",
                    len(p.get("detalles") or []),
                    "%g" % float(p.get("cantidad_total") or 0),
                    "Sí" if p.get("existente") else "No",
                    texto_cambios,
                ),
            )
        valores = {
            "filas": r.get("filas_detectadas", 0),
            "pedidos": r.get("pedidos_unicos", 0),
            "lineas": r.get("productos_lineas", 0),
            "unidades": "%g" % float(r.get("unidades_totales") or 0),
            "errores": r.get("pedidos_con_error", 0),
            "incompletos": r.get("pedidos_incompletos", 0),
            "existentes": r.get("pedidos_existentes", 0),
            "fechas": r.get("inconsistencias_fecha_hora", 0),
        }
        for clave, var in self._preview_metricas.items():
            var.set(str(valores.get(clave, 0)))

        avisos = []
        if r.get("reconocimiento_ia"):
            avisos.append("🤖 " + (r.get("nota_reconocimiento") or
                                   "Columnas reconocidas con IA; revise la vista previa."))
        for mensaje in r.get("errores_encabezado") or []:
            avisos.append("✖ " + mensaje)
        for mensaje in r.get("advertencias_encabezado") or []:
            avisos.append("⚠ " + mensaje)
        if r.get("errores_filas"):
            avisos.append("⚠ %d fila(s) del Excel no se pudieron interpretar; "
                          "se muestran en el detalle." % len(r["errores_filas"]))
        if r.get("direcciones_pendientes_validacion"):
            avisos.append("⚠ %d dirección(es) pendientes de geocodificar/validar."
                          % r["direcciones_pendientes_validacion"])
        self.lbl_aviso_preview.configure(text="\n".join(avisos))

        errores = bool(r.get("errores_encabezado")) or bool(r.get("errores_filas")) \
            or any(p.get("estado") == "error" for p in analisis.get("pedidos") or [])
        if self._btn_confirmar is not None:
            self._btn_confirmar.configure(state="disabled" if errores else "normal")

        children = self._preview_tree.get_children()
        if children:
            self._preview_tree.selection_set(children[0])
        self._preview_seleccion()

    def _preview_seleccion(self, _evento=None):
        if self._preview_tree is None or self._analisis_preview is None:
            return
        sel = self._preview_tree.selection()
        if not sel:
            self.lbl_preview_sel.configure(text="")
            return
        idx = self._preview_indice.get(sel[0])
        if idx is None:
            return
        p = self._analisis_preview["pedidos"][idx]
        partes = []
        if p.get("direccion"):
            partes.append("DIRECCIÓN: " + str(p["direccion"]))
        if p.get("referencia"):
            partes.append("REFERENCIA: " + str(p["referencia"]))
        productos = []
        grupos = []
        for d in p.get("detalles") or []:
            desc = _texto(d.get("descripcion_producto"))
            if not desc:
                continue
            try:
                cant = "%g" % float(d.get("cantidad") or 0)
            except Exception:
                cant = _texto(d.get("cantidad"))
            grupo = _texto(d.get("categoria"))
            linea = desc + (" x" + cant if cant else "")
            if grupo:
                linea += " [" + grupo + "]"
                if grupo not in grupos:
                    grupos.append(grupo)
            productos.append(linea)
        if productos:
            partes.append("PRODUCTOS: " + "; ".join(productos))
        if grupos:
            partes.append("GRUPOS: " + "; ".join(grupos))
        if p.get("errores"):
            partes.append("ERRORES: " + " ".join(p["errores"]))
        if p.get("advertencias"):
            partes.append("ADVERTENCIAS: " + " ".join(p["advertencias"]))
        cambios = p.get("cambios") or {}
        if cambios:
            partes.append("CAMBIOS: " + "; ".join(
                "%s: %s → %s" % (v.get("etiqueta") or k,
                                 v.get("anterior") or "—", v.get("nuevo") or "—")
                for k, v in cambios.items()))
        if not partes:
            partes.append("Sin observaciones. Pedido listo para importar.")
        self.lbl_preview_sel.configure(text="\n".join(partes))

    # ------------------------------------------------------------------
    # Corrección de cabecera
    # ------------------------------------------------------------------
    def _pedido_por_iid(self):
        if self._preview_tree is None:
            return None, None
        sel = self._preview_tree.selection()
        if not sel:
            messagebox.showwarning("Aviso", "Selecciona un pedido en la vista previa.",
                                   parent=self._preview_win)
            return None, None
        idx = self._preview_indice.get(sel[0])
        if idx is None:
            return None, None
        return idx, self._analisis_preview["pedidos"][idx]

    def _editar_pedido_seleccionado(self):
        idx, pedido = self._pedido_por_iid()
        if pedido is not None:
            self._abrir_editor_pedido(idx, pedido)

    def _abrir_editor_pedido(self, idx, pedido):
        win = ctk.CTkToplevel(self._preview_win)
        win.title("Corregir pedido " + str(pedido.get("numero_pedido") or ""))
        win.geometry("720x690")
        win.minsize(620, 560)
        try:
            win.transient(self._preview_win)
            win.grab_set()
        except Exception:
            pass
        marco = ctk.CTkScrollableFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=14, pady=(12, 6))

        ctk.CTkLabel(marco, text="Pedido " + str(pedido.get("numero_pedido") or ""),
                     font=("Arial", 13, "bold"), text_color="#1f538d").pack(anchor="w", pady=(0, 8))

        def campo(etiqueta, valor, placeholder=""):
            ctk.CTkLabel(marco, text=etiqueta, font=("Arial", 10, "bold")).pack(anchor="w", pady=(4, 1))
            ent = ctk.CTkEntry(marco, placeholder_text=placeholder)
            ent.insert(0, _texto(valor))
            ent.pack(fill="x", pady=(0, 5))
            return ent

        ent_fecha = campo("Fecha de entrega (dd/mm/aaaa)", _fecha_visible(pedido.get("fecha_entrega")))
        ent_hora = campo("Hora de entrega (HH:MM)", _hora_visible(pedido.get("hora_comprometida")))
        ent_cliente = campo("Cliente", pedido.get("cliente_nombre"))
        ent_ruc = campo("RUC", pedido.get("cliente_ruc"))
        ent_codigo = campo("Código de cliente", pedido.get("cliente_codigo"))
        ent_contacto = campo("Nombre de contacto", pedido.get("contacto_nombre"))
        ent_telefono = campo("Teléfono de contacto", pedido.get("contacto_telefono"))
        ent_direccion = campo("Dirección de entrega", pedido.get("direccion"))
        ent_distrito = campo("Distrito", pedido.get("distrito"))
        ent_referencia = campo("Referencia", pedido.get("referencia"))

        def guardar():
            try:
                fecha_txt = ent_fecha.get().strip()
                hora_txt = ent_hora.get().strip()
                fecha_iso = excel.fecha(fecha_txt).isoformat() if fecha_txt else ""
                hora_iso = excel.hora(hora_txt).strftime("%H:%M:%S") if hora_txt else ""
            except ValueError as e:
                messagebox.showwarning("Fecha u hora inválida", str(e), parent=win)
                return
            pedido["fecha_entrega"] = fecha_iso
            pedido["hora_comprometida"] = hora_iso
            pedido["cliente_nombre"] = _texto(ent_cliente.get())
            pedido["cliente_ruc"] = _texto(ent_ruc.get())
            pedido["cliente_codigo"] = _texto(ent_codigo.get())
            pedido["contacto_nombre"] = _texto(ent_contacto.get())
            pedido["contacto_telefono"] = _texto(ent_telefono.get())
            pedido["direccion"] = _texto(ent_direccion.get())
            pedido["distrito"] = _texto(ent_distrito.get())
            pedido["referencia"] = _texto(ent_referencia.get())
            excel.evaluar_pedido(pedido)
            excel.recalcular_resumen(self._analisis_preview)
            try:
                db.marcar_existentes(self._analisis_preview)
            except Exception:
                pass
            win.destroy()
            self._refrescar_preview()

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=14, pady=(0, 12))
        ctk.CTkButton(pie, text="💾 Guardar cambios", fg_color="#27ae60",
                      hover_color="#1e8449", command=guardar).pack(side="right")
        ctk.CTkButton(pie, text="Cancelar", fg_color="#7f8c8d",
                      hover_color="#5d6d7e", command=win.destroy).pack(side="right", padx=(0, 8))
        try:
            win.focus_force()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Corrección de productos
    # ------------------------------------------------------------------
    def _editar_productos_seleccionado(self):
        idx, pedido = self._pedido_por_iid()
        if pedido is not None:
            self._abrir_editor_productos(idx, pedido)

    def _abrir_editor_productos(self, idx, pedido):
        win = ctk.CTkToplevel(self._preview_win)
        win.title("Productos del pedido " + str(pedido.get("numero_pedido") or ""))
        win.geometry("920x590")
        win.minsize(760, 500)
        try:
            win.transient(self._preview_win)
            win.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(win, text="PRODUCTOS DEL PEDIDO " + str(pedido.get("numero_pedido") or ""),
                     font=("Arial", 14, "bold"), text_color="#1f538d").pack(pady=(12, 6))
        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=15, pady=(0, 8))
        tabla = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("linea", "descripcion", "categoria", "cantidad"),
            show="headings", height=14, selectmode="browse"
        )
        for clave, titulo_col, ancho, alin in (
            ("linea", "Línea", 55, "center"),
            ("descripcion", "Descripción", 430, "w"),
            ("categoria", "Categoría", 190, "w"),
            ("cantidad", "Cantidad", 85, "center"),
        ):
            tabla.heading(clave, text=titulo_col)
            tabla.column(clave, width=ancho, anchor=alin, stretch=False)
        sy = ttk.Scrollbar(marco, orient="vertical", command=tabla.yview)
        tabla.configure(yscrollcommand=sy.set)
        tabla.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")

        def refrescar():
            tabla.delete(*tabla.get_children())
            for i, d in enumerate(pedido.get("detalles") or []):
                tabla.insert("", "end", iid=str(i), values=(
                    d.get("linea_origen") or "",
                    d.get("descripcion_producto") or "",
                    d.get("categoria") or "",
                    "%g" % float(d.get("cantidad") or 0),
                ))

        def recalcular():
            pedido["cantidad_total"] = sum(
                float(d.get("cantidad") or 0) for d in pedido.get("detalles") or [])
            pedido["productos_distintos"] = len({
                (_texto(d.get("descripcion_producto")).upper(),
                 _texto(d.get("categoria")).upper())
                for d in pedido.get("detalles") or []
            })
            excel.evaluar_pedido(pedido)
            excel.recalcular_resumen(self._analisis_preview)
            try:
                db.marcar_existentes(self._analisis_preview)
            except Exception:
                pass
            refrescar()
            self._refrescar_preview()

        def linea_dialogo(detalle=None):
            dlg = ctk.CTkToplevel(win)
            dlg.title("Línea de producto")
            dlg.geometry("620x310")
            try:
                dlg.transient(win)
                dlg.grab_set()
            except Exception:
                pass
            ctk.CTkLabel(dlg, text="Descripción", font=("Arial", 10, "bold")).pack(anchor="w", padx=14, pady=(12, 2))
            e_desc = ctk.CTkEntry(dlg, width=560)
            e_desc.insert(0, _texto((detalle or {}).get("descripcion_producto")))
            e_desc.pack(padx=14, pady=(0, 6))
            ctk.CTkLabel(dlg, text="Categoría", font=("Arial", 10, "bold")).pack(anchor="w", padx=14, pady=(4, 2))
            e_cat = ctk.CTkEntry(dlg, width=560)
            e_cat.insert(0, _texto((detalle or {}).get("categoria")))
            e_cat.pack(padx=14, pady=(0, 6))
            ctk.CTkLabel(dlg, text="Cantidad", font=("Arial", 10, "bold")).pack(anchor="w", padx=14, pady=(4, 2))
            e_cant = ctk.CTkEntry(dlg, width=180)
            e_cant.insert(0, "%g" % float((detalle or {}).get("cantidad") or 0))
            e_cant.pack(anchor="w", padx=14, pady=(0, 6))

            def aceptar():
                cant = excel.numero(e_cant.get())
                desc = _texto(e_desc.get())
                if not desc:
                    messagebox.showwarning("Falta descripción", "Ingresa la descripción del producto.", parent=dlg)
                    return
                if cant is None:
                    messagebox.showwarning("Cantidad inválida", "Ingresa una cantidad numérica.", parent=dlg)
                    return
                if detalle is None:
                    pedido.setdefault("detalles", []).append({
                        "linea_origen": None,
                        "item_docu": "",
                        "serie_numero": "",
                        "descripcion_producto": desc,
                        "categoria": _texto(e_cat.get()),
                        "cantidad": cant,
                        "datos_origen": {},
                    })
                else:
                    detalle["descripcion_producto"] = desc
                    detalle["categoria"] = _texto(e_cat.get())
                    detalle["cantidad"] = cant
                dlg.destroy()
                recalcular()

            pie = ctk.CTkFrame(dlg, fg_color="transparent")
            pie.pack(fill="x", padx=14, pady=(10, 10))
            ctk.CTkButton(pie, text="Guardar", fg_color="#27ae60",
                          hover_color="#1e8449", command=aceptar).pack(side="right")
            ctk.CTkButton(pie, text="Cancelar", fg_color="#7f8c8d",
                          hover_color="#5d6d7e", command=dlg.destroy).pack(side="right", padx=(0, 8))
            try:
                dlg.focus_force()
            except Exception:
                pass

        def seleccion():
            sel = tabla.selection()
            if not sel:
                return None
            try:
                return int(sel[0])
            except Exception:
                return None

        def agregar():
            linea_dialogo(None)

        def editar():
            i = seleccion()
            if i is None:
                messagebox.showwarning("Aviso", "Selecciona una línea.", parent=win)
                return
            linea_dialogo(pedido["detalles"][i])

        def eliminar():
            i = seleccion()
            if i is None:
                messagebox.showwarning("Aviso", "Selecciona una línea.", parent=win)
                return
            if not messagebox.askyesno("Confirmar", "¿Eliminar esta línea de producto?", parent=win):
                return
            pedido["detalles"].pop(i)
            recalcular()

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=15, pady=(0, 12))
        ctk.CTkButton(pie, text="➕ Agregar", width=100, fg_color="#1f538d",
                      hover_color="#163b65", command=agregar).pack(side="left")
        ctk.CTkButton(pie, text="✏️ Editar", width=100, fg_color="#8e44ad",
                      hover_color="#732d91", command=editar).pack(side="left", padx=(6, 0))
        ctk.CTkButton(pie, text="🗑 Eliminar", width=100, fg_color="#c0392b",
                      hover_color="#922b21", command=eliminar).pack(side="left", padx=(6, 0))
        ctk.CTkButton(pie, text="Cerrar", width=100, fg_color="#7f8c8d",
                      hover_color="#5d6d7e", command=win.destroy).pack(side="right")
        refrescar()
        try:
            win.focus_force()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Confirmación
    # ------------------------------------------------------------------
    def _confirmar_importacion(self):
        if getattr(self, "_importando", False):
            return
        analisis = self._analisis_preview
        if not analisis:
            return
        r = analisis.get("resumen") or {}
        if any(p.get("estado") == "error" for p in analisis.get("pedidos") or []):
            messagebox.showwarning("Errores pendientes",
                                   "Hay pedidos con errores. Corrígelos antes de importar.",
                                   parent=self._preview_win)
            return
        if r.get("errores_encabezado") or r.get("errores_filas"):
            messagebox.showwarning("Archivo con errores",
                                   "Hay columnas o filas del Excel que impiden importar. "
                                   "Revise los avisos de la vista previa.",
                                   parent=self._preview_win)
            return
        actualizar = bool(self._var_actualizar.get()) if self._var_actualizar else True

        self._set_importando(True)
        self._aviso_previo = self.lbl_aviso_preview.cget("text")
        self.lbl_aviso_preview.configure(
            text="⏳ Importando los pedidos. La ventana sigue disponible; espere a que termine.")
        try:
            self._preview_win.title("Vista previa de importación — Importando...")
        except Exception as e:
            self._set_importando(False)
            self.lbl_aviso_preview.configure(text=self._aviso_previo)
            messagebox.showerror("Error", str(e), parent=self._preview_win)
            return

        def tarea(estado):
            total = len(analisis.get("pedidos") or [])
            estado["import_total"] = total
            estado["import_progreso"] = 0

            def avance(hechos, total_avance, numero=None):
                estado["import_progreso"] = hechos
                estado["import_total"] = total_avance
                estado["import_actual"] = numero or ""

            estado["resultado"] = db.importar_analisis(
                copy.deepcopy(analisis), self.usuario_activo,
                actualizar_existentes=actualizar, commit=True,
                progreso=avance)

        def aplicar_progreso(estado):
            try:
                total = int(estado.get("import_total") or 0)
                hechos = int(estado.get("import_progreso") or 0)
                if total <= 0:
                    return
                self._progreso_import_bar.set(min(1.0, hechos / float(total)))
                if hechos >= total:
                    self._progreso_import_lbl.configure(
                        text="⏳ Importando: %d de %d · guardando cambios "
                             "finales..." % (hechos, total))
                else:
                    self._progreso_import_lbl.configure(
                        text="⏳ Importando pedido %d de %d... espere, "
                             "no cierres la ventana." % (hechos, total))
            except Exception:
                pass

        def terminar(estado):
            try:
                if estado.get("error"):
                    self._set_importando(False)
                    self.lbl_aviso_preview.configure(text=self._aviso_previo)
                    try:
                        self._preview_win.title("Vista previa de importación")
                    except Exception:
                        pass
                    messagebox.showerror(
                        "Error de importación",
                        "No se pudo guardar la importación:\n\n%s" % estado["error"],
                        parent=self._preview_win)
                    return

                res = estado.get("resultado") or {}
                self._importando = False
                self._cerrar_preview()
                self.cargar_datos()
                try:
                    registrar_auditoria(
                        self.usuario_activo, "Planificación de Despacho",
                        "Importó pedidos desde '%s': %d nuevos, %d actualizados, %d omitidos"
                        % (r.get("archivo") or "", res.get("nuevos", 0),
                           res.get("actualizados", 0), res.get("omitidos", 0)))
                except Exception:
                    pass
                messagebox.showinfo(
                    "Importación completada",
                    "Nuevos: %d\nActualizados: %d\nOmitidos: %d\nSin cambios: %d"
                    % (res.get("nuevos", 0), res.get("actualizados", 0),
                       res.get("omitidos", 0), res.get("sin_cambios", 0)),
                    parent=self.winfo_toplevel())
            except Exception as e:
                self._set_importando(False)
                messagebox.showerror(
                    "Error de importación", str(e), parent=self.winfo_toplevel())

        ejecutar_en_hilo(
            self._preview_win, tarea, aplicar=aplicar_progreso,
            al_terminar=terminar)


if __name__ == "__main__":
    # Prueba local del módulo, fuera del menú principal.
    import customtkinter as _ctk
    _root = _ctk.CTk()
    _root.geometry("1200x700")
    _frame = _ctk.CTkFrame(_root, fg_color="transparent")
    _frame.pack(fill="both", expand=True)
    _app = PlanificacionDespachoApp(_frame, "Prueba")
    _root.mainloop()
