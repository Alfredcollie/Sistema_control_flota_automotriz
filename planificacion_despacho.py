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
from datetime import datetime, timedelta, timezone
from tkinter import ttk, messagebox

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
        self._importando = False
        self._geocodificando = False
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
            barra, width=330, height=32,
            placeholder_text="Buscar pedido, cliente, dirección, contacto..."
        )
        self.ent_buscar.pack(side="left", padx=(0, 6))
        self.ent_buscar.bind("<Return>", lambda _e: self.cargar_datos())
        ctk.CTkButton(
            barra, text="🔍 Buscar", width=90, height=32,
            fg_color="#34495e", hover_color="#2c3e50", command=self.cargar_datos
        ).pack(side="left")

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
        self.btn_maps = ctk.CTkButton(
            barra2, text="🗺 Google Maps", width=135, height=30,
            font=("Arial", 10, "bold"), fg_color="#2c3e50",
            hover_color="#1c2b36", command=self._abrir_config_maps
        )
        self.btn_maps.pack(side="left", padx=(12, 0))
        self.btn_geocodificar = ctk.CTkButton(
            barra2, text="📍 Geocodificar", width=130, height=30,
            font=("Arial", 10, "bold"), fg_color="#2980b9",
            hover_color="#1f618d", command=self._geocodificar_pendientes
        )
        self.btn_geocodificar.pack(side="left", padx=(6, 0))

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
            barra3, text="Asignar", width=85, height=30,
            fg_color="#27ae60", hover_color="#1e8449",
            command=self._aplicar_asignacion_seleccionados
        ).pack(side="left", padx=(0, 6))
        ctk.CTkButton(
            barra3, text="Quitar asignación", width=130, height=30,
            fg_color="#c0392b", hover_color="#922b21",
            command=self._quitar_asignacion_seleccionados
        ).pack(side="left")
        ctk.CTkLabel(
            barra3,
            text="Ctrl/Shift + clic para varios · Clic en la columna Móvil para asignar uno",
            font=("Arial", 9, "italic"), text_color="#6c757d"
        ).pack(side="left", padx=(15, 0))

        self.lbl_resumen = ctk.CTkLabel(
            self.parent_frame, text="", font=("Arial", 10, "bold"),
            text_color="#1f538d"
        )
        self.lbl_resumen.pack(anchor="w", padx=20, pady=(4, 2))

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
                     "distrito", "direccion", "lineas", "unidades",
                     "movil", "estado", "foto"),
            show="headings", height=12, selectmode="extended"
        )
        encabezados = [
            ("numero", "Nro Pedido", 95, "w"),
            ("fecha", "Fecha", 72, "center"),
            ("hora", "Hora", 50, "center"),
            ("cliente", "Cliente", 170, "w"),
            ("contacto", "Contacto", 100, "w"),
            ("distrito", "Distrito", 95, "w"),
            ("direccion", "Dirección", 235, "w"),
            ("lineas", "Líneas", 45, "center"),
            ("unidades", "Unidades", 60, "center"),
            ("movil", "Móvil", 95, "center"),
            ("estado", "Estado", 95, "center"),
            ("foto", "Foto", 75, "center"),
        ]
        for clave, titulo, ancho, alineacion in encabezados:
            self.tabla.heading(clave, text=titulo)
            self.tabla.column(clave, width=ancho, anchor=alineacion, stretch=False)

        self.tabla.tag_configure("sin_movil", background="#fff9e6")
        self.tabla.tag_configure("con_movil", background="#f1f9f2")
        self.tabla.tag_configure("error", background="#fdeaea")
        self.tabla.tag_configure("advertencia", background="#fff4df")

        scroll_y = ttk.Scrollbar(tabla_frame, orient="vertical", command=self.tabla.yview)
        scroll_x = ttk.Scrollbar(tabla_frame, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)
        self.tabla.pack(side="left", fill="both", expand=True)
        scroll_y.pack(side="right", fill="y")
        scroll_x.pack(side="bottom", fill="x")

        self.tabla.bind("<Button-1>", self._click_tabla, add="+")
        self.tabla.bind("<Double-1>", self._doble_click_tabla, add="+")

        if not self._schema_ok:
            self.lbl_estado.configure(
                text="No se pudo preparar la base del módulo: " + self._schema_error,
                text_color="#c0392b")

    # ------------------------------------------------------------------
    # Listado
    # ------------------------------------------------------------------
    def cargar_datos(self, texto_busqueda=None, automatico=False):
        """Carga la tabla; también es llamado por F5 desde el menú principal."""
        if not self._schema_ok:
            return
        self._cargar_moviles_despacho()
        self._cerrar_combo_inline()
        if texto_busqueda is None:
            try:
                texto_busqueda = self.ent_buscar.get().strip()
            except Exception:
                texto_busqueda = ""
        filtro_movil = None
        filtro_tipo = None
        try:
            etiqueta_movil = self.cmb_filtro_movil.get()
            if etiqueta_movil != "Todas":
                filtro_movil = self._mapa_filtro_movil.get(etiqueta_movil, None)
            tipo = self.cmb_filtro_tipo.get()
            if tipo == "Moto":
                filtro_tipo = "moto"
            elif tipo == "Auto":
                filtro_tipo = "auto"
            filas = db.listar_pedidos(
                texto_busqueda=texto_busqueda,
                id_vehiculo=filtro_movil,
                tipo_unidad=filtro_tipo,
            )
        except Exception as e:
            if not automatico:
                messagebox.showerror("Error", "No se pudieron cargar los pedidos:\n%s" % e,
                                     parent=self.winfo_toplevel())
            return

        fotos_por_pedido = {}
        try:
            for evento in db.listar_eventos_app(limite=2000):
                id_pedido = evento.get("id_pedido")
                if id_pedido and evento.get("tiene_foto") and id_pedido not in fotos_por_pedido:
                    fotos_por_pedido[id_pedido] = evento["id"]
        except Exception:
            pass
        self._foto_evento_por_pedido = fotos_por_pedido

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
            tags = ("sin_movil",) if not r.get("placa") else ("con_movil",)
            self.tabla.insert(
                "", "end", iid=iid,
                values=(
                    r.get("numero_pedido") or "",
                    _fecha_visible(r.get("fecha_entrega")),
                    _hora_visible(r.get("hora_comprometida")),
                    r.get("cliente_nombre") or "",
                    _contacto(r),
                    r.get("distrito") or "",
                    r.get("direccion") or "",
                    r.get("lineas") or 0,
                    ("%g" % float(r.get("unidades") or 0)),
                    movil,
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
        self.lbl_resumen.configure(
            text="Pedidos: %d   ·   Asignados: %d   ·   Sin móvil: %d   ·   "
                 "Móviles de despacho: %d   ·   Sin contacto: %d"
                 % (len(filas), len(filas) - sin_movil, sin_movil,
                    len(self._moviles_despacho), sin_contacto)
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
                or self._importando or self._geocodificando):
            self._programar_actualizacion()
            return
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

    def _tabla_columna_foto(self):
        try:
            columnas = list(self.tabla["columns"])
            return "#%d" % (columnas.index("foto") + 1)
        except Exception:
            return "#12"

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
            if fila and columna == self._tabla_columna_movil():
                self._abrir_combo_movil(fila)
                return "break"
        except Exception:
            pass
        self.abrir_detalle()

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
        self._guardar_asignacion([int(fila)], nuevo)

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
        self._guardar_asignacion(ids, self._label_movil_a_id.get(etiqueta))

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
        win.geometry("920x620")
        win.minsize(760, 480)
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
            text="Marque las unidades que se usarán para despacho. "
                 "Solo se clasifican como Moto o Auto. "
                 "Las unidades no operativas no aparecen.",
            font=("Arial", 10), text_color="#6c757d", justify="left",
            wraplength=850
        ).pack(anchor="w", padx=16, pady=(0, 8))
        if not unidades:
            ctk.CTkLabel(win, text="No hay unidades operativas en la flota.",
                         text_color="#c0392b").pack(pady=30)
            ctk.CTkButton(win, text="Cerrar", command=win.destroy).pack()
            return

        cab = ctk.CTkFrame(win, fg_color="transparent")
        cab.pack(fill="x", padx=20, pady=(0, 2))
        ctk.CTkLabel(cab, text="Despacho", width=78, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Placa", width=100, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Tipo", width=90, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Marca / modelo", width=180, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Categoría", width=80, font=("Arial", 9, "bold")).pack(side="left")
        ctk.CTkLabel(cab, text="Conductor", width=220, font=("Arial", 9, "bold")).pack(side="left")

        contenedor = ctk.CTkScrollableFrame(win, fg_color="transparent")
        contenedor.pack(fill="both", expand=True, padx=12, pady=(0, 8))
        variables = []
        for u in unidades:
            fila = ctk.CTkFrame(contenedor, fg_color="#f8f9fa", corner_radius=6,
                                border_width=1, border_color="#e0e0e0")
            fila.pack(fill="x", padx=4, pady=3)
            var = tk.BooleanVar(master=win, value=bool(u.get("disponible_despacho")))
            tipo_var = tk.StringVar(
                master=win,
                value="Moto" if str(u.get("tipo_unidad")).lower() == "moto" else "Auto")
            ctk.CTkCheckBox(fila, text="", variable=var, width=42).pack(
                side="left", padx=(10, 22), pady=8)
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
            variables.append((u, var, tipo_var))

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(0, 12))

        def seleccionar(valor):
            for _u, var, _t in variables:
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

        def guardar():
            datos = []
            for u, var, tipo_var in variables:
                datos.append({
                    "id": u["id"],
                    "tipo_unidad": "moto" if tipo_var.get() == "Moto" else "auto",
                    "disponible_despacho": bool(var.get()),
                })
            try:
                db.guardar_config_unidades(datos)
                win.destroy()
                self.cargar_datos()
                try:
                    registrar_auditoria(
                        self.usuario_activo, "Planificación de Despacho",
                        "Actualizó las unidades de despacho (Moto/Auto)")
                except Exception:
                    pass
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=win)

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
        datos = db.contar_pedidos_por_movil()
        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("Pedidos por móvil")
        win.geometry("720x520")
        try:
            win.transient(self.winfo_toplevel())
        except Exception:
            pass
        ctk.CTkLabel(
            win, text="PEDIDOS POR MÓVIL DE DESPACHO",
            font=("Arial", 15, "bold"), text_color="#1f538d"
        ).pack(pady=(12, 8))
        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=16, pady=(0, 12))
        tabla = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("placa", "tipo", "marca", "pedidos"),
            show="headings", height=12
        )
        for clave, titulo_col, ancho, alin in (
            ("placa", "Placa", 110, "center"),
            ("tipo", "Tipo", 80, "center"),
            ("marca", "Marca / modelo", 300, "w"),
            ("pedidos", "Pedidos asignados", 130, "center"),
        ):
            tabla.heading(clave, text=titulo_col)
            tabla.column(clave, width=ancho, anchor=alin, stretch=False)
        sy = ttk.Scrollbar(marco, orient="vertical", command=tabla.yview)
        tabla.configure(yscrollcommand=sy.set)
        tabla.pack(side="left", fill="both", expand=True)
        sy.pack(side="right", fill="y")
        total = 0
        for u in datos.get("unidades") or []:
            total += int(u.get("pedidos") or 0)
            marca = " ".join(x for x in (u.get("marca"), u.get("modelo")) if x)
            tabla.insert("", "end", values=(
                u.get("placa") or "",
                "Moto" if u.get("tipo_unidad") == "moto" else "Auto",
                marca,
                u.get("pedidos") or 0,
            ))
        tabla.insert("", "end", values=(
            "SIN ASIGNAR", "—", "Pedidos pendientes de móvil",
            datos.get("sin_asignar") or 0))
        ctk.CTkLabel(
            win,
            text="Asignados a móviles de despacho: %d   ·   Sin asignar: %d"
                 % (total, datos.get("sin_asignar") or 0),
            font=("Arial", 10, "bold"), text_color="#1f538d"
        ).pack(pady=(0, 8))
        ctk.CTkButton(win, text="Cerrar", width=100, command=win.destroy,
                      fg_color="#7f8c8d").pack(pady=(0, 10))
        try:
            win.focus_force()
        except Exception:
            pass

    # ------------------------------------------------------------------
    # Google Maps: clave y geocodificación
    # ------------------------------------------------------------------
    def _abrir_config_maps(self):
        configurada, origen = google_maps.clave_configurada()
        win = ctk.CTkToplevel(self.winfo_toplevel())
        win.title("Google Maps")
        self._ajustar_ventana(win, 680, 430, minimo_ancho=620, minimo_alto=380)
        try:
            win.transient(self.winfo_toplevel())
            win.grab_set()
        except Exception:
            pass
        ctk.CTkLabel(
            win, text="GOOGLE MAPS",
            font=("Arial", 16, "bold"), text_color="#1f538d"
        ).pack(anchor="w", padx=16, pady=(14, 2))
        ctk.CTkLabel(
            win,
            text="La clave se guarda en el llavero del sistema, no en el código. "
                 "Habilite Geocoding API, Routes API y Maps JavaScript API, "
                 "con restricciones y facturación controlada.",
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
                    text="Clave configurada (" + (fuente or "llavero") + ").",
                    text_color="#1e7c2b")
            else:
                lbl_estado.configure(
                    text="No hay clave de Google Maps configurada.",
                    text_color="#c0392b")

        reflejar_estado()
        ctk.CTkLabel(win, text="Nueva API Key:",
                     font=("Arial", 10, "bold")).pack(anchor="w", padx=16, pady=(8, 2))
        ent_clave = ctk.CTkEntry(win, width=620, show="•",
                                 placeholder_text="Pegue aquí la clave de Google Maps")
        ent_clave.pack(anchor="w", padx=16, pady=(0, 6))
        lbl_prueba = ctk.CTkLabel(
            win, text="", font=("Arial", 10), text_color="#34495e",
            justify="left", wraplength=620
        )
        lbl_prueba.pack(anchor="w", padx=16, pady=(2, 4))

        def guardar():
            clave = ent_clave.get().strip()
            if not clave:
                messagebox.showwarning(
                    "Falta la clave", "Pegue la API Key de Google Maps.", parent=win)
                return
            try:
                google_maps.guardar_clave(clave)
                ent_clave.delete(0, "end")
                reflejar_estado()
                messagebox.showinfo(
                    "Clave guardada",
                    "La clave quedó guardada en el llavero del sistema.",
                    parent=win)
            except Exception as e:
                messagebox.showerror("No se pudo guardar", str(e), parent=win)

        def probar():
            clave = ent_clave.get().strip()
            if not clave:
                clave, _origen = google_maps.obtener_clave()
            if not clave:
                messagebox.showwarning(
                    "Falta la clave", "Pegue la API Key de Google Maps.", parent=win)
                return
            lbl_prueba.configure(text="Probando con la dirección de la tienda central...")

            def tarea(estado):
                estado["res"] = google_maps.geocodificar(
                    "Av. Del Ejército 1324", "Magdalena del Mar", clave)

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
                    "¿Eliminar la clave de Google Maps del llavero?", parent=win):
                return
            google_maps.eliminar_clave()
            reflejar_estado()

        pie = ctk.CTkFrame(win, fg_color="transparent")
        pie.pack(fill="x", padx=16, pady=(8, 12))
        ctk.CTkButton(pie, text="💾 Guardar", width=110, height=30,
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=guardar).pack(side="left")
        ctk.CTkButton(pie, text="🔎 Probar", width=105, height=30,
                      fg_color="#2980b9", hover_color="#1f618d",
                      command=probar).pack(side="left", padx=(6, 0))
        ctk.CTkButton(pie, text="🗑 Eliminar clave", width=145, height=30,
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
                "Google Maps no configurado",
                "Primero cargue la API Key en «🗺 Google Maps».",
                parent=self.winfo_toplevel())
            self._abrir_config_maps()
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
                "Se consultarán %d dirección(es) en Google Maps.\n\n"
                "Esto puede consumir cuota o facturación de Google Maps. "
                "¿Continuar?" % (len(pendientes) + len(puntos)),
                parent=self.winfo_toplevel()):
            return

        self._geocodificando = True
        try:
            self.btn_geocodificar.configure(state="disabled")
        except Exception:
            pass
        self.lbl_estado.configure(
            text="⏳ Geocodificando direcciones en Google Maps...",
            text_color="#1f538d")

        def tarea(estado):
            total = len(pendientes) + len(puntos)
            estado["total"] = total
            estado["progreso"] = 0
            conteo = {"validada": 0, "revisar": 0,
                      "sin_resultado": 0, "error": 0}
            base_ok = 0
            for i, p in enumerate(pendientes, start=1):
                try:
                    consulta = google_maps.construir_consulta(
                        p.get("direccion"), p.get("distrito"))
                    h = google_maps.hash_consulta(consulta)
                    res = db.obtener_cache_geocodificacion(h)
                    if not res:
                        res = google_maps.geocodificar(
                            p.get("direccion"), p.get("distrito"), clave)
                        db.guardar_cache_geocodificacion(h, consulta, res)
                    db.guardar_geocodificacion_pedido(p["id"], res)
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
                    if not res:
                        res = google_maps.geocodificar(
                            p.get("direccion"), p.get("distrito"), clave)
                        db.guardar_cache_geocodificacion(h, consulta, res)
                    if res.get("estado") == "validada":
                        if db.guardar_geocodificacion_punto(p["id"], res):
                            base_ok += 1
                    estado["progreso"] = estado.get("progreso", 0) + 1
                except Exception:
                    estado["progreso"] = estado.get("progreso", 0) + 1
            estado["conteo"] = conteo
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
            if estado.get("error"):
                self.lbl_estado.configure(
                    text="Error geocodificando: " + str(estado["error"]),
                    text_color="#c0392b")
                messagebox.showerror(
                    "Error de Google Maps", str(estado["error"]),
                    parent=self.winfo_toplevel())
                return
            c = estado.get("conteo") or {}
            base_ok = estado.get("base_ok") or 0
            base_total = estado.get("base_total") or 0
            texto = (
                "Validadas: %d\nPor revisar: %d\nSin resultado: %d\nErrores: %d\n"
                "Punto de partida validado: %d de %d"
                % (c.get("validada", 0), c.get("revisar", 0),
                   c.get("sin_resultado", 0), c.get("error", 0),
                   base_ok, base_total))
            self.lbl_estado.configure(
                text="Geocodificación terminada: %d validadas, %d por revisar."
                     % (c.get("validada", 0), c.get("revisar", 0)),
                text_color="#1e7c2b")
            messagebox.showinfo(
                "Geocodificación terminada", texto,
                parent=self.winfo_toplevel())

        ejecutar_en_hilo(
            self.winfo_toplevel(), tarea, aplicar=aplicar, al_terminar=terminar)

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

    def _mostrar_visor_foto(self, datos):
        try:
            raw = self._seg_decodificar_foto(datos)
            imagen = Image.open(io.BytesIO(raw))
            imagen = ImageOps.exif_transpose(imagen).convert("RGB")
            imagen.thumbnail((900, 560))
        except Exception as e:
            messagebox.showerror("Seguimiento",
                                 "No se pudo abrir la foto: %s" % e,
                                 parent=self._seg_win or self.winfo_toplevel())
            return

        visor = ctk.CTkToplevel(self._seg_win or self.winfo_toplevel())
        visor.title("Evidencia fotográfica")
        self._ajustar_ventana(visor, 980, 760, minimo_ancho=800, minimo_alto=620)
        try:
            visor.transient(self._seg_win or self.winfo_toplevel())
            visor.grab_set()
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
        campos = [
            ("Nro Pedido", pedido.get("numero_pedido")),
            ("Fecha de entrega", _fecha_visible(pedido.get("fecha_entrega"))),
            ("Hora de entrega", _hora_visible(pedido.get("hora_comprometida"))),
            ("Cliente", pedido.get("cliente_nombre")),
            ("RUC", pedido.get("cliente_ruc")),
            ("Código cliente", pedido.get("cliente_codigo")),
            ("Contacto", pedido.get("contacto_nombre")),
            ("Teléfono", pedido.get("contacto_telefono")),
            ("Dirección", pedido.get("direccion")),
            ("Distrito", pedido.get("distrito")),
            ("Referencia", pedido.get("referencia")),
            ("Estado", pedido.get("estado")),
        ]
        for idx, (nombre, valor) in enumerate(campos):
            ctk.CTkLabel(cabeza, text=str(nombre) + ":", font=("Arial", 10, "bold"),
                         text_color="#34495e").grid(row=idx // 2, column=(idx % 2) * 2,
                                                    sticky="nw", padx=(12, 4), pady=3)
            ctk.CTkLabel(cabeza, text=_texto(valor) or "—", font=("Arial", 10),
                         justify="left", wraplength=310, anchor="w"
                         ).grid(row=idx // 2, column=(idx % 2) * 2 + 1,
                                sticky="nw", padx=(0, 10), pady=3)

        ctk.CTkLabel(win, text="Productos", font=("Arial", 12, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=20, pady=(8, 3))
        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=15, pady=(0, 10))
        tabla = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("linea", "descripcion", "categoria", "cantidad"),
            show="headings", height=12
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
        ctk.CTkButton(win, text="Cerrar", width=100, command=win.destroy,
                      fg_color="#7f8c8d").pack(pady=(0, 12))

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
                     font=("Arial", 15, "bold"), text_color="#1f538d").pack(pady=(12, 8))
        marco = ctk.CTkFrame(win, fg_color="transparent")
        marco.pack(fill="both", expand=True, padx=15, pady=(0, 12))
        tabla = ttk.Treeview(
            marco, style="Despacho.Treeview",
            columns=("fecha", "archivo", "usuario", "filas", "pedidos",
                     "nuevos", "actualizados", "omitidos", "estado"),
            show="headings", height=12, selectmode="browse"
        )
        for clave, titulo_col, ancho, alin in (
            ("fecha", "Fecha", 130, "center"),
            ("archivo", "Archivo", 250, "w"),
            ("usuario", "Usuario", 110, "w"),
            ("filas", "Filas", 55, "center"),
            ("pedidos", "Pedidos", 65, "center"),
            ("nuevos", "Nuevos", 60, "center"),
            ("actualizados", "Actualizados", 85, "center"),
            ("omitidos", "Omitidos", 65, "center"),
            ("estado", "Estado", 100, "center"),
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
            archivo = valores[1] if len(valores) > 1 else ""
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
        self._crear_metrica(metricas, "lineas", "Líneas de producto", 2, 0)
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

        marco = ctk.CTkFrame(win, fg_color="transparent")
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
            ("lineas", "Líneas", 55, "center"),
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
        existentes = r.get("pedidos_existentes", 0)
        mensaje = "¿Importar %d pedido(s)?" % len(analisis.get("pedidos") or [])
        if existentes:
            if actualizar:
                mensaje += ("\n%d ya existen: se actualizarán los datos modificados." % existentes)
            else:
                mensaje += ("\n%d ya existen: se omitirán." % existentes)
        mensaje += ("\nNo se modifican asignaciones de móviles, estados de entrega "
                    "ni planificaciones.")
        if not messagebox.askyesno("Confirmar importación", mensaje, parent=self._preview_win):
            return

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
            estado["resultado"] = db.importar_analisis(
                copy.deepcopy(analisis), self.usuario_activo,
                actualizar_existentes=actualizar, commit=True)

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

        ejecutar_en_hilo(self._preview_win, tarea, al_terminar=terminar)


if __name__ == "__main__":
    # Prueba local del módulo, fuera del menú principal.
    import customtkinter as _ctk
    _root = _ctk.CTk()
    _root.geometry("1200x700")
    _frame = _ctk.CTkFrame(_root, fg_color="transparent")
    _frame.pack(fill="both", expand=True)
    _app = PlanificacionDespachoApp(_frame, "Prueba")
    _root.mainloop()
