# -*- coding: utf-8 -*-
"""Módulo «Asistencia GPS» del programa de Flota.

Muestra las marcaciones que los choferes registran desde la app Android:
  * primera marca del día = LLEGADA
  * última marca del día  = SALIDA (solo cuando hay dos o más marcas)
  * cada marca guarda GPS, ubicación, selfie y resultado del reconocimiento.

Los datos viven en Supabase (tabla asistencia_marcaciones) y se alimentan desde
la API de Render (api_asistencia.py).
"""
from __future__ import annotations

import base64
import importlib
import io
import os
from datetime import date, datetime, timedelta

import tkinter as tk
from tkinter import messagebox, ttk

import customtkinter as ctk

from conexion import conectar_db, liberar_conexion, registrar_auditoria
from dialogos_seguros import guardar_archivo_dialogo
import asistencia_gps_core as core


def _fecha_desde_texto(texto):
    """Acepta dd/mm/yyyy (preferido) y también yyyy-mm-dd."""
    texto = str(texto or "").strip()
    for formato in ("%d/%m/%Y", "%Y-%m-%d", "%d-%m-%Y"):
        try:
            return datetime.strptime(texto, formato).date()
        except Exception:
            continue
    return None


def _texto_fecha(dia):
    return dia.strftime("%d/%m/%Y")


class AsistenciaGPSApp(ctk.CTkFrame):
    """Pantalla principal del reporte de Asistencia GPS."""

    def __init__(self, contenedor, usuario="Sistema", rol=""):
        super().__init__(contenedor, fg_color="transparent")
        self.pack(fill="both", expand=True)
        self.usuario = usuario
        # Rol con el que se abrió el módulo. Si no llega (por ejemplo, porque
        # control_general.py todavía no se ha reiniciado), se consulta a la
        # tabla `usuarios` al momento de editar o borrar.
        self.rol = str(rol or "").strip()
        self._resumenes = []
        self._mapa_iid = {}
        self._imagenes = []
        self._menu_contextual_abierto = None
        self._choferes = []  # [(etiqueta, dni)]
        self._construir()
        self.after(120, self.recargar)

    # ------------------------------------------------------------------
    # Interfaz
    # ------------------------------------------------------------------
    def _construir(self):
        cab = ctk.CTkFrame(self, fg_color="#1f538d", corner_radius=8)
        cab.pack(fill="x", padx=10, pady=(10, 6))
        ctk.CTkLabel(cab, text="📍 Asistencia GPS (App Flota)",
                     font=("Arial", 19, "bold"), text_color="white").pack(side="left", padx=14, pady=10)
        ctk.CTkLabel(cab, text="Llegada = primera marca  ·  Salida = última marca del día  ·  radio GPS",
                     font=("Arial", 10), text_color="#d6eaf8").pack(side="left", padx=6)
        ctk.CTkButton(cab, text="🔄 Actualizar", width=120, font=("Arial", 11, "bold"),
                      fg_color="#2c3e50", hover_color="#1b2631",
                      command=self.recargar).pack(side="right", padx=10, pady=8)
        ctk.CTkButton(cab, text="📤 Exportar Excel", width=145, font=("Arial", 11, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=self.exportar_excel).pack(side="right", padx=(0, 8), pady=8)

        f_filtros = ctk.CTkFrame(self, corner_radius=8, fg_color="#f2f4f7", border_width=1, border_color="#d5dbe3")
        f_filtros.pack(fill="x", padx=10, pady=(0, 6))
        hoy = date.today()
        desde_def = hoy - timedelta(days=6)
        ctk.CTkLabel(f_filtros, text="Desde:", font=("Arial", 11, "bold")).pack(side="left", padx=(12, 4), pady=8)
        self.ent_desde = ctk.CTkEntry(f_filtros, width=105, placeholder_text="dd/mm/aaaa")
        self.ent_desde.pack(side="left", pady=8)
        self.ent_desde.insert(0, _texto_fecha(desde_def))
        ctk.CTkLabel(f_filtros, text="Hasta:", font=("Arial", 11, "bold")).pack(side="left", padx=(12, 4))
        self.ent_hasta = ctk.CTkEntry(f_filtros, width=105, placeholder_text="dd/mm/aaaa")
        self.ent_hasta.pack(side="left", pady=8)
        self.ent_hasta.insert(0, _texto_fecha(hoy))
        ctk.CTkLabel(f_filtros, text="Chofer:", font=("Arial", 11, "bold")).pack(side="left", padx=(12, 4))
        self.cmb_chofer = ctk.CTkComboBox(f_filtros, values=["Todos los choferes"], width=235, state="readonly")
        self.cmb_chofer.pack(side="left", pady=8)
        self.cmb_chofer.set("Todos los choferes")
        ctk.CTkButton(f_filtros, text="🔎 Buscar", width=90, font=("Arial", 11, "bold"),
                      command=self.recargar).pack(side="left", padx=(12, 4), pady=8)
        ctk.CTkButton(f_filtros, text="Hoy", width=55, fg_color="#5d6d7e", hover_color="#465563",
                      command=lambda: self._atajo_fechas(0)).pack(side="left", padx=2, pady=8)
        ctk.CTkButton(f_filtros, text="7 días", width=65, fg_color="#5d6d7e", hover_color="#465563",
                      command=lambda: self._atajo_fechas(6)).pack(side="left", padx=2, pady=8)
        ctk.CTkButton(f_filtros, text="Este mes", width=78, fg_color="#5d6d7e", hover_color="#465563",
                      command=self._atajo_mes).pack(side="left", padx=2, pady=8)
        ctk.CTkButton(f_filtros, text="1.ª quincena en curso", width=140, fg_color="#5d6d7e",
                      hover_color="#465563", font=("Arial", 10, "bold"),
                      command=lambda: self._atajo_quincena(1)).pack(side="left", padx=2, pady=8)
        ctk.CTkButton(f_filtros, text="2.ª quincena en curso", width=140, fg_color="#5d6d7e",
                      hover_color="#465563", font=("Arial", 10, "bold"),
                      command=lambda: self._atajo_quincena(2)).pack(side="left", padx=2, pady=8)

        f_kpis = ctk.CTkFrame(self, fg_color="transparent")
        f_kpis.pack(fill="x", padx=10, pady=(0, 6))
        self.lbl_kpi_dias = self._kpi(f_kpis, "📅 Días con marcas")
        self.lbl_kpi_marcas = self._kpi(f_kpis, "📍 Marcas registradas")
        self.lbl_kpi_choferes = self._kpi(f_kpis, "👤 Choferes")
        self.lbl_kpi_horas = self._kpi(f_kpis, "⏱️ Tiempo acumulado")

        f_tabla = ctk.CTkFrame(self, corner_radius=8, fg_color="#ffffff", border_width=1, border_color="#d5dbe3")
        f_tabla.pack(fill="both", expand=True, padx=10, pady=(0, 8))

        self._estilo = ttk.Style()
        try:
            self._estilo.configure("Asistencia.Treeview",
                                   font=("Arial", 10), rowheight=27,
                                   background="#ffffff", fieldbackground="#ffffff")
            self._estilo.configure("Asistencia.Treeview.Heading",
                                   font=("Arial", 9, "bold"), foreground="#1b2631",
                                   background="#dfeaf5", relief="flat", padding=(6, 5))
            self._estilo.map("Asistencia.Treeview.Heading",
                             foreground=[("active", "#1b2631")],
                             background=[("active", "#c9dbed")])
            self._estilo.map("Asistencia.Treeview",
                             background=[("selected", "#d6eaf8")],
                             foreground=[("selected", "#1b2631")])
        except Exception:
            pass

        columnas = ("fecha", "chofer", "dni", "placa", "actividad", "llegada", "salida", "duracion",
                    "marcas", "lugar", "distancia", "facial")
        titulos = {
            "fecha": "Fecha", "chofer": "Chofer", "dni": "DNI", "placa": "Placa",
            "actividad": "Actividad",
            "llegada": "Llegada", "salida": "Salida", "duracion": "Duración",
            "marcas": "Marcas", "lugar": "Lugar (1.ª marca)",
            "distancia": "Distancia", "facial": "Rostro",
        }
        anchos = {"fecha": 88, "chofer": 240, "dni": 82, "placa": 90, "actividad": 105,
                  "llegada": 78, "salida": 78,
                  "duracion": 95, "marcas": 58, "lugar": 150, "distancia": 78, "facial": 72}
        self.tabla = ttk.Treeview(f_tabla, columns=columnas, show="headings",
                                  style="Asistencia.Treeview", selectmode="browse")
        for col in columnas:
            self.tabla.heading(col, text=titulos[col])
            self.tabla.column(col, width=anchos[col], minwidth=45,
                              anchor="w" if col in ("chofer", "lugar") else "center",
                              stretch=(col == "chofer"))
        sb_y = ttk.Scrollbar(f_tabla, orient="vertical", command=self.tabla.yview)
        sb_x = ttk.Scrollbar(f_tabla, orient="horizontal", command=self.tabla.xview)
        self.tabla.configure(yscrollcommand=sb_y.set, xscrollcommand=sb_x.set)
        self.tabla.grid(row=0, column=0, sticky="nsew", padx=(6, 0), pady=(6, 0))
        sb_y.grid(row=0, column=1, sticky="ns", pady=(6, 0))
        sb_x.grid(row=1, column=0, sticky="ew", padx=(6, 0))
        f_tabla.grid_rowconfigure(0, weight=1)
        f_tabla.grid_columnconfigure(0, weight=1)
        self.tabla.bind("<Double-1>", self._ver_detalle)
        self.tabla.bind("<Return>", self._ver_detalle)
        # Menú contextual (solo Administrador / Super Administrador):
        # clic derecho en Windows/Linux; clic secundario y Control+clic en Mac.
        self.tabla.bind("<Button-3>", self._menu_contextual)
        self.tabla.bind("<Button-2>", self._menu_contextual)
        self.tabla.bind("<Control-Button-1>", self._menu_contextual)

        pie = ctk.CTkFrame(self, fg_color="transparent")
        pie.pack(fill="x", padx=12, pady=(0, 8))
        self.lbl_estado = ctk.CTkLabel(pie, text="", font=("Arial", 10), text_color="#5d6d7e", anchor="w")
        self.lbl_estado.pack(side="left")
        ctk.CTkButton(pie, text="🔍 Ver detalle y selfie (doble clic en la fila)", width=330,
                      height=28, font=("Arial", 10, "bold"), fg_color="#34495e", hover_color="#2c3e50",
                      command=self._ver_detalle).pack(side="right")
        if self._puede_editar():
            ctk.CTkButton(pie, text="➕ Registrar llegada/salida (contingencia)", width=340,
                          height=28, font=("Arial", 10, "bold"), fg_color="#b9770e",
                          hover_color="#935f05",
                          command=self._registrar_contingencia).pack(side="right", padx=(0, 8))
        ayuda = ("Regla: si el chofer marca una sola vez en el día, queda solo como llegada (sin salida).  "
                 "La placa y la actividad se eligen en la app después de la llegada y quedan para todo el día.")
        if self._puede_editar():
            ayuda += "  ·  Clic derecho en una fila: Editar / Borrar el día."
        ctk.CTkLabel(self, text=ayuda,
                     font=("Arial", 9, "italic"), text_color="#7f8c8d").pack(anchor="w", padx=14, pady=(0, 6))

    def _kpi(self, padre, titulo):
        f = ctk.CTkFrame(padre, corner_radius=8, fg_color="#eef3f8", border_width=1, border_color="#d5dfe9")
        f.pack(side="left", fill="x", expand=True, padx=4)
        ctk.CTkLabel(f, text=titulo, font=("Arial", 9, "bold"), text_color="#5d6d7e").pack(anchor="w", padx=10, pady=(6, 0))
        lbl = ctk.CTkLabel(f, text="—", font=("Arial", 19, "bold"), text_color="#1f538d")
        lbl.pack(anchor="w", padx=10, pady=(0, 6))
        return lbl

    # ------------------------------------------------------------------
    # Filtros y carga
    # ------------------------------------------------------------------
    def _atajo_fechas(self, dias_atras):
        hoy = date.today()
        self.ent_desde.delete(0, "end")
        self.ent_desde.insert(0, _texto_fecha(hoy - timedelta(days=dias_atras)))
        self.ent_hasta.delete(0, "end")
        self.ent_hasta.insert(0, _texto_fecha(hoy))
        self.recargar()

    def _atajo_mes(self):
        hoy = date.today()
        self.ent_desde.delete(0, "end")
        self.ent_desde.insert(0, _texto_fecha(hoy.replace(day=1)))
        self.ent_hasta.delete(0, "end")
        self.ent_hasta.insert(0, _texto_fecha(hoy))
        self.recargar()

    def _atajo_quincena(self, numero):
        """1.ª quincena = días 1–15; 2.ª quincena = 16–último día del mes."""
        desde, hasta = core.rango_quincena(numero, date.today())
        self.ent_desde.delete(0, "end")
        self.ent_desde.insert(0, _texto_fecha(desde))
        self.ent_hasta.delete(0, "end")
        self.ent_hasta.insert(0, _texto_fecha(hasta))
        self.recargar()

    # ------------------------------------------------------------------
    # Permisos y menú contextual
    # ------------------------------------------------------------------
    def _rol_actual(self):
        if self.rol:
            return self.rol
        conn = conectar_db(silencioso=True)
        if not conn:
            return ""
        try:
            with conn.cursor() as cur:
                cur.execute("SELECT rol FROM usuarios WHERE usuario = %s", (self.usuario,))
                fila = cur.fetchone()
                return str(fila[0] or "").strip() if fila else ""
        except Exception:
            return ""
        finally:
            liberar_conexion(conn)

    def _puede_editar(self):
        return core.puede_editar_marcas(self._rol_actual())

    def _resumen_de_iid(self, iid):
        idx = self._mapa_iid.get(iid)
        if idx is None or idx >= len(self._resumenes):
            return None
        return self._resumenes[idx]

    def _menu_contextual(self, evento):
        iid = self.tabla.identify_row(evento.y)
        if not iid:
            return "break"
        self.tabla.selection_set(iid)
        self.tabla.focus(iid)
        if not self._puede_editar():
            return "break"
        resumen = self._resumen_de_iid(iid)
        if not resumen:
            return "break"
        menu = tk.Menu(self, tearoff=0)
        menu.add_command(label="%s · %s" % (resumen.get("nombre") or "Chofer", resumen.get("fecha_texto") or ""),
                         state="disabled")
        menu.add_separator()
        menu.add_command(label="✏️ Editar", command=lambda r=resumen: self._editar_dia(r))
        menu.add_command(label="🗑️ Borrar", command=lambda r=resumen: self._borrar_dia(r))
        self._menu_contextual_abierto = menu
        try:
            menu.tk_popup(int(evento.x_root), int(evento.y_root))
        finally:
            try:
                menu.grab_release()
            except Exception:
                pass
        return "break"

    def _editar_dia(self, resumen):
        rol = self._rol_actual()
        if not core.puede_editar_marcas(rol):
            messagebox.showwarning(
                "Permiso",
                "Solo un Administrador o Super Administrador puede editar marcas.",
                parent=self)
            return
        try:
            import editor_asistencia_gps
            importlib.reload(editor_asistencia_gps)
            editor_asistencia_gps.abrir_editor_marcas_dia(
                padre=self.winfo_toplevel(),
                resumen=resumen,
                usuario=self.usuario,
                rol=rol,
                al_guardar=self.recargar,
            )
        except Exception as e:
            messagebox.showerror("Asistencia GPS", "No se pudo abrir el editor:\n%s" % e, parent=self)

    def _borrar_dia(self, resumen):
        if not self._puede_editar():
            messagebox.showwarning(
                "Permiso",
                "Solo un Administrador o Super Administrador puede borrar marcas.",
                parent=self)
            return
        marcas = resumen.get("marcas") or []
        ids = [m.get("id") for m in marcas if m.get("id") is not None]
        if not ids:
            messagebox.showinfo("Asistencia GPS", "El día no tiene marcas para borrar.", parent=self)
            return
        horas = ", ".join(core.hora_texto(m.get("fecha_hora")) or "—" for m in marcas)
        mensaje = (
            "¿Borrar TODAS las marcas de %s del %s?\n\n"
            "Se eliminarán %d marca(s) (%s), con sus selfies y fotos del tablero.\n"
            "Esta acción no se puede deshacer."
        ) % (resumen.get("nombre") or "el chofer", resumen.get("fecha_texto") or "", len(ids), horas)
        if not messagebox.askyesno("Borrar marcas del día", mensaje, parent=self,
                                   icon="warning", default="no"):
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showerror("Sin conexión", "No se pudo conectar con Supabase.", parent=self)
            return
        try:
            eliminadas = core.eliminar_marcas(conn, ids)
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Asistencia GPS", "No se pudieron borrar las marcas:\n%s" % e, parent=self)
            return
        finally:
            liberar_conexion(conn)
        registrar_auditoria(
            self.usuario, "Asistencia GPS",
            "Borró las marcas del día %s del chofer %s (DNI %s): %d marca(s), IDs %s" % (
                resumen.get("fecha_texto") or "", resumen.get("nombre") or "", resumen.get("dni") or "",
                eliminadas, ", ".join(str(x) for x in ids)))
        self.recargar()
        messagebox.showinfo("Asistencia GPS", "Se borraron %d marca(s)." % eliminadas, parent=self)

    def _registrar_contingencia(self):
        rol = self._rol_actual()
        if not core.puede_editar_marcas(rol):
            messagebox.showwarning(
                "Permiso",
                "Solo un Administrador o Super Administrador puede registrar marcas por contingencia.",
                parent=self)
            return
        try:
            import registro_contingencia_asistencia_gps
            importlib.reload(registro_contingencia_asistencia_gps)
            registro_contingencia_asistencia_gps.abrir_registro_contingencia(
                padre=self.winfo_toplevel(),
                usuario=self.usuario,
                rol=rol,
                al_guardar=self.recargar,
                dni_inicial=self._dni_seleccionado(),
            )
        except Exception as e:
            messagebox.showerror(
                "Asistencia GPS",
                "No se pudo abrir el registro por contingencia:\n%s" % e,
                parent=self)

    def _dni_seleccionado(self):
        etiqueta = self.cmb_chofer.get().strip() if hasattr(self, "cmb_chofer") else ""
        for texto, dni in getattr(self, "_choferes", []):
            if texto == etiqueta:
                return dni
        return ""

    def _recargar_combo_choferes(self, conn):
        try:
            with conn.cursor() as cur:
                cur.execute(
                    "SELECT DISTINCT BTRIM(m.dni) AS dni, "
                    "       COALESCE(NULLIF(BTRIM(m.chofer_nombre), ''), c.nombres, BTRIM(m.dni)) AS nombre "
                    "FROM asistencia_marcaciones m "
                    "LEFT JOIN choferes c ON BTRIM(c.dni) = BTRIM(m.dni) "
                    "ORDER BY nombre"
                )
                filas = cur.fetchall()
        except Exception:
            filas = []
        actual = self.cmb_chofer.get() if hasattr(self, "cmb_chofer") else "Todos los choferes"
        self._choferes = [("Todos los choferes", "")]
        for r in filas:
            dni = str(r[0] or "").strip()
            nombre = str(r[1] or "").strip()
            if dni:
                self._choferes.append(("%s · %s" % (nombre, dni), dni))
        valores = [x[0] for x in self._choferes]
        try:
            self.cmb_chofer.configure(values=valores)
            if actual not in valores:
                self.cmb_chofer.set("Todos los choferes")
        except Exception:
            pass

    def recargar(self):
        desde = _fecha_desde_texto(self.ent_desde.get())
        hasta = _fecha_desde_texto(self.ent_hasta.get())
        if desde is None or hasta is None:
            messagebox.showwarning("Fecha inválida", "Escriba las fechas como dd/mm/aaaa.\nEjemplo: 28/12/2026.",
                                   parent=self)
            return
        if desde > hasta:
            messagebox.showwarning("Fechas", "La fecha «Desde» no puede ser mayor que «Hasta».", parent=self)
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showerror("Sin conexión", "No se pudo conectar con Supabase.", parent=self)
            return
        try:
            self._recargar_combo_choferes(conn)
            dni = self._dni_seleccionado()
            resumenes = core.listar_resumenes(conn, desde, hasta, dni)
        except Exception as e:
            messagebox.showerror("Asistencia GPS", "No se pudieron leer las marcaciones:\n%s" % e, parent=self)
            return
        finally:
            liberar_conexion(conn)

        self._resumenes = resumenes
        for iid in self.tabla.get_children():
            self.tabla.delete(iid)
        self._mapa_iid = {}
        total_marcas = 0
        total_min = 0
        choferes = set()
        for idx, r in enumerate(resumenes):
            total_marcas += int(r.get("total_marcas") or 0)
            total_min += int(r.get("minutos") or 0)
            choferes.add(r.get("dni") or "")
            primera = r.get("primera") or {}
            lugar = primera.get("ubicacion_nombre") or "—"
            if len(r.get("ubicaciones") or []) > 1:
                lugar = "%s (+%d)" % (lugar, len(r["ubicaciones"]) - 1)
            dist = primera.get("distancia_metros")
            dist_txt = ("%.0f m" % float(dist)) if dist is not None else "—"
            sim = r.get("similitud_min")
            if sim is None:
                facial_txt = "—"
            else:
                facial_txt = "✓ %.0f%%" % (float(sim) * 100.0)
            placa_txt = r.get("placa") or ("⚠ Pendiente" if r.get("placa_pendiente") else "—")
            actividad_txt = r.get("actividad") or ("⚠ Pendiente" if r.get("actividad_pendiente") else "—")
            iid = self.tabla.insert("", "end", values=(
                r.get("fecha_texto") or "", r.get("nombre") or "—", r.get("dni") or "",
                placa_txt, actividad_txt,
                r.get("llegada") or "—", r.get("salida") or "—",
                r.get("duracion_texto") or "—", r.get("total_marcas") or 0,
                lugar, dist_txt, facial_txt,
            ))
            self._mapa_iid[iid] = idx
        self.lbl_kpi_dias.configure(text=str(len(resumenes)))
        self.lbl_kpi_marcas.configure(text=str(total_marcas))
        self.lbl_kpi_choferes.configure(text=str(len(choferes)))
        self.lbl_kpi_horas.configure(text="%.2f h" % (total_min / 60.0))
        if resumenes:
            self.lbl_estado.configure(
                text="Mostrando %d día(s) de %s a %s · %s" % (
                    len(resumenes), _texto_fecha(desde), _texto_fecha(hasta),
                    self.cmb_chofer.get()))
        else:
            self.lbl_estado.configure(text="No hay marcas en el período seleccionado.")

    # ------------------------------------------------------------------
    # Detalle con selfies
    # ------------------------------------------------------------------
    def _ver_detalle(self, evento=None):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Asistencia GPS", "Seleccione una fila de la tabla (o haga doble clic sobre ella).",
                                parent=self)
            return
        idx = self._mapa_iid.get(sel[0])
        if idx is None or idx >= len(self._resumenes):
            return
        resumen = self._resumenes[idx]
        self._abrir_detalle(resumen)

    def _abrir_detalle(self, resumen):
        v = ctk.CTkToplevel(self.winfo_toplevel())
        v.title("Detalle de marcaciones · %s · %s" % (resumen.get("fecha_texto"), resumen.get("nombre")))
        v.geometry("940x700")
        try:
            v.transient(self.winfo_toplevel())
            v.grab_set()
            v.after(80, lambda: v.focus_force())
        except Exception:
            pass

        cab = ctk.CTkFrame(v, fg_color="#1f538d", corner_radius=0)
        cab.pack(fill="x")
        ctk.CTkLabel(cab, text="🧾 %s" % (resumen.get("nombre") or "Chofer"),
                     font=("Arial", 17, "bold"), text_color="white").pack(anchor="w", padx=15, pady=(10, 0))
        ctk.CTkLabel(cab, text="DNI %s   ·   %s" % (resumen.get("dni") or "—", resumen.get("fecha_texto") or ""),
                     font=("Arial", 11), text_color="#d6eaf8").pack(anchor="w", padx=15, pady=(0, 10))
        ctk.CTkButton(cab, text="✖ Cerrar", width=85, height=28,
                      fg_color="#c0392b", hover_color="#922b21", command=v.destroy).pack(side="right", padx=10)

        f_res = ctk.CTkFrame(v, fg_color="transparent")
        f_res.pack(fill="x", padx=12, pady=8)
        datos = [
            ("Llegada (1.ª marca)", resumen.get("llegada") or "—"),
            ("Salida (última marca)", resumen.get("salida") or "—"),
            ("Duración", resumen.get("duracion_texto") or "—"),
            ("N.º de marcas", str(resumen.get("total_marcas") or 0)),
            ("Placa de la unidad", resumen.get("placa") or ("⚠ Pendiente" if resumen.get("placa_pendiente") else "—")),
            ("Actividad", resumen.get("actividad") or ("⚠ Pendiente" if resumen.get("actividad_pendiente") else "—")),
        ]
        for titulo, valor in datos:
            f = ctk.CTkFrame(f_res, corner_radius=8, fg_color="#eef3f8", border_width=1, border_color="#d5dfe9")
            f.pack(side="left", fill="x", expand=True, padx=4)
            ctk.CTkLabel(f, text=titulo, font=("Arial", 9, "bold"), text_color="#5d6d7e").pack(anchor="w", padx=10, pady=(6, 0))
            ctk.CTkLabel(f, text=valor, font=("Arial", 17, "bold"), text_color="#1f538d").pack(anchor="w", padx=10, pady=(0, 6))

        scroll = ctk.CTkScrollableFrame(v, fg_color="transparent")
        scroll.pack(fill="both", expand=True, padx=12, pady=(0, 10))
        marcas = resumen.get("marcas") or []
        imagenes_ventana = []
        for pos, m in enumerate(marcas, start=1):
            f = ctk.CTkFrame(scroll, corner_radius=8, fg_color="#ffffff", border_width=1, border_color="#d5dfe9")
            f.pack(fill="x", padx=4, pady=5)
            info = ctk.CTkFrame(f, fg_color="transparent")
            info.pack(side="left", fill="both", expand=True, padx=12, pady=8)
            etiqueta = "Llegada" if pos == 1 else ("Salida" if pos == len(marcas) and len(marcas) >= 2 else "Marca intermedia")
            placa_m = m.get("placa") or resumen.get("placa") or ("Pendiente" if resumen.get("placa_pendiente") else "—")
            actividad_m = m.get("actividad") or resumen.get("actividad") or ("Pendiente" if resumen.get("actividad_pendiente") else "—")
            ctk.CTkLabel(info, text="#%d  ·  %s  ·  %s  ·  Placa %s  ·  Actividad %s" % (pos, core.hora_texto(m.get("fecha_hora")) or "—", etiqueta, placa_m, actividad_m),
                         font=("Arial", 13, "bold"), text_color="#1f538d", anchor="w").pack(anchor="w")
            es_manual = core.es_marca_contingencia(m)
            if es_manual:
                ctk.CTkLabel(info, text="🛠️ Registro manual por contingencia (Flota)",
                             font=("Arial", 10, "bold"), text_color="#b9770e",
                             anchor="w").pack(anchor="w", pady=(2, 0))
            ctk.CTkLabel(info, text="📍 %s" % (m.get("ubicacion_nombre") or "—"),
                         font=("Arial", 11, "bold"), anchor="w").pack(anchor="w", pady=(3, 0))
            dist = m.get("distancia_metros")
            radio = m.get("radio_metros")
            prec = m.get("precision_gps")
            linea = "Distancia: %s   ·   Radio: %s   ·   Precisión GPS: %s" % (
                ("%.0f m" % float(dist)) if dist is not None else "—",
                ("%.0f m" % float(radio)) if radio is not None else "—",
                ("± %.0f m" % float(prec)) if prec is not None else "—")
            ctk.CTkLabel(info, text=linea, font=("Arial", 10), text_color="#5d6d7e", anchor="w").pack(anchor="w")
            lat_m = m.get("latitud")
            lon_m = m.get("longitud")
            if lat_m is None or lon_m is None:
                ctk.CTkLabel(info, text="GPS: sin registro (marca manual)",
                             font=("Arial", 10), text_color="#7f8c8d", anchor="w").pack(anchor="w")
            else:
                ctk.CTkLabel(info, text="Coordenadas: %.7f, %.7f" % (float(lat_m), float(lon_m)),
                             font=("Arial", 10), text_color="#5d6d7e", anchor="w").pack(anchor="w")
            sim = m.get("similitud_facial")
            texto_facial = ("No verificado (registro manual)" if es_manual else
                            (("✓ %.1f%%" % (float(sim) * 100.0)) if sim is not None else "—"))
            ctk.CTkLabel(info, text="Reconocimiento facial: %s" % texto_facial,
                         font=("Arial", 10, "bold"), text_color="#1e8449", anchor="w").pack(anchor="w", pady=(2, 0))

            tablero_b64 = (m.get("foto_tablero_base64") or "").strip()
            if tablero_b64:
                try:
                    crudo_tablero = base64.b64decode(tablero_b64)
                    ctk.CTkButton(info, text="🖼️ Ver foto del tablero", width=190, height=26,
                                  font=("Arial", 10, "bold"), fg_color="#5d6d7e", hover_color="#34495e",
                                  command=lambda data=crudo_tablero, titulo="Tablero · %s · %s" % (
                                      resumen.get("nombre"), core.hora_texto(m.get("fecha_hora"))): self._ampliar_selfie(data, v, titulo)
                                  ).pack(anchor="w", pady=(4, 0))
                except Exception:
                    ctk.CTkLabel(info, text="Foto del tablero no disponible", font=("Arial", 9),
                                 text_color="#c0392b", anchor="w").pack(anchor="w", pady=(4, 0))
            else:
                ctk.CTkLabel(info, text="Sin foto del tablero", font=("Arial", 9),
                             text_color="#c0392b", anchor="w").pack(anchor="w", pady=(4, 0))

            selfie_b64 = m.get("selfie_base64") or ""
            if selfie_b64:
                try:
                    crudo = base64.b64decode(selfie_b64)
                    from PIL import Image, ImageOps
                    im = ImageOps.exif_transpose(Image.open(io.BytesIO(crudo))).convert("RGB")
                    miniatura = im.copy()
                    miniatura.thumbnail((135, 135))
                    foto = ctk.CTkImage(light_image=miniatura, dark_image=miniatura, size=miniatura.size)
                    imagenes_ventana.append(foto)
                    lbl_foto = ctk.CTkLabel(f, text="", image=foto, width=145)
                    lbl_foto.pack(side="right", padx=(4, 10), pady=6)
                    ctk.CTkButton(f, text="🔎", width=30, height=24,
                                  command=lambda data=crudo, titulo="Selfie · %s · %s" % (
                                      resumen.get("nombre"), core.hora_texto(m.get("fecha_hora"))): self._ampliar_selfie(data, v, titulo)
                                  ).pack(side="right", padx=2)
                except Exception:
                    ctk.CTkLabel(f, text="Selfie no disponible", font=("Arial", 9), text_color="#c0392b").pack(side="right", padx=10)
            else:
                ctk.CTkLabel(f, text="Sin selfie", font=("Arial", 9), text_color="#c0392b").pack(side="right", padx=10)

        v._imagenes_selfie = imagenes_ventana
        try:
            v.protocol("WM_DELETE_WINDOW", v.destroy)
        except Exception:
            pass

    def _ampliar_selfie(self, crudo, padre, titulo):
        try:
            from PIL import Image, ImageOps
            im = ImageOps.exif_transpose(Image.open(io.BytesIO(crudo))).convert("RGB")
        except Exception as e:
            messagebox.showerror("Selfie", "No se pudo abrir la selfie:\n%s" % e, parent=padre)
            return
        v = ctk.CTkToplevel(padre)
        v.title(titulo)
        try:
            v.transient(padre)
            v.grab_set()
        except Exception:
            pass
        ancho_max, alto_max = 720, 720
        escala = min(1.0, ancho_max / float(im.width), alto_max / float(im.height))
        tam = (max(120, int(im.width * escala)), max(120, int(im.height * escala)))
        vista = im.resize(tam)
        foto = ctk.CTkImage(light_image=vista, dark_image=vista, size=tam)
        ctk.CTkLabel(v, text="", image=foto).pack(padx=10, pady=10)
        ctk.CTkButton(v, text="Cerrar", command=v.destroy).pack(pady=(0, 10))
        v._foto_grande = foto

    # ------------------------------------------------------------------
    # Exportación
    # ------------------------------------------------------------------
    def exportar_excel(self):
        if not self._resumenes:
            messagebox.showinfo("Exportar", "No hay datos en el período seleccionado.", parent=self)
            return
        try:
            from openpyxl import Workbook
            from openpyxl.styles import Font, PatternFill, Alignment
            from openpyxl.utils import get_column_letter
        except Exception:
            messagebox.showerror("Exportar", "Falta la librería openpyxl.\nInstálela con: pip install openpyxl", parent=self)
            return

        desde = _fecha_desde_texto(self.ent_desde.get())
        hasta = _fecha_desde_texto(self.ent_hasta.get())
        ruta = guardar_archivo_dialogo(
            titulo="Exportar Asistencia GPS",
            defaultextension=".xlsx",
            initialfile="Asistencia_GPS_%s_%s.xlsx" % (desde.strftime("%Y%m%d"), hasta.strftime("%Y%m%d")),
            tipos=[("Excel", "*.xlsx")],
        )
        if not ruta:
            return
        try:
            wb = Workbook()
            ws = wb.active
            ws.title = "Resumen diario"
            cabeceras = ["Fecha", "DNI", "Chofer", "Placa", "Actividad", "Llegada", "Salida", "Duración",
                         "Minutos", "N° marcas", "Ubicaciones", "Distancia 1.ª marca (m)",
                         "Similitud mínima", "Similitud máxima"]
            ws.append(cabeceras)
            for r in self._resumenes:
                primera = r.get("primera") or {}
                ws.append([
                    r.get("fecha_texto") or "", r.get("dni") or "", r.get("nombre") or "",
                    r.get("placa") or ("Pendiente de placa" if r.get("placa_pendiente") else "—"),
                    r.get("actividad") or ("Pendiente de actividad" if r.get("actividad_pendiente") else "—"),
                    r.get("llegada") or "", r.get("salida") or "",
                    r.get("duracion_texto") or "", r.get("minutos"),
                    r.get("total_marcas") or 0,
                    " / ".join(r.get("ubicaciones") or []),
                    primera.get("distancia_metros"),
                    (round(float(r["similitud_min"]), 4) if r.get("similitud_min") is not None else None),
                    (round(float(r["similitud_max"]), 4) if r.get("similitud_max") is not None else None),
                ])

            ws2 = wb.create_sheet("Todas las marcas")
            cab2 = ["Fecha", "Hora", "DNI", "Chofer", "Placa", "Actividad", "N° del día", "Ubicación",
                    "Latitud", "Longitud", "Distancia (m)", "Radio (m)",
                    "Precisión GPS (m)", "Similitud facial", "Verificado", "ID"]
            ws2.append(cab2)
            for r in self._resumenes:
                marcas = r.get("marcas") or []
                for pos, m in enumerate(marcas, start=1):
                    ws2.append([
                        r.get("fecha_texto") or "", core.hora_texto(m.get("fecha_hora")) or "",
                        r.get("dni") or "", r.get("nombre") or "",
                        m.get("placa") or r.get("placa") or ("Pendiente de placa" if r.get("placa_pendiente") else "—"),
                        m.get("actividad") or r.get("actividad") or ("Pendiente de actividad" if r.get("actividad_pendiente") else "—"),
                        pos,
                        m.get("ubicacion_nombre") or "", m.get("latitud"), m.get("longitud"),
                        m.get("distancia_metros"), m.get("radio_metros"),
                        m.get("precision_gps"),
                        (round(float(m["similitud_facial"]), 4) if m.get("similitud_facial") is not None else None),
                        ("Sí" if m.get("verificado_facial") else "No"), m.get("id"),
                    ])

            for hoja, ancho in ((ws, (12, 13, 34, 15, 13, 11, 11, 15, 9, 10, 34, 20, 17, 17)),
                                (ws2, (12, 11, 13, 34, 15, 13, 11, 28, 14, 14, 13, 10, 16, 15, 12, 9))):
                for c in hoja[1]:
                    c.font = Font(bold=True, color="FFFFFF")
                    c.fill = PatternFill("solid", fgColor="1F538D")
                    c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                hoja.freeze_panes = "A2"
                hoja.auto_filter.ref = hoja.dimensions
                for i, w in enumerate(ancho, start=1):
                    hoja.column_dimensions[get_column_letter(i)].width = w
                for fila in hoja.iter_rows(min_row=2):
                    for celda in fila:
                        if isinstance(celda.value, float):
                            celda.number_format = "0.00"
            # La similitud se guarda como fracción 0..1 y en Excel se muestra como %.
            for hoja, cols in ((ws, (13, 14)), (ws2, (14,))):
                for col in cols:
                    for fila in range(2, hoja.max_row + 1):
                        celda = hoja.cell(row=fila, column=col)
                        if isinstance(celda.value, (int, float)):
                            celda.number_format = "0.0%"
            wb.save(ruta)
            messagebox.showinfo("Exportar", "Reporte guardado en:\n%s" % ruta, parent=self)
        except Exception as e:
            messagebox.showerror("Exportar", "No se pudo guardar el Excel:\n%s" % e, parent=self)
