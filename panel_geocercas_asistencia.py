# -*- coding: utf-8 -*-
"""Panel de geocercas y fotos para la app «Asistencia GPS».

Se inserta dentro de Configuración General del programa de Flota. Administra:
  * las ubicaciones permitidas (tabla configuracion_geocerca de Supabase);
  * la sincronización de la «Foto Carnet» de Control de Choferes hacia la
    tabla asistencia_biometria de Supabase, que usa la app para reconocimiento.
"""
from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

import customtkinter as ctk

from conexion import conectar_db, liberar_conexion
from tareas_seguras import ejecutar_en_hilo
import asistencia_gps_core as core


def _a_numero(texto, nombre):
    try:
        return float(str(texto).strip().replace(",", "."))
    except Exception:
        raise ValueError("El campo «%s» debe ser un número. Ejemplo: -12.046374" % nombre)


class PanelGeocercasAsistencia(ctk.CTkFrame):
    def __init__(self, padre, ventana=None):
        super().__init__(padre, corner_radius=10, fg_color="#fdf2e9",
                         border_width=1, border_color="#fadbd8")
        # Todos los diálogos y mensajes de este panel usan self.window.
        self.window = ventana or self.winfo_toplevel()
        self.ventana = self.window
        self._datos = []
        self._iids = {}
        self._sincronizando = False
        self._construir()
        self.after(120, self.cargar)

    # ------------------------------------------------------------------
    def _construir(self):
        cab = ctk.CTkFrame(self, fg_color="transparent")
        cab.pack(fill="x", padx=15, pady=(10, 2))
        ctk.CTkLabel(cab, text="📍 Geocercas de la App «Asistencia GPS»",
                     font=("Arial", 14, "bold"), text_color="#d35400").pack(side="left")
        ctk.CTkLabel(cab, text="  (se guardan en Supabase)",
                     font=("Arial", 9, "italic"), text_color="#7f8c8d").pack(side="left", padx=4)

        ctk.CTkLabel(
            self,
            text=("El chofer solo podrá marcar llegada/salida si su GPS está dentro del radio de una de estas "
                  "ubicaciones. Agregue «una o varias». Radio recomendado: 30 metros.\n"
                  "Para obtener latitud/longitud: abra Google Maps, mantenga presionado el punto exacto y copie "
                  "las coordenadas."),
            font=("Arial", 10), justify="left", anchor="w", wraplength=880,
        ).pack(fill="x", padx=15, pady=(0, 6))

        f_tabla = ctk.CTkFrame(self, fg_color="#ffffff", corner_radius=6)
        f_tabla.pack(fill="x", padx=15, pady=(0, 6))
        cols = ("nombre", "latitud", "longitud", "radio", "estado")
        self.tabla = ttk.Treeview(f_tabla, columns=cols, show="headings", height=5,
                                  selectmode="browse")
        titulos = {"nombre": "Nombre / lugar", "latitud": "Latitud", "longitud": "Longitud",
                   "radio": "Radio (m)", "estado": "Estado"}
        anchos = {"nombre": 250, "latitud": 130, "longitud": 130, "radio": 85, "estado": 90}
        for c in cols:
            self.tabla.heading(c, text=titulos[c])
            self.tabla.column(c, width=anchos[c], anchor="w" if c == "nombre" else "center",
                              stretch=(c == "nombre"))
        sb = ttk.Scrollbar(f_tabla, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=sb.set)
        self.tabla.pack(side="left", fill="x", expand=True, padx=6, pady=6)
        sb.pack(side="right", fill="y", pady=6)
        self.tabla.bind("<Double-1>", lambda _e: self.editar())

        f_btns = ctk.CTkFrame(self, fg_color="transparent")
        f_btns.pack(fill="x", padx=15, pady=(0, 4))
        ctk.CTkButton(f_btns, text="➕ Agregar ubicación", width=155, height=30,
                      font=("Arial", 11, "bold"), fg_color="#1f538d", hover_color="#163b65",
                      command=self.agregar).pack(side="left", padx=(0, 5))
        ctk.CTkButton(f_btns, text="✏️ Editar", width=90, height=30,
                      font=("Arial", 11, "bold"), fg_color="#34495e", hover_color="#2c3e50",
                      command=self.editar).pack(side="left", padx=3)
        ctk.CTkButton(f_btns, text="🔁 Activar / Desactivar", width=165, height=30,
                      font=("Arial", 10, "bold"), fg_color="#b9770e", hover_color="#935f0b",
                      command=self.alternar_estado).pack(side="left", padx=3)
        ctk.CTkButton(f_btns, text="🗑️ Eliminar", width=92, height=30,
                      font=("Arial", 10, "bold"), fg_color="#c0392b", hover_color="#922b21",
                      command=self.eliminar).pack(side="left", padx=3)
        ctk.CTkButton(f_btns, text="🔄 Recargar", width=100, height=30,
                      font=("Arial", 10, "bold"), fg_color="#5d6d7e", hover_color="#465563",
                      command=self.cargar).pack(side="right", padx=2)
        ctk.CTkButton(f_btns, text="📸 Sincronizar fotos de choferes (Foto Carnet)",
                      width=330, height=30, font=("Arial", 10, "bold"),
                      fg_color="#27ae60", hover_color="#1e8449",
                      command=self.sincronizar_fotos).pack(side="right", padx=(0, 8))

        f_cel = ctk.CTkFrame(self, fg_color="transparent")
        f_cel.pack(fill="x", padx=15, pady=(0, 4))
        ctk.CTkButton(f_cel, text="📱 Celulares de unidades (fijo / personal del chofer)",
                      width=390, height=30, font=("Arial", 10, "bold"),
                      fg_color="#1f538d", hover_color="#163b65",
                      command=self.abrir_celulares).pack(side="left")
        ctk.CTkLabel(
            f_cel,
            text="  Configure aquí las unidades Habansé (celular personal) y libere los celulares vinculados.",
            font=("Arial", 9), text_color="#7f8c8d", justify="left", anchor="w",
            wraplength=650,
        ).pack(side="left", padx=(6, 0))

        self.lbl_estado = ctk.CTkLabel(self, text="", font=("Arial", 10), text_color="#5d6d7e",
                                       anchor="w", justify="left", wraplength=920)
        self.lbl_estado.pack(fill="x", padx=15, pady=(0, 10))

    # ------------------------------------------------------------------
    def _conn_o_aviso(self):
        conn = conectar_db(silencioso=True)
        if not conn:
            messagebox.showerror("Sin conexión", "No se pudo conectar con Supabase.", parent=self.window)
        return conn

    def cargar(self):
        for iid in self.tabla.get_children():
            self.tabla.delete(iid)
        self._iids = {}
        self._datos = []
        conn = self._conn_o_aviso()
        if not conn:
            return
        try:
            # Solo lectura/escritura de datos: el esquema lo crea y mantiene la
            # API de Render. El rol de escritorio (flota_app) no es dueño de las
            # tablas nuevas y no debe intentar CREATE/ALTER/INDEX aquí.
            self._datos = core.listar_ubicaciones(conn, solo_activas=False)
        except Exception as e:
            self.lbl_estado.configure(text="No se pudieron leer las ubicaciones: %s" % e)
            return
        finally:
            liberar_conexion(conn)
        for u in self._datos:
            iid = self.tabla.insert("", "end", values=(
                u["nombre"], "%.7f" % u["latitud"], "%.7f" % u["longitud"],
                "%.1f" % u["radio_metros"], "Activa" if u["activo"] else "Inactiva",
            ))
            self._iids[iid] = u["id"]
        activas = sum(1 for u in self._datos if u["activo"])
        if self._datos:
            self.lbl_estado.configure(
                text="%d ubicación(es) configurada(s) · %d activa(s). La app solo usa las activas." % (
                    len(self._datos), activas))
        else:
            self.lbl_estado.configure(
                text="No hay ubicaciones. Agregue al menos una para que los choferes puedan marcar.")

    def _seleccion(self):
        sel = self.tabla.selection()
        if not sel:
            messagebox.showinfo("Geocercas", "Seleccione una ubicación de la tabla.", parent=self.window)
            return None
        uid = self._iids.get(sel[0])
        for u in self._datos:
            if u["id"] == uid:
                return u
        return None

    # ------------------------------------------------------------------
    def agregar(self):
        self._abrir_formulario(None)

    def editar(self):
        datos = self._seleccion()
        if datos:
            self._abrir_formulario(datos)

    def _abrir_formulario(self, datos=None):
        v = ctk.CTkToplevel(self.window)
        v.title("Editar ubicación" if datos else "Agregar ubicación")
        v.geometry("470x390")
        try:
            v.transient(self.window)
            v.grab_set()
            v.after(80, v.focus_force)
        except Exception:
            pass
        ctk.CTkLabel(v, text="📍 Ubicación permitida para marcar",
                     font=("Arial", 15, "bold"), text_color="#1f538d").pack(pady=(16, 8))
        ctk.CTkLabel(v, text="El chofer debe estar a 30 m a la redonda (o el radio que indique).",
                     font=("Arial", 10), text_color="#5d6d7e").pack(pady=(0, 8))

        f = ctk.CTkFrame(v, fg_color="transparent")
        f.pack(fill="x", padx=25, pady=4)
        ctk.CTkLabel(f, text="Nombre del lugar:", font=("Arial", 11, "bold")).pack(anchor="w")
        ent_nombre = ctk.CTkEntry(f, placeholder_text="Ej: Local principal")
        ent_nombre.pack(fill="x", pady=(2, 8))
        fila = ctk.CTkFrame(f, fg_color="transparent")
        fila.pack(fill="x", pady=(0, 8))
        col1 = ctk.CTkFrame(fila, fg_color="transparent"); col1.pack(side="left", fill="x", expand=True, padx=(0, 5))
        ctk.CTkLabel(col1, text="Latitud:", font=("Arial", 11, "bold")).pack(anchor="w")
        ent_lat = ctk.CTkEntry(col1, placeholder_text="-12.046374")
        ent_lat.pack(fill="x", pady=(2, 0))
        col2 = ctk.CTkFrame(fila, fg_color="transparent"); col2.pack(side="left", fill="x", expand=True, padx=(5, 0))
        ctk.CTkLabel(col2, text="Longitud:", font=("Arial", 11, "bold")).pack(anchor="w")
        ent_lon = ctk.CTkEntry(col2, placeholder_text="-77.042793")
        ent_lon.pack(fill="x", pady=(2, 0))
        ctk.CTkLabel(f, text="Radio en metros (30 = recomendado):", font=("Arial", 11, "bold")).pack(anchor="w")
        ent_radio = ctk.CTkEntry(f, width=120)
        ent_radio.pack(anchor="w", pady=(2, 8))
        var_activo = tk.BooleanVar(value=True)
        ctk.CTkCheckBox(f, text="Ubicación activa (los choferes pueden marcar aquí)",
                        variable=var_activo).pack(anchor="w")

        ent_nombre.insert(0, (datos or {}).get("nombre") or "")
        ent_lat.insert(0, ("%.7f" % datos["latitud"]) if datos else "")
        ent_lon.insert(0, ("%.7f" % datos["longitud"]) if datos else "")
        ent_radio.insert(0, ("%.1f" % datos["radio_metros"]) if datos else "30")
        if datos:
            var_activo.set(bool(datos.get("activo")))

        def guardar():
            nombre = ent_nombre.get().strip()
            if not nombre:
                messagebox.showwarning("Falta el nombre", "Escriba un nombre para la ubicación.", parent=v)
                return
            try:
                lat = _a_numero(ent_lat.get(), "Latitud")
                lon = _a_numero(ent_lon.get(), "Longitud")
                radio = _a_numero(ent_radio.get(), "Radio")
            except ValueError as e:
                messagebox.showwarning("Dato inválido", str(e), parent=v)
                return
            if not (-90.0 <= lat <= 90.0) or not (-180.0 <= lon <= 180.0):
                messagebox.showwarning("Coordenadas inválidas",
                                       "La latitud debe estar entre -90 y 90 y la longitud entre -180 y 180.",
                                       parent=v)
                return
            if not (5.0 <= radio <= 500.0):
                messagebox.showwarning("Radio inválido", "El radio debe estar entre 5 y 500 metros.", parent=v)
                return
            estado = "Activo" if var_activo.get() else "Inactivo"
            conn = conectar_db(silencioso=True)
            if not conn:
                messagebox.showerror("Sin conexión", "No se pudo conectar con Supabase.", parent=v)
                return
            try:
                with conn.cursor() as cur:
                    if datos:
                        cur.execute(
                            "UPDATE configuracion_geocerca SET nombre=%s, latitud=%s, longitud=%s, "
                            "radio=%s, estado=%s, actualizado_en=now() WHERE id=%s",
                            (nombre, lat, lon, radio, estado, datos["id"]),
                        )
                    else:
                        cur.execute(
                            "INSERT INTO configuracion_geocerca (nombre, latitud, longitud, radio, estado, "
                            "actualizado_en) VALUES (%s, %s, %s, %s, %s, now())",
                            (nombre, lat, lon, radio, estado),
                        )
                conn.commit()
            except Exception as e:
                try:
                    conn.rollback()
                except Exception:
                    pass
                messagebox.showerror("Geocercas", "No se pudo guardar:\n%s" % e, parent=v)
                return
            finally:
                liberar_conexion(conn)
            v.destroy()
            self.cargar()

        f_btns = ctk.CTkFrame(v, fg_color="transparent")
        f_btns.pack(fill="x", padx=25, pady=(12, 12))
        ctk.CTkButton(f_btns, text="💾 Guardar", command=guardar, fg_color="#27ae60",
                      hover_color="#1e8449", font=("Arial", 11, "bold")).pack(side="left", expand=True,
                                                                                fill="x", padx=(0, 5))
        ctk.CTkButton(f_btns, text="Cancelar", command=v.destroy, fg_color="#7f8c8d",
                      hover_color="#606b6b").pack(side="left", expand=True, fill="x", padx=(5, 0))

    def alternar_estado(self):
        datos = self._seleccion()
        if not datos:
            return
        nuevo = "Inactivo" if datos["activo"] else "Activo"
        if nuevo == "Inactivo" and datos["activo"]:
            if not messagebox.askyesno("Desactivar ubicación",
                                       "Si la desactiva, los choferes ya no podrán marcar en «%s».\n\n¿Continuar?"
                                       % datos["nombre"], parent=self.window):
                return
        conn = self._conn_o_aviso()
        if not conn:
            return
        try:
            with conn.cursor() as cur:
                cur.execute("UPDATE configuracion_geocerca SET estado=%s, actualizado_en=now() WHERE id=%s",
                            (nuevo, datos["id"]))
            conn.commit()
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Geocercas", "No se pudo cambiar el estado:\n%s" % e, parent=self.window)
        finally:
            liberar_conexion(conn)
        self.cargar()

    def eliminar(self):
        datos = self._seleccion()
        if not datos:
            return
        if not messagebox.askyesno("Eliminar ubicación",
                                   "¿Eliminar «%s»?\n\nLas marcas ya registradas se conservan." % datos["nombre"],
                                   parent=self.window):
            return
        conn = self._conn_o_aviso()
        if not conn:
            return
        try:
            with conn.cursor() as cur:
                cur.execute("DELETE FROM configuracion_geocerca WHERE id=%s", (datos["id"],))
            conn.commit()
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Geocercas", "No se pudo eliminar:\n%s" % e, parent=self.window)
        finally:
            liberar_conexion(conn)
        self.cargar()

    # ------------------------------------------------------------------
    def abrir_celulares(self):
        try:
            from panel_celulares_asistencia import abrir_ventana_celulares
            self._ventana_celulares = abrir_ventana_celulares(self.window)
        except Exception as e:
            messagebox.showerror(
                "Celulares",
                "No se pudo abrir la ventana de celulares:\n%s" % e,
                parent=self.window,
            )

    def sincronizar_fotos(self):
        if self._sincronizando:
            return
        self._sincronizando = True
        self.lbl_estado.configure(
            text="⏳ Sincronizando las fotos «Foto Carnet» de los choferes activos con Supabase...")
        self.update_idletasks()

        def tarea(estado):
            estado["resultado"] = core.sincronizar_fotos()

        def terminar(estado):
            self._sincronizando = False
            if estado.get("error"):
                self.lbl_estado.configure(text="❌ Error sincronizando: %s" % estado["error"])
                return
            r = estado.get("resultado") or {}
            if not r.get("ok") and r.get("error"):
                self.lbl_estado.configure(text="❌ %s" % r["error"])
                return
            sin_foto = r.get("sin_foto") or []
            errores = r.get("errores") or []
            texto = ("✅ Fotos sincronizadas: %d actualizada(s), %d sin cambios. "
                     "Sin foto: %d. Errores: %d." % (
                         r.get("actualizadas", 0), r.get("sin_cambios", 0),
                         len(sin_foto), len(errores)))
            self.lbl_estado.configure(text=texto + "  La app usará las fotos nuevas en la próxima verificación.")
            detalle = []
            if sin_foto:
                detalle.append("Choferes sin Foto Carnet (no podrán marcar):\n  " +
                               "\n  ".join("%s (%s)" % (x.get("nombre") or "—", x.get("dni") or "—")
                                         for x in sin_foto))
            if errores:
                detalle.append("\nErrores:\n  " + "\n  ".join(
                    "%s: %s" % (x.get("nombre") or x.get("dni") or "—", x.get("error") or "—")
                    for x in errores[:8]))
            if detalle:
                messagebox.showwarning("Sincronización de fotos", texto + "\n\n" + "\n".join(detalle),
                                       parent=self.window)
            else:
                messagebox.showinfo("Sincronización de fotos", texto, parent=self.window)

        ejecutar_en_hilo(self, tarea, al_terminar=terminar)
