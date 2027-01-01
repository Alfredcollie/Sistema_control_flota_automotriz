# -*- coding: utf-8 -*-
"""Ventana de configuración de celulares para la app «Asistencia GPS».

Permite indicar, por unidad, si usa un celular fijo de la unidad o el celular
personal del chofer (por ejemplo, las unidades Habansé), ver el dispositivo que
quedó vinculado y liberar el vínculo cuando se cambia de celular.
"""
from __future__ import annotations

import tkinter as tk
from tkinter import messagebox, ttk

import customtkinter as ctk

from conexion import conectar_db, liberar_conexion


def abrir_ventana_celulares(padre):
    return VentanaCelulares(padre)


class VentanaCelulares:
    def __init__(self, padre):
        self.padre = padre
        self.ventana = ctk.CTkToplevel(padre)
        self.ventana.title("Celulares de las unidades · Asistencia GPS")
        self.ventana.geometry("1120x700")
        try:
            self.ventana.transient(padre)
            self.ventana.grab_set()
            self.ventana.after(80, self.ventana.focus_force)
        except Exception:
            pass
        self._unidades = {}
        self._choferes = {}
        self._construir()
        self.cargar()
        try:
            self.ventana.protocol("WM_DELETE_WINDOW", self.ventana.destroy)
        except Exception:
            pass

    # ------------------------------------------------------------------
    def _construir(self):
        ctk.CTkLabel(self.ventana, text="📱 Celulares de las unidades · Asistencia GPS",
                     font=("Arial", 18, "bold"), text_color="#1f538d").pack(anchor="w", padx=18, pady=(14, 4))
        ctk.CTkLabel(
            self.ventana, justify="left", anchor="w", wraplength=1060, font=("Arial", 11),
            text=(
                "• Unidad con celular fijo: la app vincula el primer celular que ingrese con rostro verificado a esa unidad.\n"
                "• Celular personal del chofer (por ejemplo, unidades Habansé): el primer celular de cada chofer queda "
                "vinculado a su DNI.\n"
                "• En Android 10 o superior no se puede leer el IMEI; se usa el código de dispositivo que registra la app.\n"
                "• Si un chofer cambia de celular, selecciónelo abajo y pulse «Liberar celular del chofer».\n"
                "• La placa se toma de la unidad asignada en Control de Choferes; mantenga la asignación actualizada."
            ),
        ).pack(fill="x", padx=18, pady=(0, 10))

        ctk.CTkLabel(self.ventana, text="UNIDADES", font=("Arial", 12, "bold"),
                     text_color="#1b2631").pack(anchor="w", padx=18, pady=(4, 2))
        f_unid = ctk.CTkFrame(self.ventana, fg_color="#ffffff", corner_radius=8)
        f_unid.pack(fill="x", padx=18, pady=(0, 6))
        cols = ("placa", "estado", "imei", "modo", "dispositivo")
        self.tabla_unidades = ttk.Treeview(f_unid, columns=cols, show="headings", height=9,
                                           selectmode="browse")
        titulos = {
            "placa": "Placa", "estado": "Estado", "imei": "IMEI / línea / marca",
            "modo": "Modo de celular", "dispositivo": "Celular vinculado (unidad)",
        }
        anchos = {"placa": 95, "estado": 85, "imei": 360, "modo": 190, "dispositivo": 280}
        for c in cols:
            self.tabla_unidades.heading(c, text=titulos[c])
            self.tabla_unidades.column(
                c, width=anchos[c], anchor="w" if c in ("imei", "dispositivo") else "center",
                stretch=(c == "imei"),
            )
        sb = ttk.Scrollbar(f_unid, orient="vertical", command=self.tabla_unidades.yview)
        self.tabla_unidades.configure(yscrollcommand=sb.set)
        self.tabla_unidades.pack(side="left", fill="x", expand=True, padx=6, pady=6)
        sb.pack(side="right", fill="y", pady=6)
        self.tabla_unidades.bind("<Double-1>", lambda _e: self.cambiar_modo())

        f_bu = ctk.CTkFrame(self.ventana, fg_color="transparent")
        f_bu.pack(fill="x", padx=18, pady=(2, 8))
        ctk.CTkButton(f_bu, text="✏️ Cambiar modo de la unidad", width=230, height=30,
                      font=("Arial", 11, "bold"), command=self.cambiar_modo).pack(side="left", padx=(0, 5))
        ctk.CTkButton(f_bu, text="🔓 Liberar celular de la unidad", width=230, height=30,
                      font=("Arial", 11, "bold"), fg_color="#b9770e", hover_color="#935f0b",
                      command=self.liberar_unidad).pack(side="left", padx=3)
        ctk.CTkButton(f_bu, text="🔄 Actualizar", width=110, height=30, fg_color="#5d6d7e",
                      hover_color="#465563", command=self.cargar).pack(side="right", padx=2)

        ctk.CTkLabel(self.ventana, text="CHOFERES ACTIVOS", font=("Arial", 12, "bold"),
                     text_color="#1b2631").pack(anchor="w", padx=18, pady=(4, 2))
        f_ch = ctk.CTkFrame(self.ventana, fg_color="#ffffff", corner_radius=8)
        f_ch.pack(fill="both", expand=True, padx=18, pady=(0, 6))
        cols2 = ("chofer", "dni", "unidad", "dispositivo")
        self.tabla_choferes = ttk.Treeview(f_ch, columns=cols2, show="headings", height=8,
                                           selectmode="browse")
        t2 = {
            "chofer": "Chofer", "dni": "DNI", "unidad": "Unidad asignada",
            "dispositivo": "Celular personal vinculado",
        }
        a2 = {"chofer": 300, "dni": 95, "unidad": 240, "dispositivo": 330}
        for c in cols2:
            self.tabla_choferes.heading(c, text=t2[c])
            self.tabla_choferes.column(
                c, width=a2[c], anchor="w" if c in ("chofer", "unidad", "dispositivo") else "center",
                stretch=True,
            )
        sb2 = ttk.Scrollbar(f_ch, orient="vertical", command=self.tabla_choferes.yview)
        self.tabla_choferes.configure(yscrollcommand=sb2.set)
        self.tabla_choferes.pack(side="left", fill="both", expand=True, padx=6, pady=6)
        sb2.pack(side="right", fill="y", pady=6)

        f_bc = ctk.CTkFrame(self.ventana, fg_color="transparent")
        f_bc.pack(fill="x", padx=18, pady=(2, 10))
        ctk.CTkButton(f_bc, text="🔓 Liberar celular del chofer", width=230, height=30,
                      font=("Arial", 11, "bold"), fg_color="#b9770e", hover_color="#935f0b",
                      command=self.liberar_chofer).pack(side="left")
        ctk.CTkButton(f_bc, text="Cerrar", width=90, height=30, fg_color="#5d6d7e",
                      hover_color="#465563", command=self.ventana.destroy).pack(side="right")

    # ------------------------------------------------------------------
    @staticmethod
    def _texto_dispositivo(device_id, ts):
        if not device_id:
            return "Sin vincular"
        fecha = ts.strftime("%d/%m/%Y %H:%M") if ts else ""
        return "%s%s" % (device_id, (" · " + fecha) if fecha else "")

    def cargar(self):
        for t in (getattr(self, "tabla_unidades", None), getattr(self, "tabla_choferes", None)):
            if t is None:
                continue
            for iid in t.get_children():
                t.delete(iid)
        self._unidades = {}
        self._choferes = {}
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            cur = conn.cursor()
            cur.execute(
                "select placa, coalesce(estado,''), coalesce(celular_imei,''), "
                "       coalesce(celular_linea,''), coalesce(celular_marca,''), "
                "       coalesce(celular_modo,'Unidad'), coalesce(dispositivo_app_id,''), "
                "       dispositivo_registrado_en "
                "from flota_vehiculos "
                "where upper(btrim(coalesce(estado,''))) <> 'VENDIDO' order by placa"
            )
            for r in cur.fetchall():
                placa = str(r[0] or "").strip()
                imei = " / ".join(x for x in (
                    str(r[2] or "").strip(), str(r[3] or "").strip(), str(r[4] or "").strip()
                ) if x) or "—"
                es_personal = str(r[5] or "").strip().lower() == "chofer"
                modo = "Personal del chofer" if es_personal else "Fija de la unidad"
                dispositivo = "— (ver choferes)" if es_personal else self._texto_dispositivo(
                    str(r[6] or "").strip(), r[7])
                iid = self.tabla_unidades.insert("", "end", values=(
                    placa, str(r[1] or ""), imei, modo, dispositivo))
                self._unidades[iid] = {"placa": placa, "modo": "Chofer" if es_personal else "Unidad"}
            cur.execute(
                "select btrim(dni), coalesce(nombres,''), coalesce(movil_asignado,''), "
                "       coalesce(dispositivo_app_id,''), dispositivo_registrado_en "
                "from choferes where lower(btrim(coalesce(estado,'')))='activo' order by nombres"
            )
            for r in cur.fetchall():
                dni = str(r[0] or "").strip()
                iid = self.tabla_choferes.insert("", "end", values=(
                    str(r[1] or ""), dni, str(r[2] or "—"),
                    self._texto_dispositivo(str(r[3] or "").strip(), r[4])))
                self._choferes[iid] = {"dni": dni, "nombre": str(r[1] or "")}
        except Exception as e:
            messagebox.showerror("Celulares", "No se pudieron leer las unidades/choferes:\n%s" % e,
                                 parent=self.ventana)
        finally:
            liberar_conexion(conn)

    def _seleccion_unidad(self):
        sel = self.tabla_unidades.selection()
        if not sel:
            messagebox.showinfo("Celulares", "Seleccione una unidad en la tabla.", parent=self.ventana)
            return None
        return self._unidades.get(sel[0])

    def _seleccion_chofer(self):
        sel = self.tabla_choferes.selection()
        if not sel:
            messagebox.showinfo("Celulares", "Seleccione un chofer en la tabla.", parent=self.ventana)
            return None
        return self._choferes.get(sel[0])

    def cambiar_modo(self):
        unidad = self._seleccion_unidad()
        if not unidad:
            return
        v = ctk.CTkToplevel(self.ventana)
        v.title("Modo de celular · %s" % unidad["placa"])
        v.geometry("560x330")
        try:
            v.transient(self.ventana)
            v.grab_set()
            v.after(80, v.focus_force)
        except Exception:
            pass
        ctk.CTkLabel(v, text="Unidad %s" % unidad["placa"], font=("Arial", 15, "bold"),
                     text_color="#1f538d").pack(anchor="w", padx=18, pady=(14, 4))
        ctk.CTkLabel(v, text="¿Qué celular usa esta unidad?", font=("Arial", 11),
                     text_color="#5d6d7e").pack(anchor="w", padx=18, pady=(0, 8))
        var = tk.StringVar(value=unidad["modo"])
        ctk.CTkRadioButton(v, text="Celular fijo de la unidad", variable=var, value="Unidad",
                           font=("Arial", 12)).pack(anchor="w", padx=22, pady=5)
        ctk.CTkLabel(v, text="El chofer usa el teléfono asignado a la unidad.",
                     font=("Arial", 9), text_color="#7f8c8d").pack(anchor="w", padx=46, pady=(0, 6))
        ctk.CTkRadioButton(v, text="Celular personal del chofer (por ejemplo, Habansé)",
                           variable=var, value="Chofer", font=("Arial", 12, "bold")).pack(
            anchor="w", padx=22, pady=5)
        ctk.CTkLabel(v, text="El chofer usa su propio celular; se vincula a su DNI.",
                     font=("Arial", 9), text_color="#7f8c8d").pack(anchor="w", padx=46, pady=(0, 10))

        def guardar():
            modo = var.get()
            if modo not in ("Unidad", "Chofer"):
                return
            conn = conectar_db(silencioso=True)
            if not conn:
                return
            try:
                cur = conn.cursor()
                cur.execute(
                    "update flota_vehiculos set celular_modo=%s where btrim(placa)=btrim(%s)",
                    (modo, unidad["placa"]))
                conn.commit()
            except Exception as e:
                try:
                    conn.rollback()
                except Exception:
                    pass
                messagebox.showerror("Celulares", "No se pudo guardar el modo:\n%s" % e, parent=v)
                return
            finally:
                liberar_conexion(conn)
            v.destroy()
            self.cargar()

        f = ctk.CTkFrame(v, fg_color="transparent")
        f.pack(fill="x", padx=18, pady=(6, 10))
        ctk.CTkButton(f, text="💾 Guardar", command=guardar).pack(side="right", padx=(6, 0))
        ctk.CTkButton(f, text="Cancelar", command=v.destroy, fg_color="#7f8c8d").pack(side="right")

    def liberar_unidad(self):
        unidad = self._seleccion_unidad()
        if not unidad:
            return
        if unidad["modo"] == "Chofer":
            messagebox.showinfo(
                "Celulares",
                "La unidad %s está configurada con celular personal del chofer.\n"
                "Libere el celular en la tabla de choferes." % unidad["placa"],
                parent=self.ventana,
            )
            return
        if not messagebox.askyesno(
            "Liberar celular",
            "¿Liberar el celular vinculado a la unidad %s?\n"
            "El próximo celular que ingrese con rostro verificado quedará vinculado." % unidad["placa"],
            parent=self.ventana,
        ):
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            cur = conn.cursor()
            cur.execute(
                "update flota_vehiculos set dispositivo_app_id=null, dispositivo_registrado_en=null "
                "where btrim(placa)=btrim(%s)", (unidad["placa"],))
            conn.commit()
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Celulares", "No se pudo liberar el celular:\n%s" % e,
                                 parent=self.ventana)
            return
        finally:
            liberar_conexion(conn)
        self.cargar()

    def liberar_chofer(self):
        chofer = self._seleccion_chofer()
        if not chofer:
            return
        if not messagebox.askyesno(
            "Liberar celular",
            "¿Liberar el celular vinculado a %s?\n"
            "El próximo celular que use este chofer quedará vinculado." % chofer["nombre"],
            parent=self.ventana,
        ):
            return
        conn = conectar_db(silencioso=True)
        if not conn:
            return
        try:
            cur = conn.cursor()
            cur.execute(
                "update choferes set dispositivo_app_id=null, dispositivo_registrado_en=null "
                "where btrim(dni)=btrim(%s)", (chofer["dni"],))
            conn.commit()
        except Exception as e:
            try:
                conn.rollback()
            except Exception:
                pass
            messagebox.showerror("Celulares", "No se pudo liberar el celular:\n%s" % e,
                                 parent=self.ventana)
            return
        finally:
            liberar_conexion(conn)
        self.cargar()
