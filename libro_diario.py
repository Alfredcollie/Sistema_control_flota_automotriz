# -*- coding: utf-8 -*-
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
from datetime import datetime
import os
import sys  
import json
import re
import subprocess 
import webbrowser
import customtkinter as ctk
from conexion import conectar_db, liberar_conexion
from dialogos_seguros import seleccionar_archivo_dialogo, guardar_archivo_dialogo
from app_paths import CONFIG_FILE
from config_nube import cargar_bancos

# =========================================================
# 🚀 ADAPTACIÓN MULTIPLATAFORMA: Función universal para abrir archivos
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
        if sys.platform == "win32":
            os.startfile(ruta)
        elif sys.platform == "darwin": # macOS
            subprocess.call(["open", ruta])
        else: # Linux
            subprocess.call(["xdg-open", ruta])
    except Exception as e:
        messagebox.showerror("Error", f"No se pudo abrir el archivo:\n{e}")

# =========================================================
# 🚀 MOTOR DE CONFIGURACIÓN REGIONAL
# =========================================================
def cargar_configuracion_regional():
    config = {
        "simbolo_moneda": "S/.",
        "formato_numero": "1,000.00",
        "cuentas_bancarias": []
    }
    try:
        if os.path.exists(str(CONFIG_FILE)):
            with open(str(CONFIG_FILE), "r", encoding="utf-8") as f:
                config.update(json.load(f))
    except Exception: pass
    return config

CONFIG_REGIONAL = cargar_configuracion_regional()

def formatear_moneda(valor):
    simbolo = CONFIG_REGIONAL.get("simbolo_moneda", "S/.")
    formato = CONFIG_REGIONAL.get("formato_numero", "1,000.00")
    try: valor = float(valor)
    except: valor = 0.0
    
    if formato == "1.000,00":
        str_val = f"{valor:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")
    else:
        str_val = f"{valor:,.2f}"
    return f"{simbolo} {str_val}"

# =========================================================
# 🗓️ ORDEN POR FECHA Y VISTA POR MES
# =========================================================
MESES_ES = ["Enero", "Febrero", "Marzo", "Abril", "Mayo", "Junio",
            "Julio", "Agosto", "Septiembre", "Octubre", "Noviembre", "Diciembre"]


def partes_fecha(valor):
    """🔎 Devuelve (año, mes, día) de una fecha guardada como dd/mm/aaaa,
    aaaa-mm-dd (o fecha real de la base de datos). None si no se puede leer.

    Sirve para que la fecha se ordene CRONOLÓGICAMENTE (no como texto) y para
    saber a qué mes pertenece cada asiento.
    """
    if valor is None:
        return None
    if isinstance(valor, datetime):
        return (valor.year, valor.month, valor.day)
    if hasattr(valor, "year") and hasattr(valor, "month") and hasattr(valor, "day"):
        try:
            return (int(valor.year), int(valor.month), int(valor.day))
        except Exception:
            return None
    texto = str(valor).strip()
    if not texto or texto.lower() in ("sin fecha", "none", "null", "-", "s/f"):
        return None
    texto = texto.split(" ")[0]
    # aaaa-mm-dd / aaaa/mm/dd
    m = re.match(r"^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})", texto)
    if m:
        anio, mes, dia = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if 1 <= mes <= 12 and 1 <= dia <= 31:
            return (anio, mes, dia)
        return None
    # dd/mm/aaaa / dd-mm-aaaa / dd.mm.aa
    m = re.match(r"^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2,4})", texto)
    if m:
        dia, mes, anio = int(m.group(1)), int(m.group(2)), int(m.group(3))
        if anio < 100:
            anio += 2000
        if 1 <= mes <= 12 and 1 <= dia <= 31:
            return (anio, mes, dia)
    return None


def texto_mes(anio, mes):
    """🗓️ Texto amigable del mes: 10/2026 -> 'Octubre 2026'."""
    try:
        return f"{MESES_ES[int(mes) - 1]} {int(anio)}"
    except Exception:
        return f"{mes}/{anio}"

class LibroDiarioApp:
    def __init__(self, root):
        self.root = root
        self.pantalla_expandida = False
        
        try:
            self.root.configure(fg_color="#f8f9fa")
        except Exception:
            try: self.root.configure(bg="#f8f9fa")
            except: pass
        
        if hasattr(self.root, 'title'):
            self.root.title("📖 Libro Diario - Black Cube")
        if hasattr(self.root, 'geometry') and isinstance(self.root, (tk.Tk, tk.Toplevel)):
            self.root.geometry("1200x650")
            self.root.update_idletasks()
            ancho = self.root.winfo_width()
            alto = self.root.winfo_height()
            x = (self.root.winfo_screenwidth() // 2) - (ancho // 2)
            y = (self.root.winfo_screenheight() // 2) - (alto // 2)
            self.root.geometry(f"{ancho}x{alto}+{x}+{y}")

        style = ttk.Style()
        style.theme_use("clam")
        
        style.configure("Treeview", background="#ffffff", foreground="#000000", fieldbackground="#ffffff", bordercolor="#e0e0e0", borderwidth=1, rowheight=28, font=("Arial", 10))
        style.map("Treeview", background=[("selected", "#1f538d")], foreground=[("selected", "#ffffff")])
        style.configure("Treeview.Heading", background="#f0f0f0", foreground="#000000", font=("Arial", 11, "bold"), bordercolor="#e0e0e0", borderwidth=1, relief="flat")
        
        # 🚀 HEADER CON BOTÓN DE PANTALLA COMPLETA
        header_frame = ctk.CTkFrame(self.root, fg_color="transparent")
        header_frame.pack(fill="x", padx=15, pady=(15, 5))
        
        ctk.CTkLabel(header_frame, text="LIBRO DIARIO GENERAL DE OPERACIONES", font=("Arial", 16, "bold"), text_color="#1f538d").pack(side="left")
        
        self.btn_pantalla = ctk.CTkButton(header_frame, text="[ + ] Pantalla Completa", font=("Arial", 12, "bold"), width=160, fg_color="#34495e", hover_color="#2c3e50", command=self.toggle_pantalla_completa)
        self.btn_pantalla.pack(side="right", padx=(10, 0))

        # =====================================================
        # 🗓️ BARRA DE FILTROS: MES, ORDEN, ASIENTOS Y CUENTA
        # =====================================================
        filtros_frame = tk.Frame(self.root, bg="#eef2f7", highlightthickness=1, highlightbackground="#d5dde5")
        filtros_frame.pack(fill="x", padx=15, pady=(0, 6))

        # --- VISTA POR MES ---
        tk.Label(filtros_frame, text="Ver Mes:", font=("Arial", 11, "bold"), bg="#eef2f7", fg="#34495e").pack(side="left", padx=(10, 4), pady=6)
        self.combo_mes = ctk.CTkComboBox(filtros_frame, values=["Todos los meses"], width=150, height=28, font=("Arial", 11), command=self.aplicar_filtro)
        self.combo_mes.pack(side="left", padx=(0, 10), pady=6)
        self.combo_mes.set("Todos los meses")

        # --- ORDEN POR FECHA (también se ordena con clic en los encabezados) ---
        self.btn_orden = ctk.CTkButton(filtros_frame, text="Orden Fecha ⬆ (antiguas)", width=178, height=28, font=("Arial", 11, "bold"), fg_color="#1f538d", hover_color="#163b65", command=lambda: self.ordenar_por("fecha"))
        self.btn_orden.pack(side="left", padx=(0, 10), pady=6)

        # --- FILTRO 1: TIPO DE ASIENTO ---
        tk.Label(filtros_frame, text="Asientos:", font=("Arial", 11, "bold"), bg="#eef2f7", fg="#34495e").pack(side="left", padx=(0, 4), pady=6)
        self.combo_filtro = ctk.CTkComboBox(filtros_frame, values=["Ver Todos (General)", "Solo Ingresos (Ventas/Cobros)", "Solo Egresos (Compras/Pagos)", "Solo Anulaciones (N.C.)"], width=175, height=28, font=("Arial", 11), command=self.aplicar_filtro)
        self.combo_filtro.pack(side="left", padx=(0, 10), pady=6)
        self.combo_filtro.set("Ver Todos (General)")

        # --- FILTRO 2: CUENTA O FORMA DE PAGO ---
        bancos_guardados = cargar_bancos()
        lista_cuentas = ["Cualquier Cuenta"]
        for b in bancos_guardados:
            banco_nom = b.get("banco", "").strip()
            cuenta_num = b.get("cuenta", "").strip()
            if banco_nom or cuenta_num:
                lista_cuentas.append(f"{banco_nom} - {cuenta_num}".strip(" - "))
        lista_cuentas.extend(["Efectivo / Caja Chica", "Tarjeta de Crédito", "Tarjeta de Débito", "Cheque", "Otro", "No Especificado", "Reversión (N.C.)"])

        tk.Label(filtros_frame, text="Cuenta:", font=("Arial", 11, "bold"), bg="#eef2f7", fg="#34495e").pack(side="left", padx=(0, 4), pady=6)
        self.combo_cuenta = ctk.CTkComboBox(filtros_frame, values=lista_cuentas, width=150, height=28, font=("Arial", 11), command=self.aplicar_filtro)
        self.combo_cuenta.pack(side="left", padx=(0, 10), pady=6)
        self.combo_cuenta.set("Cualquier Cuenta")

        # --- RESUMEN DE LO QUE SE ESTÁ VIENDO ---
        self.lbl_resumen = tk.Label(filtros_frame, text="", font=("Arial", 10, "italic"), bg="#eef2f7", fg="#34495e")
        self.lbl_resumen.pack(side="right", padx=10, pady=6)
        # ---------------------------

        frame_principal = tk.Frame(root, bg="#f8f9fa")
        frame_principal.pack(fill="both", expand=True, padx=15, pady=5)
        
        frame_acciones = tk.LabelFrame(frame_principal, text=" Panel de Acciones ", font=("Arial", 11, "bold"), fg="#34495e", bg="#f8f9fa", padx=10, pady=10)
        frame_acciones.pack(side="right", fill="y", padx=(15, 0))
        
        btn_refresh = ctk.CTkButton(frame_acciones, text="🔄 Actualizar Tabla", font=("Arial", 12, "bold"), fg_color="#7f8c8d", hover_color="#606b6b", command=self.cargar_datos_diario)
        btn_refresh.pack(fill="x", pady=(10, 5))

        btn_export = ctk.CTkButton(frame_acciones, text="📊 Exportar Excel", font=("Arial", 12, "bold"), fg_color="#27ae60", hover_color="#1e8449", command=self.exportar_excel)
        btn_export.pack(fill="x", pady=5)
        
        frame_tabla = tk.Frame(frame_principal, bg="#f8f9fa")
        frame_tabla.pack(side="left", fill="both", expand=True)
        
        lbl_hint = tk.Label(frame_tabla, text="💡 Haz clic en los encabezados para ordenar. Doble clic sobre un asiento contable para visualizar su comprobante o PDF de SUNAT asociado.", font=("Arial", 10, "italic"), fg="gray", bg="#f8f9fa")
        lbl_hint.pack(side="bottom", anchor="w", pady=(5, 0))

        columnas = ("id", "origen", "fecha", "codigo", "concepto", "tipo", "cuenta", "debe", "haber", "ruta_archivo", "categoria_real")
        self.tabla = ttk.Treeview(frame_tabla, columns=columnas, show="headings", style="Treeview")
        
        # --- CONFIGURACIÓN DE ETIQUETAS DE COLOR ---
        self.tabla.tag_configure("ingreso", background="#e8f8f5", foreground="#0e6251") 
        self.tabla.tag_configure("egreso", background="#fdedec", foreground="#7b241c")  
        self.tabla.tag_configure("anulacion", background="#fef9e7", foreground="#d35400") 
        # -------------------------------------------

        # 🗓️ Encabezados ordenables (clic = orden ascendente / descendente)
        self.ENCABEZADOS = {
            "fecha": "Fecha Reg.",
            "codigo": "Doc. / Factura",
            "concepto": "Beneficiario / Concepto",
            "tipo": "Categoría Suministro",
            "cuenta": "Cuenta / Pago",
            "debe": "Debe (Ingresos)",
            "haber": "Haber (Egresos)",
        }
        self._pintar_encabezados()
        
        self.tabla["displaycolumns"] = ("fecha", "codigo", "concepto", "tipo", "cuenta", "debe", "haber")
        
        self.tabla.column("fecha", width=100, anchor="center")
        self.tabla.column("codigo", width=110, anchor="center")
        self.tabla.column("concepto", width=220, anchor="w")
        self.tabla.column("tipo", width=150, anchor="center")
        self.tabla.column("cuenta", width=140, anchor="center")
        self.tabla.column("debe", width=115, anchor="e")
        self.tabla.column("haber", width=115, anchor="e")
        
        scr_y = ttk.Scrollbar(frame_tabla, orient="vertical", command=self.tabla.yview)
        self.tabla.configure(yscrollcommand=scr_y.set)
        
        self.tabla.pack(side="left", fill="both", expand=True)
        scr_y.pack(side="right", fill="y")
        
        self.tabla.bind("<Double-1>", self.abrir_documento_asiento)
        
        self.frame_totales = tk.Frame(root, bg="#f8f9fa")
        self.frame_totales.pack(fill="x", side="bottom", pady=(10, 15))
        
        self.lbl_total_debe = tk.Label(self.frame_totales, text="Total Debe: 0.00", font=("Arial", 14, "bold"), fg="#27ae60", bg="#f8f9fa")
        self.lbl_total_debe.pack(side="left", padx=30)
        
        self.lbl_saldo_neto = tk.Label(self.frame_totales, text="Saldo Neto: 0.00", font=("Arial", 16, "bold"), fg="#1f538d", bg="#f8f9fa")
        self.lbl_saldo_neto.pack(side="left", expand=True)
        
        self.lbl_total_haber = tk.Label(self.frame_totales, text="Total Haber: 0.00", font=("Arial", 14, "bold"), fg="#c0392b", bg="#f8f9fa")
        self.lbl_total_haber.pack(side="right", padx=30)
        
        # Variable para almacenar todos los movimientos en memoria (para los filtros)
        self.todos_los_movimientos = []

        # 🗓️ Estado de orden y de filtro por mes (se llena al cargar la tabla)
        self.meses_disponibles = []
        self._orden_col = "fecha"
        self._orden_rev = False

        if hasattr(self.root, 'after'):
            self.root.after(100, self.cargar_datos_diario)
        else:
            self.cargar_datos_diario()

    def toggle_pantalla_completa(self):
        sidebar = None
        try:
            if self.root.master:
                for child in self.root.master.winfo_children():
                    if hasattr(child, "cget") and child.cget("width") == 280:
                        sidebar = child
                        break
        except Exception: pass

        if getattr(self, "pantalla_expandida", False):
            if sidebar: sidebar.pack(side="left", fill="y", before=self.root)
            self.btn_pantalla.configure(text="[ + ] Pantalla Completa", fg_color="#34495e", hover_color="#2c3e50")
            self.pantalla_expandida = False
        else:
            if sidebar: sidebar.pack_forget()
            self.btn_pantalla.configure(text="[ - ] Restaurar Vista", fg_color="#34495e", hover_color="#2c3e50")
            self.pantalla_expandida = True

    def abrir_documento_asiento(self, event):
        seleccion = self.tabla.selection()
        if not seleccion: return
        valores = self.tabla.item(seleccion[0], "values")
        
        if len(valores) > 9:
            ruta = str(valores[9]).strip()
            if ruta and ruta != "None":
                if ruta.startswith("http"):
                    webbrowser.open(ruta)
                elif os.path.exists(ruta):
                    abrir_documento(ruta)
                else:
                    messagebox.showinfo("Aviso", "El archivo físico ha sido movido o ya no se encuentra en la ruta especificada.")
            else:
                messagebox.showinfo("Aviso", "Este asiento no tiene un documento digital o PDF asociado en la base de datos.")

    def exportar_excel(self):
        try:
            import pandas as pd
        except ImportError:
            return messagebox.showerror("Librería Faltante", "Instala pandas: pip install pandas openpyxl")
        
        filas = []
        for item in self.tabla.get_children():
            vals = self.tabla.item(item)["values"]
            filas.append([vals[2], vals[3], vals[4], vals[5], vals[6], vals[7], vals[8]])

        if not filas: return messagebox.showwarning("Aviso", "No hay datos para exportar con el filtro actual.")
        
        cols = ["Fecha", "Doc. / Factura", "Beneficiario / Concepto", "Categoría Suministro", "Cuenta / Pago", "Debe (Ingresos)", "Haber (Egresos)"]

        # 🗓️ Si hay un mes filtrado, el nombre del archivo lo indica
        nombre = "Libro_Diario_BlackCube.xlsx"
        try:
            mes_sel = self.combo_mes.get()
            if mes_sel and mes_sel != "Todos los meses":
                nombre = "Libro_Diario_" + mes_sel.replace(" ", "_") + ".xlsx"
        except Exception:
            pass

        ruta = guardar_archivo_dialogo(titulo="Exportar Libro Diario a Excel", defaultextension=".xlsx", initialfile=nombre, tipos=[("Excel", "*.xlsx")])
        if ruta:
            try:
                pd.DataFrame(filas, columns=cols).to_excel(ruta, index=False)
                messagebox.showinfo("Éxito", f"Reporte exportado exitosamente a:\n{ruta}")
                abrir_documento(ruta)
            except Exception as e:
                messagebox.showerror("Error", f"Fallo al guardar:\n{e}")

    def cargar_datos_diario(self):
        self.todos_los_movimientos = []
        conn = conectar_db()
        if not conn: 
            self._actualizar_meses()
            self.aplicar_filtro()
            return
            
        try:
            cursor = conn.cursor()
            
            # Garantizar que la columna cuenta_destino exista (Previene errores si es bd vieja)
            try:
                cursor.execute("ALTER TABLE pagos_clientes ADD COLUMN cuenta_destino VARCHAR(255) DEFAULT ''")
                conn.commit()
            except Exception:
                conn.rollback()

            # 🚀 1. INGRESOS (CLIENTES) -> DEBE
            # OJO: Se usa INNER JOIN para que si la factura se eliminó en Ventas, no aparezcan pagos huérfanos.
            try:
                cursor.execute("""
                    SELECT p.id, 'cliente', p.fecha_pago, 
                           COALESCE(f.numero_documento, p.codigo_cotizacion, 'Sin Ref'), 
                           p.cliente_nombre, 'Cobro Cliente', p.monto_pagado,
                           COALESCE(NULLIF(p.archivo_ruta, ''), f.enlace_pdf_sunat, ''),
                           COALESCE(NULLIF(p.cuenta_destino, ''), 'No Especificado')
                    FROM pagos_clientes p
                    INNER JOIN facturas_emitidas f ON p.id_factura = f.id
                """)
                for r in cursor.fetchall():
                    fecha = r[2] if r[2] and str(r[2]).strip() != "" else "Sin Fecha"
                    doc_ref = str(r[3]).strip()
                    if not doc_ref or doc_ref.lower() == "none": doc_ref = "Sin Ref"
                    monto = float(r[6]) if r[6] else 0.0
                    ruta_arch = r[7] if r[7] else ""
                    cuenta_pago = r[8] if r[8] else "No Especificado"
                    self.todos_los_movimientos.append((r[0], r[1], fecha, doc_ref, r[4], r[5], monto, 0.0, ruta_arch, 'ingreso', cuenta_pago))
            except Exception as e:
                conn.rollback()
                print("Error Ingresos:", e)
                
            # 🚀 2. EGRESOS (PROVEEDORES) -> HABER
            # OJO: INNER JOIN para omitir registros huérfanos de facturas borradas en Compras.
            try:
                cursor.execute("""
                    SELECT p.id, 'proveedor', p.fecha_pago, 
                           COALESCE(f.numero_documento, p.codigo_cotizacion, 'Sin Ref'), 
                           p.proveedor_nombre, p.categoria_suministro, p.monto_pagado,
                           COALESCE(NULLIF(p.archivo_ruta, ''), f.archivo_ruta, ''),
                           COALESCE(NULLIF(p.cuenta_origen, ''), 'No Especificado')
                    FROM pagos_comprobantes p
                    INNER JOIN facturas_recibidas f ON p.id_factura = f.id
                """)
                for r in cursor.fetchall():
                    fecha = r[2] if r[2] and str(r[2]).strip() != "" else "Sin Fecha"
                    doc_ref = str(r[3]).strip()
                    if not doc_ref or doc_ref.lower() == "none": doc_ref = "Sin Ref"
                    monto = float(r[6]) if r[6] else 0.0
                    ruta_arch = r[7] if r[7] else ""
                    cuenta_pago = r[8] if r[8] else "No Especificado"
                    self.todos_los_movimientos.append((r[0], r[1], fecha, doc_ref, r[4], r[5], 0.0, monto, ruta_arch, 'egreso', cuenta_pago))
            except Exception as e:
                conn.rollback()
                print("Error Egresos:", e)
            
            # 🚀 3. NOTAS DE CRÉDITO Y FACTURAS ANULADAS -> ANULACION
            try:
                cursor.execute("""
                    SELECT id, fecha, numero_documento, cliente, total, COALESCE(det_monto, 0), 
                           enlace_pdf_sunat, enlace_pdf_nc, archivo_ruta, tipo_documento
                    FROM facturas_emitidas
                    WHERE estado_sunat LIKE '%Anulada%'
                """)
                for r in cursor.fetchall():
                    id_fac = r[0]
                    fecha = r[1] if r[1] and str(r[1]).strip() != "" else "Sin Fecha"
                    nro_doc = str(r[2]).strip() if r[2] else "S/N"
                    cliente = str(r[3]).strip()
                    tot_bruto = float(r[4]) if r[4] else 0.0
                    det_monto = float(r[5]) if r[5] else 0.0
                    neto = tot_bruto - det_monto
                    
                    pdf_fac = r[6] if r[6] else (r[8] if r[8] else "")
                    pdf_nc = r[7] if r[7] else ""
                    tipo_doc = r[9] if r[9] else ""
                    
                    serie_nc = "FC01" if "Factura" in tipo_doc else "BC01"
                    num_orig = nro_doc.split("-")[1] if "-" in nro_doc else "1"
                    doc_nc = f"{serie_nc}-{num_orig}"
                    
                    # Fila 1: Factura Original (Suma al Debe/Ingresos pero pintada como anulación)
                    self.todos_los_movimientos.append((id_fac, 'factura_anulada', fecha, nro_doc, f"{cliente} (FACTURA ANULADA)", "Ingreso Revertido", neto, 0.0, pdf_fac, 'anulacion', "Reversión (N.C.)"))
                    
                    # Fila 2: Nota de Crédito (Suma al Haber/Egresos para cruzar contablemente)
                    self.todos_los_movimientos.append((id_fac, 'nota_credito', fecha, doc_nc, f"{cliente} (NOTA DE CRÉDITO)", "Anulación de Ingreso", 0.0, neto, pdf_nc, 'anulacion', "Reversión (N.C.)"))
            except Exception:
                conn.rollback()
                
        except Exception as e:
            messagebox.showerror("Error de Base de Datos", f"No se pudo compilar el diario:\n{str(e)}")
        finally:
            liberar_conexion(conn)
            
        # 🗓️ El orden y el filtro por mes se aplican al pintar (aplicar_filtro)
        self._actualizar_meses()
        self.aplicar_filtro()

    # =======================================================
    # 🗓️ ORDENAR POR FECHA (u otra columna) Y VISTA POR MES
    # =======================================================
    def _pintar_encabezados(self):
        """Pinta los títulos de la tabla con la flecha del orden activo."""
        col_activa = getattr(self, "_orden_col", "fecha")
        reverso = getattr(self, "_orden_rev", False)
        for col, texto in getattr(self, "ENCABEZADOS", {}).items():
            marca = ""
            if col == col_activa:
                marca = " ▼" if reverso else " ▲"
            try:
                self.tabla.heading(col, text=texto + marca, command=lambda c=col: self.ordenar_por(c))
            except Exception:
                pass
        # Estado del botón de orden por fecha
        try:
            if col_activa == "fecha":
                self.btn_orden.configure(text="Orden Fecha ⬇ (recientes)" if reverso else "Orden Fecha ⬆ (antiguas)",
                                         fg_color="#1f538d", hover_color="#163b65")
            else:
                self.btn_orden.configure(text="Orden Fecha ⬆ (antiguas)", fg_color="#5d6d7e", hover_color="#4a5866")
        except Exception:
            pass

    def ordenar_por(self, columna):
        """Clic en un encabezado: ordena por esa columna (asc ↔ desc)."""
        if self._orden_col == columna:
            self._orden_rev = not self._orden_rev
        else:
            self._orden_col = columna
            # Fecha y textos empiezan de más antiguo / A-Z; los montos de mayor a menor
            self._orden_rev = columna in ("debe", "haber")
        self.aplicar_filtro()

    def _actualizar_meses(self):
        """Arma la lista de meses que tienen asientos (el más reciente primero)."""
        encontrados = set()
        for mov in self.todos_los_movimientos:
            p = partes_fecha(mov[2])
            if p:
                encontrados.add((p[0], p[1]))
        self.meses_disponibles = sorted(encontrados, reverse=True)

        previo = "Todos los meses"
        try:
            previo = self.combo_mes.get()
        except Exception:
            pass

        valores = ["Todos los meses"] + [texto_mes(a, m) for (a, m) in self.meses_disponibles]
        try:
            self.combo_mes.configure(values=valores)
            self.combo_mes.set(previo if previo in valores else "Todos los meses")
        except Exception:
            pass

    def _clave_orden(self, mov):
        col = self._orden_col
        if col == "fecha":
            return partes_fecha(mov[2]) or (0, 0, 0)
        if col == "codigo":
            return str(mov[3] or "").lower()
        if col == "concepto":
            return str(mov[4] or "").lower()
        if col == "tipo":
            return str(mov[5] or "").lower()
        if col == "cuenta":
            return str(mov[10] or "").lower()
        if col == "debe":
            return float(mov[6] or 0)
        if col == "haber":
            return float(mov[7] or 0)
        return ""

    def aplicar_filtro(self, event=None):
        """Pinta la tabla respetando el mes elegido, los filtros y el orden activo."""
        filtro_asiento = self.combo_filtro.get()
        filtro_cuenta = self.combo_cuenta.get()
        mes_sel = "Todos los meses"
        try:
            mes_sel = self.combo_mes.get()
        except Exception:
            pass
        
        self.tabla.config(displaycolumns="")
        for fila in self.tabla.get_children():
            self.tabla.delete(fila)
            
        total_debe = 0.0
        total_haber = 0.0
        filtrados = []
        
        for mov in self.todos_los_movimientos:
            cat_real = mov[9]
            cuenta_asociada = str(mov[10]).strip()
            
            # 1. Filtro Lógico por Tipo (Ingreso / Egreso)
            mostrar_tipo = False
            if filtro_asiento == "Ver Todos (General)":
                mostrar_tipo = True
            elif filtro_asiento == "Solo Ingresos (Ventas/Cobros)" and cat_real == 'ingreso':
                mostrar_tipo = True
            elif filtro_asiento == "Solo Egresos (Compras/Pagos)" and cat_real == 'egreso':
                mostrar_tipo = True
            elif filtro_asiento == "Solo Anulaciones (N.C.)" and cat_real == 'anulacion':
                mostrar_tipo = True
                
            # 2. Filtro Lógico por Cuenta / Método de Pago
            mostrar_cuenta = False
            if filtro_cuenta == "Cualquier Cuenta":
                mostrar_cuenta = True
            elif filtro_cuenta in cuenta_asociada:
                mostrar_cuenta = True

            if not (mostrar_tipo and mostrar_cuenta):
                continue

            # 3. Vista por mes (los asientos sin fecha solo salen en "Todos los meses")
            if mes_sel != "Todos los meses":
                p = partes_fecha(mov[2])
                if not p or texto_mes(p[0], p[1]) != mes_sel:
                    continue

            filtrados.append(mov)

        # 4. Orden por la columna activa (la fecha se ordena cronológicamente,
        #    no como texto: así 01/10 y 02/11 quedan en el orden correcto)
        if self._orden_col == "fecha":
            con_fecha = [m for m in filtrados if partes_fecha(m[2])]
            sin_fecha = [m for m in filtrados if not partes_fecha(m[2])]
            con_fecha.sort(key=lambda m: partes_fecha(m[2]), reverse=self._orden_rev)
            filtrados = con_fecha + sin_fecha
        else:
            try:
                filtrados.sort(key=self._clave_orden, reverse=self._orden_rev)
            except Exception:
                pass

        # 5. Pintar y totalizar solo lo que se está viendo
        for mov in filtrados:
            cat_real = mov[9]
            cuenta_asociada = str(mov[10]).strip()
            str_debe = formatear_moneda(mov[6]) if mov[6] > 0 else "-"
            str_haber = formatear_moneda(mov[7]) if mov[7] > 0 else "-"
            
            # Inserción con etiqueta de color correspondiente
            self.tabla.insert("", tk.END, values=(
                mov[0], mov[1], mov[2], mov[3], mov[4], mov[5], cuenta_asociada, str_debe, str_haber, mov[8], cat_real
            ), tags=(cat_real,))
            
            total_debe += mov[6]
            total_haber += mov[7]
            
        self.lbl_total_debe.config(text=f"Total Debe (Ingresos): {formatear_moneda(total_debe)}")
        self.lbl_total_haber.config(text=f"Total Haber (Egresos): {formatear_moneda(total_haber)}")
        
        # Calcular saldo neto dinámico según lo que se esté mostrando
        saldo_neto = total_debe - total_haber
        color_saldo = "#27ae60" if saldo_neto >= 0 else "#c0392b"
        self.lbl_saldo_neto.config(text=f"Saldo Neto: {formatear_moneda(saldo_neto)}", fg=color_saldo)

        try:
            self.lbl_resumen.config(text=f"{mes_sel} · {len(filtrados)} asiento(s)")
        except Exception:
            pass

        self._pintar_encabezados()
        self.tabla.config(displaycolumns=("fecha", "codigo", "concepto", "tipo", "cuenta", "debe", "haber"))

if __name__ == "__main__":
    root = tk.Tk()
    style = ttk.Style()
    style.theme_use("clam")
    app = LibroDiarioApp(root)
    root.mainloop()
