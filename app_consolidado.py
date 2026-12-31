import os
import sys
import datetime
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

from modulos.modulo_cas import procesar_cas_ro_y_rdr
from modulos.modulo_276 import procesar_276
from modulos.modulo_terceros import procesar_terceros_cas, procesar_terceros_276
from modulos.modulo_sctronp import procesar_sctronp

MESES = [
    "ENERO", "FEBRERO", "MARZO", "ABRIL", "MAYO", "JUNIO",
    "JULIO", "AGOSTO", "SEPTIEMBRE", "OCTUBRE", "NOVIEMBRE", "DICIEMBRE"
]


def ruta_recurso(relativa):
    """Obtiene la ruta correcta tanto en desarrollo como empaquetado con PyInstaller."""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, relativa)


class AppConsolidadoSIAF(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Sistema Integrado de Planillas - Red de Salud Junín")

        # Cargar icono de ventana si existe en assets/icono.ico
        ruta_ico = ruta_recurso(os.path.join("assets", "icono.ico"))
        if os.path.isfile(ruta_ico):
            try:
                self.iconbitmap(ruta_ico)
            except Exception:
                pass

        hoy = datetime.date.today()
        self.var_mes = tk.StringVar(value=MESES[hoy.month - 1])
        self.var_anio = tk.StringVar(value=str(hoy.year))
        self.var_salida = tk.StringVar(value=os.path.expanduser(r"~\Desktop"))

        # Variables Modulo 1: CONSIAF (CAS y 276)
        self.var_ro1 = tk.StringVar()
        self.var_ro2 = tk.StringVar()
        self.var_rdr = tk.StringVar()
        self.var_276 = tk.StringVar()

        # Variables Modulo 2: TERCEROS (CAS y 276)
        self.var_ter_ro1 = tk.StringVar()
        self.var_ter_ro2 = tk.StringVar()
        self.var_ter_rdr = tk.StringVar()
        self.var_ter_276 = tk.StringVar()

        # Variables Modulo 3: SCTR ONP (CAS y 276)
        self.var_sctr_cas = tk.StringVar()
        self.var_sctr_276 = tk.StringVar()

        self.img_logo_sup = None
        self.img_logo_inf = None
        self._cargar_logos()
        self._construir_ui()

        # Ajustar automaticamente el tamaño de la ventana al contenido real
        self.update_idletasks()
        ancho_req = max(840, self.winfo_reqwidth() + 20)
        alto_req = self.winfo_reqheight() + 15
        self.minsize(ancho_req, alto_req)
        self.geometry(f"{ancho_req}x{alto_req}")

    def _cargar_logos(self):
        ruta_png = ruta_recurso(os.path.join("assets", "logo_red_salud.png"))
        if os.path.isfile(ruta_png):
            try:
                img_base = tk.PhotoImage(file=ruta_png)
                # Redimensionar proporcionalmente si la imagen es muy grande
                w = img_base.width()
                if w > 180:
                    factor_sup = max(1, round(w / 140))
                    factor_inf = max(1, round(w / 110))
                    self.img_logo_sup = img_base.subsample(factor_sup, factor_sup)
                    self.img_logo_inf = img_base.subsample(factor_inf, factor_inf)
                else:
                    self.img_logo_sup = img_base
                    self.img_logo_inf = img_base
            except Exception:
                self.img_logo_sup = None
                self.img_logo_inf = None

    def _construir_ui(self):
        self.columnconfigure(0, weight=1)
        self.rowconfigure(1, weight=1)

        # =====================================================================
        # SECCION SUPERIOR: PERIODO, DESTINO Y LOGO INSTITUCIONAL
        # =====================================================================
        marco_sup = ttk.LabelFrame(self, text="Periodo de Proceso de Planilla y Carpeta Destino", padding=10)
        marco_sup.grid(row=0, column=0, sticky="ew", padx=15, pady=(12, 6))
        marco_sup.columnconfigure(5, weight=1)  # Permite que el campo Destino se expanda

        ttk.Label(marco_sup, text="Mes:").grid(row=0, column=0, padx=(2, 5), sticky="w")
        cb_mes = ttk.Combobox(marco_sup, textvariable=self.var_mes, values=MESES, state="readonly", width=14)
        cb_mes.grid(row=0, column=1, padx=5, sticky="w")

        ttk.Label(marco_sup, text="Año:").grid(row=0, column=2, padx=(12, 5), sticky="w")
        sp_anio = ttk.Spinbox(marco_sup, from_=2024, to=2035, textvariable=self.var_anio, width=7)
        sp_anio.grid(row=0, column=3, padx=5, sticky="w")

        ttk.Label(marco_sup, text="Destino:").grid(row=0, column=4, padx=(12, 5), sticky="w")
        ttk.Entry(marco_sup, textvariable=self.var_salida).grid(row=0, column=5, padx=5, sticky="ew")
        ttk.Button(marco_sup, text="Elegir...", command=self._elegir_salida).grid(row=0, column=6, padx=(4, 8))

        if self.img_logo_sup:
            ttk.Label(marco_sup, image=self.img_logo_sup).grid(row=0, column=7, padx=(8, 2), sticky="e")

        # =====================================================================
        # CUERPO PRINCIPAL: PESTAÑAS DE MODULOS
        # =====================================================================
        notebook = ttk.Notebook(self)
        notebook.grid(row=1, column=0, sticky="nsew", padx=15, pady=6)

        # --- MODULO 1: CONSIAF ---
        tab_consiaf = ttk.Frame(notebook, padding=10)
        tab_consiaf.columnconfigure(0, weight=1)
        notebook.add(tab_consiaf, text="  1. CONSIAF (Gastos CAS y 276)  ")

        ttk.Button(
            tab_consiaf,
            text="Detectar automáticamente archivos CONSIAF en carpeta...",
            command=self._autodetectar_consiaf
        ).grid(row=0, column=0, sticky="ew", pady=(0, 8))

        lf_cas = ttk.LabelFrame(tab_consiaf, text="Planilla CAS (RO1, RO2 y RDR)", padding=8)
        lf_cas.grid(row=1, column=0, sticky="ew", pady=4)
        lf_cas.columnconfigure(1, weight=1)
        self._fila_archivo(lf_cas, 0, "CONSIAFRO1.XLS:", self.var_ro1)
        self._fila_archivo(lf_cas, 1, "CONSIAFRO2.XLS:", self.var_ro2)
        self._fila_archivo(lf_cas, 2, "CONSIAFRDR.XLS:", self.var_rdr)

        lf_276 = ttk.LabelFrame(tab_consiaf, text="Planilla D.L. 276 (Nombrados y Contratados)", padding=8)
        lf_276.grid(row=2, column=0, sticky="ew", pady=4)
        lf_276.columnconfigure(1, weight=1)
        self._fila_archivo(lf_276, 0, "CONSIAF.XLS (276):", self.var_276)

        frm_btns1 = ttk.Frame(tab_consiaf)
        frm_btns1.grid(row=3, column=0, sticky="ew", pady=(12, 2))
        for c in range(3):
            frm_btns1.columnconfigure(c, weight=1)
        ttk.Button(frm_btns1, text="Generar Solo CAS", command=self._ejecutar_solo_cas).grid(
            row=0, column=0, sticky="ew", padx=(0, 4), ipady=6
        )
        ttk.Button(frm_btns1, text="Generar Solo 276", command=self._ejecutar_solo_276).grid(
            row=0, column=1, sticky="ew", padx=4, ipady=6
        )
        ttk.Button(frm_btns1, text="GENERAR TODO CONSIAF", command=self._ejecutar_todo_consiaf).grid(
            row=0, column=2, sticky="ew", padx=(4, 0), ipady=6
        )

        # --- MODULO 2: TERCEROS ---
        tab_terceros = ttk.Frame(notebook, padding=10)
        tab_terceros.columnconfigure(0, weight=1)
        notebook.add(tab_terceros, text="  2. Terceros (3004-3007)  ")

        ttk.Button(
            tab_terceros,
            text="Detectar automáticamente archivos TERCEROS en carpeta...",
            command=self._autodetectar_terceros
        ).grid(row=0, column=0, sticky="ew", pady=(0, 8))

        lf_ter_cas = ttk.LabelFrame(tab_terceros, text="Terceros CAS (RO1, RO2 y RDR -> 3004, 3005, 3006, 3007)", padding=8)
        lf_ter_cas.grid(row=1, column=0, sticky="ew", pady=4)
        lf_ter_cas.columnconfigure(1, weight=1)
        self._fila_archivo(lf_ter_cas, 0, "TERCEROSRO1.XLS:", self.var_ter_ro1)
        self._fila_archivo(lf_ter_cas, 1, "TERCEROSRO2.XLS:", self.var_ter_ro2)
        self._fila_archivo(lf_ter_cas, 2, "TERCEROSRDR.XLS:", self.var_ter_rdr)

        lf_ter_276 = ttk.LabelFrame(tab_terceros, text="Terceros D.L. 276 (-> 3004, 3005, 3006, 3007)", padding=8)
        lf_ter_276.grid(row=2, column=0, sticky="ew", pady=4)
        lf_ter_276.columnconfigure(1, weight=1)
        self._fila_archivo(lf_ter_276, 0, "TERCEROS.XLS (276):", self.var_ter_276)

        frm_btns2 = ttk.Frame(tab_terceros)
        frm_btns2.grid(row=3, column=0, sticky="ew", pady=(12, 2))
        for c in range(3):
            frm_btns2.columnconfigure(c, weight=1)
        ttk.Button(frm_btns2, text="Generar Terceros CAS", command=self._ejecutar_terceros_cas).grid(
            row=0, column=0, sticky="ew", padx=(0, 4), ipady=6
        )
        ttk.Button(frm_btns2, text="Generar Terceros 276", command=self._ejecutar_terceros_276).grid(
            row=0, column=1, sticky="ew", padx=4, ipady=6
        )
        ttk.Button(frm_btns2, text="GENERAR TODO TERCEROS", command=self._ejecutar_todo_terceros).grid(
            row=0, column=2, sticky="ew", padx=(4, 0), ipady=6
        )

        # --- MODULO 3: SCTR ONP ---
        tab_sctr = ttk.Frame(notebook, padding=10)
        tab_sctr.columnconfigure(0, weight=1)
        notebook.add(tab_sctr, text="  3. SCTR ONP  ")

        lf_sctr_cas = ttk.LabelFrame(tab_sctr, text="Archivo Bruto SCTRONP - Planilla CAS", padding=10)
        lf_sctr_cas.grid(row=0, column=0, sticky="ew", pady=6)
        lf_sctr_cas.columnconfigure(1, weight=1)
        self._fila_archivo(lf_sctr_cas, 0, "SCTRONP.XLS (CAS):", self.var_sctr_cas)

        lf_sctr_276 = ttk.LabelFrame(tab_sctr, text="Archivo Bruto SCTRONP - Planilla D.L. 276", padding=10)
        lf_sctr_276.grid(row=1, column=0, sticky="ew", pady=6)
        lf_sctr_276.columnconfigure(1, weight=1)
        self._fila_archivo(lf_sctr_276, 0, "SCTRONP.XLS (276):", self.var_sctr_276)

        ttk.Label(
            tab_sctr,
            text="Cada archivo se exporta ordenado por Nivel de Riesgo (ALTO RIESGO -> BAJO RIESGO) en formato oficial ONP (.xlsm)\nconservando el botón VALIDACIÓN y la macro VBA de verificación.",
            foreground="#444444",
            justify="left"
        ).grid(row=2, column=0, sticky="ew", pady=(8, 4))

        frm_btns3 = ttk.Frame(tab_sctr)
        frm_btns3.grid(row=3, column=0, sticky="ew", pady=(12, 2))
        for c in range(3):
            frm_btns3.columnconfigure(c, weight=1)
        ttk.Button(frm_btns3, text="Generar y Validar SCTR CAS", command=self._ejecutar_sctr_cas).grid(
            row=0, column=0, sticky="ew", padx=(0, 4), ipady=6
        )
        ttk.Button(frm_btns3, text="Generar y Validar SCTR 276", command=self._ejecutar_sctr_276).grid(
            row=0, column=1, sticky="ew", padx=4, ipady=6
        )
        ttk.Button(frm_btns3, text="GENERAR AMBOS SCTR ONP", command=self._ejecutar_ambos_sctr).grid(
            row=0, column=2, sticky="ew", padx=(4, 0), ipady=6
        )

        # =====================================================================
        # PIE DE PAGINA INSTITUCIONAL Y CREDITOS (S.A.B.H.)
        # =====================================================================
        ttk.Separator(self, orient="horizontal").grid(row=2, column=0, sticky="ew", padx=15, pady=(6, 4))
        pie = ttk.Frame(self)
        pie.grid(row=3, column=0, sticky="ew", padx=15, pady=(2, 10))
        pie.columnconfigure(1, weight=1)

        if self.img_logo_inf:
            ttk.Label(pie, image=self.img_logo_inf).grid(row=0, column=0, padx=(0, 10), sticky="w")

        ttk.Label(
            pie,
            text="Red de Salud Junín — Unidad de Aplicativos Informáticos / RR.HH.",
            foreground="#333333",
            font=("Segoe UI", 9, "bold")
        ).grid(row=0, column=1, sticky="w")

        ttk.Label(
            pie,
            text="Desarrollado por: S.A.B.H.",
            foreground="#555555",
            font=("Segoe UI", 9, "italic")
        ).grid(row=0, column=2, sticky="e")

    def _fila_archivo(self, parent, fila, etiqueta, variable):
        ttk.Label(parent, text=etiqueta, width=20).grid(row=fila, column=0, sticky="w", pady=3)
        ttk.Entry(parent, textvariable=variable).grid(row=fila, column=1, padx=5, pady=3, sticky="ew")
        ttk.Button(
            parent,
            text="Buscar...",
            command=lambda v=variable: self._seleccionar_xls(v)
        ).grid(row=fila, column=2, pady=3)

    def _seleccionar_xls(self, variable):
        ruta = filedialog.askopenfilename(
            title="Seleccionar archivo DBF/XLS",
            filetypes=[("Archivos SIAF (*.XLS;*.DBF)", "*.xls *.XLS *.dbf *.DBF"), ("Todos", "*.*")]
        )
        if ruta:
            variable.set(ruta)

    def _elegir_salida(self):
        carpeta = filedialog.askdirectory(title="Seleccionar carpeta de salida")
        if carpeta:
            self.var_salida.set(carpeta)

    def _autodetectar_consiaf(self):
        carpeta = filedialog.askdirectory(title="Selecciona la carpeta donde están los archivos CONSIAF")
        if not carpeta:
            return
        archivos = {f.upper(): os.path.join(carpeta, f) for f in os.listdir(carpeta)}
        encontrados = []
        mapa = [
            ("CONSIAFRO1.XLS", self.var_ro1),
            ("CONSIAFRO2.XLS", self.var_ro2),
            ("CONSIAFRDR.XLS", self.var_rdr),
            ("CONSIAF.XLS", self.var_276),
        ]
        for nombre, var in mapa:
            if nombre in archivos:
                var.set(archivos[nombre])
                encontrados.append(nombre)

        self.var_salida.set(carpeta)
        msg = "Archivos CONSIAF detectados: " + str(len(encontrados)) + "/4\n" + "\n".join(encontrados)
        messagebox.showinfo("Detección completada", msg)

    def _autodetectar_terceros(self):
        carpeta = filedialog.askdirectory(title="Selecciona la carpeta donde están los archivos TERCEROS")
        if not carpeta:
            return
        archivos = {f.upper(): os.path.join(carpeta, f) for f in os.listdir(carpeta)}
        encontrados = []
        mapa = [
            ("TERCEROSRO1.XLS", self.var_ter_ro1),
            ("TERCEROSRO2.XLS", self.var_ter_ro2),
            ("TERCEROSRDR.XLS", self.var_ter_rdr),
            ("TERCEROS.XLS", self.var_ter_276),
        ]
        for nombre, var in mapa:
            if nombre in archivos:
                var.set(archivos[nombre])
                encontrados.append(nombre)

        self.var_salida.set(carpeta)
        msg = "Archivos TERCEROS detectados: " + str(len(encontrados)) + "/4\n" + "\n".join(encontrados)
        messagebox.showinfo("Detección completada", msg)

    # --- ACCIONES MODULO 1 ---
    def _ejecutar_solo_cas(self):
        ro1, ro2, rdr = self.var_ro1.get().strip(), self.var_ro2.get().strip(), self.var_rdr.get().strip()
        salida = self.var_salida.get().strip()
        if not all([os.path.isfile(ro1), os.path.isfile(ro2), os.path.isfile(rdr)]):
            messagebox.showerror("Faltan archivos CAS", "Verifica que CONSIAFRO1, CONSIAFRO2 y CONSIAFRDR existan.")
            return
        try:
            out_ro, out_rdr = procesar_cas_ro_y_rdr(
                dbf_ro1=ro1,
                dbf_ro2=ro2,
                dbf_rdr=rdr,
                plantilla_ro=ruta_recurso(os.path.join("plantillas", "PLANTILLA_RO.xlsx")),
                plantilla_rdr=ruta_recurso(os.path.join("plantillas", "PLANTILLA_RDR.xlsx")),
                carpeta_salida=salida,
                mes=self.var_mes.get(),
                anio=self.var_anio.get()
            )
            messagebox.showinfo("CAS Generado", f"Archivos creados:\n- {os.path.basename(out_ro)}\n- {os.path.basename(out_rdr)}")
        except Exception as e:
            messagebox.showerror("Error CAS", str(e))

    def _ejecutar_solo_276(self):
        f276 = self.var_276.get().strip()
        salida = self.var_salida.get().strip()
        if not os.path.isfile(f276):
            messagebox.showerror("Falta archivo 276", "Selecciona el archivo CONSIAF.XLS correspondiente a 276.")
            return
        try:
            out_276 = procesar_276(
                dbf_276=f276,
                plantilla_276=ruta_recurso(os.path.join("plantillas", "PLANTILLA_276.xlsx")),
                carpeta_salida=salida,
                mes=self.var_mes.get(),
                anio=self.var_anio.get()
            )
            messagebox.showinfo("276 Generado", f"Archivo creado:\n- {os.path.basename(out_276)}")
        except Exception as e:
            messagebox.showerror("Error 276", str(e))

    def _ejecutar_todo_consiaf(self):
        ro1, ro2, rdr = self.var_ro1.get().strip(), self.var_ro2.get().strip(), self.var_rdr.get().strip()
        f276 = self.var_276.get().strip()
        salida = self.var_salida.get().strip()
        generados = []
        try:
            if all([os.path.isfile(ro1), os.path.isfile(ro2), os.path.isfile(rdr)]):
                out_ro, out_rdr = procesar_cas_ro_y_rdr(
                    dbf_ro1=ro1,
                    dbf_ro2=ro2,
                    dbf_rdr=rdr,
                    plantilla_ro=ruta_recurso(os.path.join("plantillas", "PLANTILLA_RO.xlsx")),
                    plantilla_rdr=ruta_recurso(os.path.join("plantillas", "PLANTILLA_RDR.xlsx")),
                    carpeta_salida=salida,
                    mes=self.var_mes.get(),
                    anio=self.var_anio.get()
                )
                generados.extend([os.path.basename(out_ro), os.path.basename(out_rdr)])
            if os.path.isfile(f276):
                out_276 = procesar_276(
                    dbf_276=f276,
                    plantilla_276=ruta_recurso(os.path.join("plantillas", "PLANTILLA_276.xlsx")),
                    carpeta_salida=salida,
                    mes=self.var_mes.get(),
                    anio=self.var_anio.get()
                )
                generados.append(os.path.basename(out_276))

            if not generados:
                messagebox.showwarning("Sin archivos", "No se encontraron archivos válidos para procesar.")
            else:
                messagebox.showinfo("Proceso Completo", "Consolidados generados:\n\n" + "\n".join(f"- {g}" for g in generados))
        except Exception as e:
            messagebox.showerror("Error en proceso", str(e))

    # --- ACCIONES MODULO 2 ---
    def _ejecutar_terceros_cas(self):
        ro1, ro2, rdr = self.var_ter_ro1.get().strip(), self.var_ter_ro2.get().strip(), self.var_ter_rdr.get().strip()
        salida = self.var_salida.get().strip()
        if not any([os.path.isfile(ro1), os.path.isfile(ro2), os.path.isfile(rdr)]):
            messagebox.showerror("Faltan archivos", "Selecciona al menos un archivo TERCEROS de CAS (RO1, RO2 o RDR).")
            return
        try:
            outs = procesar_terceros_cas(
                dbf_ro1=ro1,
                dbf_ro2=ro2,
                dbf_rdr=rdr,
                plantilla_ro1=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_RO1.xlsx")),
                plantilla_ro2=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_RO2.xlsx")),
                plantilla_rdr=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_RDR.xlsx")),
                carpeta_salida=salida,
                mes=self.var_mes.get(),
                anio=self.var_anio.get()
            )
            messagebox.showinfo("Terceros CAS Generado", "Archivos creados:\n\n" + "\n".join(f"- {os.path.basename(o)}" for o in outs))
        except Exception as e:
            messagebox.showerror("Error Terceros CAS", str(e))

    def _ejecutar_terceros_276(self):
        f276 = self.var_ter_276.get().strip()
        salida = self.var_salida.get().strip()
        if not os.path.isfile(f276):
            messagebox.showerror("Falta archivo", "Selecciona el archivo TERCEROS.XLS correspondiente a 276.")
            return
        try:
            out = procesar_terceros_276(
                dbf_276=f276,
                plantilla_276=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_276.xlsx")),
                carpeta_salida=salida,
                mes=self.var_mes.get(),
                anio=self.var_anio.get()
            )
            messagebox.showinfo("Terceros 276 Generado", f"Archivo creado:\n- {os.path.basename(out)}")
        except Exception as e:
            messagebox.showerror("Error Terceros 276", str(e))

    def _ejecutar_todo_terceros(self):
        ro1, ro2, rdr = self.var_ter_ro1.get().strip(), self.var_ter_ro2.get().strip(), self.var_ter_rdr.get().strip()
        f276 = self.var_ter_276.get().strip()
        salida = self.var_salida.get().strip()
        generados = []
        try:
            if any([os.path.isfile(ro1), os.path.isfile(ro2), os.path.isfile(rdr)]):
                outs = procesar_terceros_cas(
                    dbf_ro1=ro1,
                    dbf_ro2=ro2,
                    dbf_rdr=rdr,
                    plantilla_ro1=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_RO1.xlsx")),
                    plantilla_ro2=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_RO2.xlsx")),
                    plantilla_rdr=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_RDR.xlsx")),
                    carpeta_salida=salida,
                    mes=self.var_mes.get(),
                    anio=self.var_anio.get()
                )
                generados.extend(os.path.basename(o) for o in outs)
            if os.path.isfile(f276):
                out = procesar_terceros_276(
                    dbf_276=f276,
                    plantilla_276=ruta_recurso(os.path.join("plantillas", "PLANTILLA_TERCEROS_276.xlsx")),
                    carpeta_salida=salida,
                    mes=self.var_mes.get(),
                    anio=self.var_anio.get()
                )
                generados.append(os.path.basename(out))

            if not generados:
                messagebox.showwarning("Sin archivos", "No se encontraron archivos válidos para procesar.")
            else:
                messagebox.showinfo("Proceso Completo", "Terceros generados:\n\n" + "\n".join(f"- {g}" for g in generados))
        except Exception as e:
            messagebox.showerror("Error en Terceros", str(e))

    # --- ACCIONES MODULO 3: SCTR ONP ---
    def _formatear_mensaje_sctr(self, nombre_archivo, res):
        if res["conforme"]:
            return (
                f"Archivo: {nombre_archivo}\n"
                f"Estado: Declaración CONFORME\n"
                f"{res['cantidad']} registro/s, planilla S/ {res['total_planilla']:,.2f}"
            )
        else:
            lineas_err = []
            if res["repetidos"] > 0:
                lineas_err.append(f"{res['repetidos']} duplicados DNI/CE")
            if res["sueldo_cero"] > 0:
                lineas_err.append(f"{res['sueldo_cero']} sueldos 0.00")
            if res["errores_formato"] > 0:
                lineas_err.append(f"{res['errores_formato']} errores formato")
            detalle_txt = "\n".join(res["detalles"])
            return (
                f"Archivo: {nombre_archivo}\n"
                f"Estado: OBSERVADO (celdas resaltadas en rojo)\n"
                + "\n".join(lineas_err)
                + (f"\n\nDetalle:\n{detalle_txt}" if detalle_txt else "")
            )

    def _ejecutar_sctr_cas(self):
        f_cas = self.var_sctr_cas.get().strip()
        salida = self.var_salida.get().strip()
        if not os.path.isfile(f_cas):
            messagebox.showerror("Falta archivo", "Selecciona el archivo SCTRONP.XLS correspondiente a CAS.")
            return
        try:
            out, res = procesar_sctronp(
                dbf_sctronp=f_cas,
                plantilla_sctronp=ruta_recurso(os.path.join("plantillas", "PLANTILLA_SCTRONP.xlsx")),
                carpeta_salida=salida,
                regimen_etiqueta="CAS",
                mes=self.var_mes.get(),
                anio=self.var_anio.get()
            )
            msg = self._formatear_mensaje_sctr(os.path.basename(out), res)
            if res["conforme"]:
                messagebox.showinfo("Mensaje OK - SCTR ONP CAS", msg)
            else:
                messagebox.showwarning("Mensaje ERROR - SCTR ONP CAS", msg)
        except Exception as e:
            messagebox.showerror("Error SCTR CAS", str(e))

    def _ejecutar_sctr_276(self):
        f_276 = self.var_sctr_276.get().strip()
        salida = self.var_salida.get().strip()
        if not os.path.isfile(f_276):
            messagebox.showerror("Falta archivo", "Selecciona el archivo SCTRONP.XLS correspondiente a 276.")
            return
        try:
            out, res = procesar_sctronp(
                dbf_sctronp=f_276,
                plantilla_sctronp=ruta_recurso(os.path.join("plantillas", "PLANTILLA_SCTRONP.xlsx")),
                carpeta_salida=salida,
                regimen_etiqueta="276",
                mes=self.var_mes.get(),
                anio=self.var_anio.get()
            )
            msg = self._formatear_mensaje_sctr(os.path.basename(out), res)
            if res["conforme"]:
                messagebox.showinfo("Mensaje OK - SCTR ONP 276", msg)
            else:
                messagebox.showwarning("Mensaje ERROR - SCTR ONP 276", msg)
        except Exception as e:
            messagebox.showerror("Error SCTR 276", str(e))

    def _ejecutar_ambos_sctr(self):
        f_cas = self.var_sctr_cas.get().strip()
        f_276 = self.var_sctr_276.get().strip()
        salida = self.var_salida.get().strip()
        mensajes = []
        hay_error = False
        try:
            if os.path.isfile(f_cas):
                out_c, res_c = procesar_sctronp(
                    dbf_sctronp=f_cas,
                    plantilla_sctronp=ruta_recurso(os.path.join("plantillas", "PLANTILLA_SCTRONP.xlsx")),
                    carpeta_salida=salida,
                    regimen_etiqueta="CAS",
                    mes=self.var_mes.get(),
                    anio=self.var_anio.get()
                )
                mensajes.append(self._formatear_mensaje_sctr(os.path.basename(out_c), res_c))
                if not res_c["conforme"]:
                    hay_error = True

            if os.path.isfile(f_276):
                out_2, res_2 = procesar_sctronp(
                    dbf_sctronp=f_276,
                    plantilla_sctronp=ruta_recurso(os.path.join("plantillas", "PLANTILLA_SCTRONP.xlsx")),
                    carpeta_salida=salida,
                    regimen_etiqueta="276",
                    mes=self.var_mes.get(),
                    anio=self.var_anio.get()
                )
                mensajes.append(self._formatear_mensaje_sctr(os.path.basename(out_2), res_2))
                if not res_2["conforme"]:
                    hay_error = True

            if not mensajes:
                messagebox.showwarning("Sin archivos", "Selecciona al menos un archivo SCTRONP.XLS (CAS o 276).")
            elif hay_error:
                messagebox.showwarning("Validación SCTR ONP con Observaciones", "\n\n" + ("-" * 45) + "\n\n".join(mensajes))
            else:
                messagebox.showinfo("Mensaje OK - SCTR ONP", "\n\n".join(mensajes))
        except Exception as e:
            messagebox.showerror("Error SCTR ONP", str(e))


if __name__ == "__main__":
    app = AppConsolidadoSIAF()
    app.mainloop()