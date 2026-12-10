"""
App de escritorio de los reportes de trazabilidad: aseo, alimentos y lavanderia.

Al abrirla se elige el informe en la barra lateral:

    - Aseo       -> hoja "Detalle de Entrega": limpieza por piso y servicio
    - Alimentos  -> hoja "Detalle de Entregas": entregas de comida por piso y tipo
    - Lavanderia -> "Pesaje ropa" (hoja mensual) o "CONTROL ROPA ENTREGADA"
      (tabla plana): prendas entregadas por area

Cada modulo muestra en pantalla TODO lo que luego queda en el Excel: el
resumen del mes, las tablas de detalle (por area, por persona, terminales,
prendas...) y el detalle registro por registro, sin necesidad de abrir nada.
En lavanderia, el desplegable "Mes" filtra todo el reporte (resumen,
pestanas, detalle y el Excel guardado) cuando el archivo trae varios meses,
como el CONTROL. El Excel se guarda solo cuando se aprieta "Guardar
Excel...", con el dialogo estandar de Windows.

    python app_aseo.py

Empaquetado como ejecutable (para entregarlo a otras personas, que no
necesitan Python instalado):

    pyinstaller --noconfirm --clean --onefile --windowed ^
        --name "Reportes de Trazabilidad" app_aseo.py

La logica de limpieza y de armado de cada reporte vive en reporte_aseo.py,
reporte_alimentos.py y reporte_lavanderia.py; aqui solo esta la interfaz.
"""

import os
import queue
import threading
from io import StringIO
from contextlib import redirect_stdout
from pathlib import Path

import pandas as pd
import tkinter as tk
import ttkbootstrap as ttk
from ttkbootstrap.constants import *
from ttkbootstrap.widgets import ScrolledText
from tkinter import filedialog, messagebox

import reporte_aseo as aseo
import reporte_alimentos as alimentos
import reporte_lavanderia as lavanderia

# ---------------------------------------------------------------------------
# APARIENCIA
# ---------------------------------------------------------------------------

TEMA = "litera"

# Paleta propia: el tema flatly da la base (botones, notebook, barras) y estos
# colores definen la identidad de la app. Ningun widget usa colores sueltos.
NAVY = "#16324F"
NAVY_CLARO = "#1F4E78"
NAVY_SUAVE = "#223E5B"
AZUL_TEXTO = "#9FB3CC"
FONDO = "#EDF0F5"
TARJETA = "#FFFFFF"
LINEA = "#D8DEE8"
TEXTO = "#1F2937"
MUTE = "#5B6572"
VERDE_OK = "#0E7C66"

ACENTO = {
    "aseo": "#0E7C66",
    "alimentos": "#C2410C",
    "lavanderia": "#1D4ED8",
}

# Para ttk la fuente va como tupla (familia, tamano, ...). En los tags del
# Treeview, en cambio, va como texto plano ("{Segoe UI} 10 bold").
FUENTE = ("Segoe UI", 10)
FUENTE_CHICA = ("Segoe UI", 9)
FUENTE_BOLD = ("Segoe UI", 10, "bold")
FUENTE_TITULO = ("Segoe UI", 15, "bold")
FUENTE_GRANDE = ("Segoe UI", 17, "bold")
FUENTE_TAG = "{Segoe UI} 9 bold"
FUENTE_MONO = ("Consolas", 9)

# Colores para los indicadores, segun los umbrales de cada modulo
COLOR_VERDE, COLOR_AMARILLO, COLOR_ROJO = "#006100", "#9C6500", "#9C0006"

# Cada seccion dice de que modulo saca las reglas, que hoja espera del Excel,
# sus tarjetas, las columnas del resumen y las tablas extra que se muestran
# en pantalla (las mismas que arma el Excel). Las tablas cuyo DataFrame trae
# columnas internas con prefijo "_" (p. ej. "_pct_num") se usan para colorear
# el % pero no se muestran.
SECCIONES = {
    "aseo": {
        "titulo": "Reporte de Aseo",
        "descripcion": "Limpieza por piso y servicio (UCI, salas, infusiones...)",
        "modulo": aseo,
        "boton": "Generar reporte de aseo",
        "boton_estilo": "success",
        "prefijo": "Reporte_Aseo",
        "etiqueta_grupo": "Piso / Servicio",
        "tarjetas": [
            ("Registros", "registros"),
            ("Tiempo total", "tiempo_total"),
            ("Tiempo promedio", "tiempo_promedio"),
            ("% Cumplimiento", "pct_cumplimiento"),
        ],
        "columnas_grupo": [
            ("registros", "Registros", 120),
            ("tiempo_total", "Tiempo total", 150),
            ("tiempo_promedio", "Tiempo promedio", 170),
            ("pct", "% Cumplimiento", 150),
        ],
        "tablas": [
            {"titulo": "Por área", "clave": "por_area", "pct_col": "% Cumplimiento"},
            {"titulo": "Por persona", "clave": "por_persona", "pct_col": "% Cumplimiento"},
            {"titulo": "Terminales por área", "clave": "terminales_por_area"},
            {"titulo": "Terminales por operaria", "clave": "terminales_por_operaria"},
        ],
    },
    "alimentos": {
        "titulo": "Reporte de Alimentos",
        "descripcion": "Entregas de comida por piso y tipo (desayuno, almuerzo...)",
        "modulo": alimentos,
        "boton": "Generar reporte de alimentos",
        "boton_estilo": "warning",
        "prefijo": "Reporte_Alimentos",
        "etiqueta_grupo": "Piso / Entrega",
        "tarjetas": [
            ("Entregas", "registros"),
            ("Cumple", "cumple"),
            ("No cumple", "no_cumple"),
            ("% Cumplimiento", "pct_cumplimiento"),
            ("Con novedad", "novedades"),
            ("% Novedad", "pct_noveldad"),
        ],
        "columnas_grupo": [
            ("cumple", "Cumple", 85),
            ("no_cumple", "No cumple", 95),
            ("pct", "% Cumplimiento", 125),
        ],
        "tablas": [
            {"titulo": "Por tipo de entrega", "clave": "tabla_por_entrega", "pct_col": "% Cumplimiento"},
            {"titulo": "Por persona", "clave": "por_persona", "pct_col": "% Cumplimiento"},
            {"titulo": "Por habitación", "clave": "por_habitacion", "pct_col": "% Cumplimiento"},
        ],
    },
    "lavanderia": {
        "titulo": "Reporte de Lavandería",
        "descripcion": "Prendas entregadas por área y tipo (sábanas, fundas, batas...)",
        "modulo": lavanderia,
        "boton": "Generar reporte de lavandería",
        "boton_estilo": "info",
        "prefijo": "Reporte_Lavanderia",
        "etiqueta_grupo": "Área",
        "etiqueta_resumen": "Resumen por área",
        "tarjetas": [
            ("Entregas", "registros"),
            ("Unidades", "unidades"),
            ("Peso total (kg)", "peso"),
            ("Áreas", "areas"),
            ("Tipos de prenda", "prendas"),
        ],
        "columnas_grupo": [
            ("unidades", "Unidades", 90),
            ("peso", "Peso (kg)", 100),
            ("prendas", "Tipos", 75),
            ("registros", "Entregas", 90),
        ],
        # El CONTROL trae varios meses en un solo archivo: el desplegable
        # "Mes" filtra resumen, pestañas, detalle y el Excel guardado.
        "filtro_mes": True,
        "tablas": [
            {"titulo": "Por mes", "clave": "por_mes"},
            {"titulo": "Por tipo de prenda", "clave": "por_prenda"},
            {"titulo": "Por responsable", "clave": "por_responsable"},
        ],
    },
}

ORDEN_MODULOS = ["aseo", "alimentos", "lavanderia"]

# Cuantas filas del detalle se cargan en la tabla de la ventana. Con miles de
# filas llenarla entera hace la app lenta al abrir; se carga un recorte y el
# Excel generado lleva TODO. Ajustar si hacen falta mas.
MAX_FILAS_DETALLE = 3000


def abrir_en_windows(ruta):
    """Abre un archivo o carpeta con la app predeterminada de Windows."""
    os.startfile(str(ruta))


def escritorio():
    """La carpeta del escritorio del usuario, para sugerirla al guardar."""
    return Path.home() / "Desktop"


def _configurar_estilos():
    """Estilos propios del Treeview: encabezado navy, filas con rayas y
    alto comodo. Se registran una sola vez al crear la ventana."""
    estilo = ttk.Style()
    estilo.configure(
        "Arbol.Treeview",
        background=TARJETA, fieldbackground=TARJETA, foreground=TEXTO,
        rowheight=30, font=("Segoe UI", 10), borderwidth=0,
    )
    estilo.configure(
        "Arbol.Treeview.Heading",
        background=NAVY_CLARO, foreground="#FFFFFF",
        font=("Segoe UI", 10, "bold"), relief="flat", padding=(8, 7),
    )
    estilo.map("Arbol.Treeview.Heading", background=[("active", "#2E75B6")])
    estilo.map("Arbol.Treeview", background=[("selected", "#DCE7F5")],
               foreground=[("selected", TEXTO)])

    # Estilo de notebook: pestañas claras con texto oscuro.
    estilo.configure(
        "Notebook", background=FONDO, borderwidth=0,
    )
    estilo.configure(
        "Notebook.Tab", background="#E4E9F2", foreground=NAVY,
        font=("Segoe UI", 10, "bold"), padding=[14, 8],
    )
    estilo.map("Notebook.Tab", background=[("selected", TARJETA)],
               foreground=[("selected", NAVY_CLARO)])


class SeccionInforme(tk.Frame):
    """El bloque completo de un tipo de reporte: elegir archivo, generar, barra
    de progreso, resumen, las mismas tablas del Excel y el detalle registro
    por registro, y guardado opcional del reporte.

    Cada instancia guarda su propio archivo, hoja, resumen y detalle, asi que
    los informes no se mezclan.
    """

    def __init__(self, padre, clave, config):
        acento = ACENTO[clave]
        super().__init__(padre, bg=FONDO)
        self.clave = clave
        self.config = config
        self.modulo = config["modulo"]
        self.acento = acento

        self.ruta_excel = None
        self.ruta_salida = None
        self.hoja_elegida = None
        self.resumen_actual = None
        self.df_actual = None
        # (anio, mes) elegido en el desplegable "Mes"; None = Todos.
        self.mes_filtro = None
        self._meses_mapa = {}
        self._exp_operaria = None
        self.procesando = False
        self.eventos = queue.Queue()

        self.tarjetas = {}
        self.titulo_mes = None
        self.tablas = {}
        self.tabla = None
        self.tabla_detalle = None
        self.boton_guardar = None
        self.boton_abrir = None
        self.boton_regargar = None
        self.log = None

        self.columnconfigure(0, weight=1)
        self.rowconfigure(5, weight=1)

        self._construir_encabezado()
        self._construir_selector()
        self._construir_panel_resultado()

    # -- encabezado del modulo -------------------------------------------

    def _construir_encabezado(self):
        paso = tk.Frame(self, bg=FONDO)
        paso.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        paso.columnconfigure(0, weight=1)

        titulo = tk.Label(
            paso, text=self.config["titulo"], font=("Segoe UI", 16, "bold"),
            fg=NAVY, bg=FONDO, anchor="w",
        )
        titulo.grid(row=0, column=0, sticky="w")
        tk.Label(
            paso, text=self.config["descripcion"], font=FUENTE_CHICA,
            fg=MUTE, bg=FONDO, anchor="w",
        ).grid(row=1, column=0, sticky="w", pady=(2, 6))
        tk.Frame(paso, bg=self.acento, height=3).grid(row=2, column=0, sticky="ew")

    # -- selector de archivo ----------------------------------------------

    def _construir_selector(self):
        caja = tk.Frame(self, bg=TARJETA, highlightbackground=LINEA,
                        highlightthickness=1, bd=0)
        caja.grid(row=1, column=0, sticky="ew")
        caja.columnconfigure(1, weight=1)

        tk.Label(caja, text="Archivo del mes", font=FUENTE_BOLD,
                 fg=NAVY, bg=TARJETA).grid(row=0, column=0, sticky="w",
                                            padx=(14, 10), pady=(12, 0))
        self.entrada_ruta = ttk.Entry(caja, font=FUENTE, state="readonly")
        self.entrada_ruta.grid(row=0, column=1, sticky="ew", pady=(12, 0))

        self.boton_buscar = ttk.Button(
            caja, text="Buscar...", bootstyle="secondary", command=self._elegir_archivo
        )
        self.boton_buscar.grid(row=0, column=2, padx=(8, 14), pady=(12, 0))

        tk.Label(caja, text="Hoja", font=FUENTE, fg=TEXTO,
                 bg=TARJETA).grid(row=1, column=0, sticky="w",
                                  padx=(14, 10), pady=(10, 12))
        self.combo_hoja = ttk.Combobox(caja, state="readonly", width=30, font=FUENTE)
        self.combo_hoja.grid(row=1, column=1, sticky="w", pady=(10, 12))

        # Solo las secciones con "filtro_mes" (lavanderia): el archivo CONTROL
        # trae varios meses y el desplegable filtra todo el reporte.
        if self.config.get("filtro_mes"):
            tk.Label(caja, text="Mes", font=FUENTE, fg=TEXTO,
                     bg=TARJETA).grid(row=2, column=0, sticky="w",
                                      padx=(14, 10), pady=(0, 12))
            self.combo_mes = ttk.Combobox(
                caja, state="disabled", width=30, font=FUENTE,
                values=["Todos los meses"],
            )
            self.combo_mes.set("Todos los meses")
            self.combo_mes.grid(row=2, column=1, sticky="w", pady=(0, 12))
            self.combo_mes.bind("<<ComboboxSelected>>", self._mes_cambiado)

        self.boton_generar = ttk.Button(
            caja, text=self.config["boton"], bootstyle=self.config["boton_estilo"],
            command=self._generar,
        )
        self.boton_generar.grid(row=1, column=2, sticky="e", padx=(8, 14),
                                pady=(10, 12))

        self.barra = ttk.Progressbar(self, bootstyle="info", mode="determinate", value=0)
        self.barra.grid(row=2, column=0, sticky="ew", pady=(12, 0))

        self.etiqueta_estado = tk.Label(
            self, text="●  Sin archivo elegido.", font=FUENTE_CHICA,
            fg=MUTE, bg=FONDO, anchor="w",
        )
        self.etiqueta_estado.grid(row=3, column=0, sticky="ew", pady=(6, 0))

    # -- elegir archivo -----------------------------------------------------

    def _elegir_archivo(self):
        inicial = self.ruta_excel.parent if self.ruta_excel else Path.cwd()
        ruta = filedialog.askopenfilename(
            parent=self,
            title=f"Elige el Excel del mes — {self.config['titulo']}",
            initialdir=str(inicial),
            filetypes=[("Archivos de Excel", "*.xlsx"), ("Todos los archivos", "*.*")],
        )
        if not ruta:
            return
        self.ruta_excel = Path(ruta)
        self.ruta_salida = None
        self.entrada_ruta.configure(state="normal")
        self.entrada_ruta.delete(0, "end")
        self.entrada_ruta.insert(0, str(self.ruta_excel))
        self.entrada_ruta.configure(state="readonly")
        self._cargar_hojas()

    def _cargar_hojas(self):
        """Lista las hojas del Excel para que se vea cual contiene el detalle."""
        try:
            hojas = pd.ExcelFile(self.ruta_excel).sheet_names
        except Exception as error:
            messagebox.showerror(
                "No se pudo abrir el archivo", f"{self.ruta_excel.name}\n\n{error}", parent=self
            )
            return

        self.combo_hoja["values"] = hojas
        por_defecto = self.modulo.HOJA_POR_DEFECTO
        if por_defecto in hojas:
            self.combo_hoja.set(por_defecto)
        elif hojas:
            self.combo_hoja.set(hojas[0])
        else:
            messagebox.showerror(
                "Archivo sin hojas", "El archivo no tiene ninguna hoja.", parent=self
            )
            return

        self.etiqueta_estado.configure(
            text=f"●  {len(hojas)} hoja(s) en el archivo. Listo para generar.",
            fg=VERDE_OK,
        )
        self._limpiar_resultado()

    def _limpiar_resultado(self):
        for etiqueta in self.tarjetas.values():
            etiqueta.configure(text="—")
        self.titulo_mes.configure(text=f"{self.config['titulo']} — sin datos cargados")
        for tabla in list(self.tablas.values()) + [self.tabla, self.tabla_detalle]:
            for fila in tabla.get_children():
                tabla.delete(fila)
        self.etiqueta_detalle.configure(text="")
        self.resumen_actual = None
        self.ruta_salida = None
        self.mes_filtro = None
        if getattr(self, "combo_mes", None) is not None:
            self._meses_mapa = {}
            self.combo_mes["values"] = ["Todos los meses"]
            self.combo_mes.set("Todos los meses")
            self.combo_mes.configure(state="disabled")
        if getattr(self, "panel_detalle_operaria", None) is not None:
            self.panel_detalle_operaria.grid_remove()
            self._exp_operaria = None
        self.boton_guardar.configure(state="disabled")
        self.boton_abrir.configure(state="disabled")

    def _llenar_combo_mes(self, periodos):
        """Llena el desplegable "Mes" con los meses presentes en el archivo.

        Se llama desde el hilo de eventos (no desde el hilo que procesa).
        """
        if getattr(self, "combo_mes", None) is None:
            return
        etiquetas = [f"{self.modulo.MESES_ES[p.month]} {p.year}" for p in periodos]
        self._meses_mapa = {
            etiqueta: (p.year, p.month) for etiqueta, p in zip(etiquetas, periodos)
        }
        valores = ["Todos los meses"] + etiquetas
        self.combo_mes["values"] = valores
        if self.combo_mes.get() not in valores:
            self.combo_mes.set("Todos los meses")

    def _mes_cambiado(self, _evento=None):
        """Cambia el mes del filtro: se vuelve a procesar el archivo ya filtrado.

        La pantalla, las pestañas y el Excel guardado muestran solo ese mes.
        """
        if self.procesando:
            return
        etiqueta = self.combo_mes.get()
        nuevo = self._meses_mapa.get(etiqueta)
        if nuevo == self.mes_filtro:
            return
        self.mes_filtro = nuevo
        if self.resumen_actual is None:
            # Todavia no se genero nada: el filtro se aplica en _generar.
            return
        self._generar()

    # -- generar ------------------------------------------------------------

    def _generar(self):
        if self.procesando:
            return
        if not self.ruta_excel or not self.ruta_excel.exists():
            messagebox.showwarning(
                "Falta el archivo", "Primero elige el Excel del mes.", parent=self
            )
            return

        hoja = self.combo_hoja.get()
        if not hoja:
            messagebox.showwarning(
                "Falta la hoja", "Elige la hoja que contiene el detalle.", parent=self
            )
            return

        self.hoja_elegida = hoja
        self.procesando = True
        self._bloquear(True)
        self.barra.configure(value=0)
        self.etiqueta_estado.configure(text="●  Procesando...", fg=MUTE)
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")
        self._log(f"Archivo: {self.ruta_excel.name}")
        self._log(f"Hoja: {hoja}")

        # El trabajo va en otro hilo: con miles de filas leer el Excel y armar
        # los resumenes se toma varios segundos y, si fuera en el hilo
        # principal, la ventana se congelaria.
        threading.Thread(target=self._procesar, args=(self.ruta_excel, hoja), daemon=True).start()

    def _procesar(self, ruta, hoja):
        """Corre en un hilo aparte. Habla con la interfaz por self.eventos.

        Acá solo se lee y se calculan los resumenes: NO se arma todavia el Excel,
        porque el detalle se puede ver en pantalla sin guardarlo. El .xlsx se
        construye despues, cuando se pide guardarlo.
        """
        captura = StringIO()
        try:
            with redirect_stdout(captura):
                self.eventos.put(("progreso", 25, "Leyendo el Excel..."))
                df = self.modulo.limpiar_datos(self.modulo.cargar_datos(ruta, hoja))

                # Los meses salen del archivo completo, antes de aplicar el
                # filtro del desplegable "Mes" (solo secciones con filtro_mes).
                if self.config.get("filtro_mes"):
                    periodos = sorted(df["Fecha"].dt.to_period("M").unique())
                    self.eventos.put(("meses", periodos))
                    if self.mes_filtro:
                        anio_f, mes_f = self.mes_filtro
                        print(f"Filtro: {self.modulo.MESES_ES[mes_f]} {anio_f}")
                        df = self.modulo.filtrar_mes(df, *self.mes_filtro)

                self.eventos.put(("progreso", 60, "Calculando el resumen del mes..."))
                resumen = self.modulo.calcular_resumen(df)

                self.eventos.put(("progreso", 85, "Preparando el detalle..."))
                detalle = self.modulo.tabla_detalle_registros(df)

            self.eventos.put(("progreso", 100, "Listo"))
            self.eventos.put(("fin", (resumen, detalle, df), captura.getvalue(), None))
        except SystemExit as error:
            # cargar_datos avisa con sys.exit; aca hay que traducirlo
            self.eventos.put(("fin", None, captura.getvalue(), str(error)))
        except Exception as error:
            self.eventos.put(
                ("fin", None, captura.getvalue(), f"{type(error).__name__}: {error}")
            )

    # -- comunicacion hilo -> interfaz -------------------------------------

    def iniciar_bombeo(self):
        """Arranca el muestreo de eventos. Se llama una sola vez por seccion."""
        self._rueda_interna()
        self.winfo_toplevel().after(100, self._revisar_eventos)

    def _rueda_interna(self):
        """La rueda debe mover la tabla o la pagina, nunca las dos (ver
        _rueda_interna). Se registra sobre todas las tablas del modulo y el
        log, que son los que tienen scroll propio."""
        widgets = [self.tabla, self.tabla_detalle, self.log]
        widgets.extend(self.tablas.values())
        _rueda_interna(widgets)

    def _revisar_eventos(self):
        """Va leyendo lo que deja el hilo de procesamiento. La interfaz nunca
        se toca desde ese hilo, solo este metodo la modifica."""
        try:
            while True:
                evento = self.eventos.get_nowait()
                if evento[0] == "progreso":
                    self.barra.configure(value=evento[1])
                    self.etiqueta_estado.configure(text="●  " + evento[2], fg=MUTE)
                elif evento[0] == "meses":
                    self._llenar_combo_mes(evento[1])
                elif evento[0] == "fin":
                    _, datos, texto, error = evento
                    self._terminar(datos, texto, error)
                elif evento[0] == "guardado":
                    _, final, texto, error = evento
                    self._al_guardar(final, texto, error)
        except queue.Empty:
            pass

        # Se vuelve a consultar en 100 ms. Si se olvida esta linea, el metodo
        # corre una sola vez: el hilo termina, deja los eventos en la cola y
        # la ventana se queda pegada mostrando "Procesando..." para siempre.
        self.winfo_toplevel().after(100, self._revisar_eventos)

    def _terminar(self, datos, texto, error):
        self.procesando = False
        for linea in texto.splitlines():
            self._log(linea)

        if error:
            self._bloquear(False)
            self.barra.configure(value=0)
            self.etiqueta_estado.configure(text="●  No se pudo procesar el archivo.", fg=COLOR_ROJO)
            self._log(f"ERROR: {error}")
            messagebox.showerror("No se pudo procesar el archivo", error, parent=self)
            return

        resumen, detalle, df = datos
        self.df_actual = df
        # _poblar deja self.resumen_actual listo, asi que va antes de
        # _bloquear: es lo que habilita el boton de guardar el Excel.
        self._poblar(resumen, detalle)
        if resumen.get("aviso_terminales"):
            self._log(f"AVISO: {resumen['aviso_terminales']}")
        self._bloquear(False)
        self.etiqueta_estado.configure(
            text=f"●  Listo: {len(resumen['grupos'])} grupos, "
                 f"{int(resumen['global']['registros']):,} registros. "
                 "El Excel es opcional, se guarda con el boton de abajo.",
            fg=VERDE_OK,
        )

    def _log(self, texto):
        self.log.configure(state="normal")
        self.log.insert("end", texto.rstrip() + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _bloquear(self, procesando):
        estado = "disabled" if procesando else "normal"
        self.boton_buscar.configure(state=estado)
        self.boton_generar.configure(state=estado)
        if getattr(self, "combo_mes", None) is not None:
            # Mientras se procesa no se puede cambiar el mes: el resultado
            # que se esta armando corresponde al filtro vigente.
            self.combo_mes.configure(state="disabled" if procesando else "readonly")
        # "Procesar de nuevo" reusa el archivo ya elegido, que es lo que mas se
        # repite al revisar un mes.
        self.boton_regargar.configure(state="normal" if (not procesando and self.ruta_excel) else "disabled")
        puede_guardar = (not procesando) and self.resumen_actual is not None
        self.boton_guardar.configure(state="normal" if puede_guardar else "disabled")
        puede_abrir = (not procesando) and self.ruta_salida and self.ruta_salida.exists()
        self.boton_abrir.configure(state="normal" if puede_abrir else "disabled")

    # -- guardar el Excel donde la persona quiera ---------------------------

    def _guardar_excel(self):
        if self.procesando or self.resumen_actual is None:
            return

        sugerencia = escritorio() / self._nombre_sugerido()
        ruta = filedialog.asksaveasfilename(
            parent=self,
            title="Guardar el reporte de Excel",
            initialdir=str(sugerencia.parent),
            initialfile=sugerencia.name,
            defaultextension=".xlsx",
            filetypes=[("Archivos de Excel", "*.xlsx")],
        )
        if not ruta:
            return

        destino = Path(ruta)
        self._bloquear(True)
        self.barra.configure(value=0)
        self.etiqueta_estado.configure(text="●  Armando el Excel...", fg=MUTE)
        # mes_filtro viaja como argumento: el hilo no debe leer estado que
        # podria cambiar mientras arma el libro.
        threading.Thread(
            target=self._guardar_en_hilo, args=(destino, self.mes_filtro),
            daemon=True,
        ).start()

    def _guardar_en_hilo(self, destino, mes_filtro):
        """Construye el Excel y lo guarda. Va en un hilo aparte porque armar el
        libro con miles de filas toma varios segundos."""
        captura = StringIO()
        try:
            with redirect_stdout(captura):
                self.eventos.put(("progreso", 30, "Armando el reporte de Excel..."))
                df = self.modulo.limpiar_datos(self.modulo.cargar_datos(self.ruta_excel, self.hoja_elegida))
                if mes_filtro:
                    df = self.modulo.filtrar_mes(df, *mes_filtro)
                libro = self.modulo.construir_reporte(df, self.ruta_excel)

                self.eventos.put(("progreso", 85, "Guardando el Excel..."))
                final = self.modulo.guardar(libro, destino)

            self.eventos.put(("progreso", 100, "Listo"))
            self.eventos.put(("guardado", final, captura.getvalue(), None))
        except SystemExit as error:
            self.eventos.put(("guardado", None, captura.getvalue(), str(error)))
        except Exception as error:
            self.eventos.put(
                ("guardado", None, captura.getvalue(), f"{type(error).__name__}: {error}")
            )

    def _al_guardar(self, final, texto, error):
        for linea in texto.splitlines():
            self._log(linea)

        if error:
            self._bloquear(False)
            self.barra.configure(value=0)
            self.etiqueta_estado.configure(text="●  No se pudo guardar el Excel.", fg=COLOR_ROJO)
            self._log(f"ERROR: {error}")
            messagebox.showerror("No se pudo guardar el Excel", error, parent=self)
            return

        self.ruta_salida = final
        self._bloquear(False)
        self.etiqueta_estado.configure(text=f"●  Excel guardado en: {final}", fg=VERDE_OK)
        self.boton_abrir.configure(state="normal")
        self._log(f"Excel guardado en: {final}")

    def _abrir_excel(self):
        if self.ruta_salida and self.ruta_salida.exists():
            abrir_en_windows(self.ruta_salida)

    # -- panel de resultado -------------------------------------------------

    def _nombre_sugerido(self):
        resumen = self.resumen_actual
        return f"{self.config['prefijo']}_{resumen['anio']}-{resumen['mes']:02d}.xlsx"

    def _construir_panel_resultado(self):
        self.resumen_actual = None
        marco = tk.Frame(self, bg=FONDO)
        marco.grid(row=5, column=0, sticky="nsew", pady=(12, 0))
        marco.columnconfigure(0, weight=1)
        marco.rowconfigure(2, weight=1)

        self.titulo_mes = tk.Label(
            marco, text="Sin datos cargados", font=FUENTE_TITULO,
            fg=NAVY, bg=FONDO, anchor="w",
        )
        self.titulo_mes.grid(row=0, column=0, sticky="w", pady=(0, 8))

        fila_tarjetas = tk.Frame(marco, bg=FONDO)
        fila_tarjetas.grid(row=1, column=0, sticky="ew")
        for col, (titulo, clave) in enumerate(self.config["tarjetas"]):
            fila_tarjetas.columnconfigure(col, weight=1, uniform="t")
            caja = tk.Frame(fila_tarjetas, bg=TARJETA, highlightbackground=LINEA,
                            highlightthickness=1, bd=0)
            caja.grid(row=0, column=col, sticky="ew", padx=(0 if col == 0 else 8, 0))
            tk.Frame(caja, bg=self.acento, height=4).pack(fill="x")
            cuerpo = tk.Frame(caja, bg=TARJETA, padx=14, pady=12)
            cuerpo.pack(fill="both", expand=True)
            tk.Label(cuerpo, text=titulo.upper(), font=("Segoe UI", 8, "bold"),
                     fg=MUTE, bg=TARJETA).pack(anchor="w")
            valor = tk.Label(cuerpo, text="—", font=("Segoe UI", 20, "bold"),
                             fg=NAVY_CLARO, bg=TARJETA)
            valor.pack(anchor="w", pady=(6, 0))
            self.tarjetas[clave] = valor

        # Pestanas: el resumen primero y, despues, las mismas tablas que
        # aparecen en el Excel; al final el detalle registro por registro.
        pestanas = ttk.Notebook(marco)
        pestanas.grid(row=2, column=0, sticky="nsew", pady=(10, 0))
        marco.rowconfigure(2, weight=1)
        self._construir_pestanas(pestanas)

        self.log = ScrolledText(
            marco, height=2, autohide=True, state="disabled",
            font=FUENTE_MONO, borderwidth=1, relief="solid",
        )
        self.log.grid(row=3, column=0, sticky="ew", pady=(8, 2))

        botones = tk.Frame(marco, bg=FONDO)
        botones.grid(row=4, column=0, sticky="ew", pady=(6, 0))

        self.boton_guardar = ttk.Button(
            botones, text="Guardar Excel...", bootstyle="primary",
            command=self._guardar_excel, state="disabled",
        )
        self.boton_guardar.pack(side="left")

        self.boton_abrir = ttk.Button(
            botones, text="Abrir Excel guardado", bootstyle="secondary-outline",
            command=self._abrir_excel, state="disabled",
        )
        self.boton_abrir.pack(side="left", padx=(8, 0))

        # Boton de recarga: permite volver a generar sin volver a elegir el
        # archivo a mano, que es lo que mas se repite al revisar un mes.
        self.boton_regargar = ttk.Button(
            botones, text="Procesar de nuevo", bootstyle="secondary-outline",
            command=self._generar, state="disabled",
        )
        self.boton_regargar.pack(side="right")

    def _construir_pestanas(self, padre):
        marco_resumen = tk.Frame(padre, bg=FONDO)
        padre.add(marco_resumen, text=self.config.get("etiqueta_resumen", "Resumen por piso"))
        marco_resumen.columnconfigure(0, weight=1)
        marco_resumen.rowconfigure(0, weight=1)
        self.tabla = self._nueva_tabla(marco_resumen, altura=8)
        for espec in self.config.get("tablas", []):
            marco = tk.Frame(padre, bg=FONDO)
            padre.add(marco, text=espec["titulo"])
            marco.columnconfigure(0, weight=1)
            marco.rowconfigure(0, weight=1)
            tabla = self._nueva_tabla(marco, altura=8)
            self.tablas[espec["clave"]] = tabla
            if espec["clave"] == "terminales_por_operaria":
                self._instalar_panel_operaria(marco, tabla)

        marco_detalle = tk.Frame(padre, bg=FONDO)
        padre.add(marco_detalle, text="Detalle de registros")
        marco_detalle.columnconfigure(0, weight=1)
        marco_detalle.rowconfigure(1, weight=1)
        self.etiqueta_detalle = tk.Label(
            marco_detalle, text="", font=FUENTE_CHICA, fg=MUTE, bg=FONDO, anchor="w"
        )
        self.etiqueta_detalle.grid(row=0, column=0, sticky="w", pady=(6, 6), padx=2)
        self.tabla_detalle = self._nueva_tabla(marco_detalle, altura=8, fila=1)

    def _nueva_tabla(self, padre, altura=6, fila=0):
        tabla = ttk.Treeview(
            padre, columns=[], show="headings", height=altura, style="Arbol.Treeview",
        )
        tabla.tag_configure("verde", foreground=COLOR_VERDE)
        tabla.tag_configure("amarillo", foreground=COLOR_AMARILLO)
        tabla.tag_configure("rojo", foreground=COLOR_ROJO)
        tabla.tag_configure("total", font=FUENTE_TAG, background="#E4E9F2")
        tabla.tag_configure("par", background="#F5F8FD")

        scroll_v = ttk.Scrollbar(padre, orient="vertical", command=tabla.yview)
        scroll_h = ttk.Scrollbar(padre, orient="horizontal", command=tabla.xview)
        tabla.configure(yscrollcommand=scroll_v.set, xscrollcommand=scroll_h.set)
        tabla.grid(row=fila, column=0, sticky="nsew")
        scroll_v.grid(row=fila, column=1, sticky="ns")
        scroll_h.grid(row=fila + 1, column=0, sticky="ew")
        padre.columnconfigure(0, weight=1)
        padre.rowconfigure(fila, weight=1)
        return tabla

    def _instalar_panel_operaria(self, padre, tabla):
        """Panel debajo de 'Terminales por operaria' que se despliega al
        hacer clic en una operaria, mostrando donde hizo cada tarea terminal."""
        panel = tk.Frame(padre, bg=TARJETA, highlightbackground=LINEA,
                         highlightthickness=1, bd=0)
        panel.grid(row=1, column=0, sticky="ew", pady=(6, 0))
        panel.grid_remove()
        panel.columnconfigure(0, weight=1)
        panel.columnconfigure(1, weight=1)

        tk.Label(panel, text="Terminales ejecutadas por:", font=FUENTE_CHICA,
                 fg=MUTE, bg=TARJETA).grid(row=0, column=0, sticky="w",
                                           padx=10, pady=(6, 2))
        etiqueta = tk.Label(panel, text="", font=FUENTE_BOLD, fg=self.acento,
                            bg=TARJETA)
        etiqueta.grid(row=0, column=1, sticky="w", padx=(6, 10), pady=(6, 2))

        detalle = self._nueva_tabla(panel, altura=7, fila=1)
        self.panel_detalle_operaria = panel
        self.etiqueta_detalle_operaria = etiqueta
        self.tabla_detalle_operaria = detalle
        tabla.bind("<ButtonRelease-1>",
                   lambda e: self._click_tabla_operaria(e, tabla))

    def _click_tabla_operaria(self, evento, tabla):
        """Despliega/oculta el detalle de terminales de la operaria clickeada."""
        if tabla.identify_region(evento.x, evento.y) != "cell":
            return
        fila = tabla.identify_row(evento.y)
        if not fila:
            return
        valores = tabla.item(fila, "values")
        if not valores or len(valores) < 2:
            return
        nombre = valores[0]
        clave_norm = self.modulo._normalizar_para_comparar(nombre)
        mismo = (self._exp_operaria == clave_norm and
                 self.panel_detalle_operaria.winfo_viewable())
        if mismo:
            self.panel_detalle_operaria.grid_remove()
            self._exp_operaria = None
            return
        if self.resumen_actual is None or self.df_actual is None:
            return
        detalle = self.modulo.detalle_terminales_por_operaria(
            self.df_actual, clave_norm)
        self._rellenar_panel_operaria(nombre, detalle)

    def _rellenar_panel_operaria(self, nombre, detalle):
        for fila in self.tabla_detalle_operaria.get_children():
            self.tabla_detalle_operaria.delete(fila)
        self._configurar_columnas(
            self.tabla_detalle_operaria, detalle, ancho_max_primera=420)
        self.etiqueta_detalle_operaria.configure(text=nombre)
        for i, (_, fila) in enumerate(detalle.iterrows()):
            valores = [_texto(self._formatear_celda(v)) for v in fila]
            tags = ("par",) if i % 2 == 1 else ()
            self.tabla_detalle_operaria.insert(
                "", "end", values=valores, tags=tags)
        self.panel_detalle_operaria.grid(row=1, column=0, sticky="ew",
                                         pady=(6, 0))
        self._exp_operaria = self.modulo._normalizar_para_comparar(nombre)

    # -- llenado de las tablas ---------------------------------------------

    def _configurar_columnas(self, tabla, df, ancho_max_primera=480):
        """Define columnas y anchos segun los datos. Los anchos van en pixeles
        (el Treeview no acepta "anchos en caracteres"): cada carácter ocupa
        aprox. 7 px con la fuente actual. La primera columna se estira; el
        resto queda centrado con un ancho comodo para leer sin arrastrar.
        Si el contenido no cabe, la barra horizontal permite desplazarse."""
        PX_POR_CAR = 9
        claves = [_clave_columna(col) for col in df.columns]
        tabla.configure(columns=claves)
        for col, clave in zip(df.columns, claves):
            datos = int(df[col].astype(str).str.len().max() or 0)
            largo = max(datos, len(str(col)))
            ancho = largo * PX_POR_CAR + 26
            if col == df.columns[0]:
                tabla.heading(clave, text=str(col))
                tabla.column(clave, width=max(190, min(ancho_max_primera, ancho)),
                             minwidth=140, anchor="w", stretch=True)
            else:
                tabla.heading(clave, text=str(col))
                tabla.column(clave, width=max(110, min(360, ancho)),
                             minwidth=90, anchor="center", stretch=False)
        return claves

    def _valor_tarjeta(self, clave, stats):
        """Como se ve cada tarjeta. Los numeros van con separador de miles;
        el % se formatea segun el modulo (pct_noveldad tiene su propio
        formateador)."""
        if clave in ("pct_cumplimiento", "pct_noveldad"):
            formatear = (
                self.modulo.formatear_pct if clave == "pct_cumplimiento"
                else getattr(self.modulo, "formatear_pct_noveldad", self.modulo.formatear_pct)
            )
            return formatear(stats[clave])
        if isinstance(stats[clave], str):
            return stats[clave]
        return f"{int(stats[clave]):,}"

    def _valor_columna_grupo(self, clave, stats):
        if clave == "pct":
            return self.modulo.formatear_pct(stats["pct_cumplimiento"])
        if isinstance(stats[clave], str):
            return stats[clave]
        return f"{int(stats[clave]):,}"

    def _color_pct(self, pct):
        if pct is None or pd.isna(pct):
            return ""
        if pct >= self.modulo.UMBRAL_VERDE:
            return "verde"
        if pct >= self.modulo.UMBRAL_AMARILLO:
            return "amarillo"
        return "rojo"

    def _poblar(self, resumen, detalle):
        self.resumen_actual = resumen

        for clave, etiqueta in self.tarjetas.items():
            etiqueta.configure(text=self._valor_tarjeta(clave, resumen["global"]))

        mes_texto = self.modulo.MESES_ES[resumen["mes"]]
        # Lavanderia puede cubrir varios meses en un solo archivo (el CONTROL);
        # en ese caso se muestra el rango completo junto al mes con mas datos.
        rango = resumen.get("rango_fechas")
        if rango:
            texto_titulo = f"{mes_texto} {resumen['anio']} ({rango}) — resumen del periodo"
        else:
            texto_titulo = f"{mes_texto} {resumen['anio']} — resumen del mes"
        self.titulo_mes.configure(text=texto_titulo)

        # Resumen por grupo (piso/entrega/area), de mas a menos registros.
        for fila in self.tabla.get_children():
            self.tabla.delete(fila)

        filas = sorted(
            resumen["grupos"],
            key=lambda g: resumen["stats_por_grupo"][(g[0], g[1])]["registros"],
            reverse=True,
        )
        columnas_visibles = ["grupo"] + [c[0] for c in self.config["columnas_grupo"]]
        claves = [_clave_columna(c) for c in columnas_visibles]
        self.tabla.configure(columns=claves)
        for clave, (_, titulo, ancho) in zip(claves, [(None, self.config["etiqueta_grupo"], 300)] + self.config["columnas_grupo"]):
            self.tabla.heading(clave, text=titulo)
            self.tabla.column(clave, width=ancho, minwidth=70,
                              anchor="w" if clave == claves[0] else "center",
                              stretch=(clave == claves[0]))

        claves_columnas = [c[0] for c in self.config["columnas_grupo"]]
        for i, (piso, grupo, titulo, _) in enumerate(filas):
            stats = resumen["stats_por_grupo"][(piso, grupo)]
            etiquetas = []
            if "pct_cumplimiento" in stats:
                color = self._color_pct(stats["pct_cumplimiento"])
                if color:
                    etiquetas.append(color)
            if i % 2 == 1:
                etiquetas.append("par")
            self.tabla.insert(
                "", "end",
                values=[titulo] + [self._valor_columna_grupo(c, stats) for c in claves_columnas],
                tags=etiquetas,
            )

        g = resumen["global"]
        self.tabla.insert(
            "", "end",
            values=["TOTAL DEL MES"] + [self._valor_columna_grupo(c, g) for c in claves_columnas],
            tags=("total",),
        )

        for espec in self.config.get("tablas", []):
            self._poblar_tabla_extra(espec, resumen.get(espec["clave"]))

        self._poblar_detalle(detalle)

    def _poblar_tabla_extra(self, espec, tabla_df):
        """Llena una de las tablas adicionales (las mismas que arma el Excel).
        Las columnas internas con prefijo "_" no se muestran."""
        tabla = self.tablas[espec["clave"]]
        for fila in tabla.get_children():
            tabla.delete(fila)
        if tabla_df is None or len(tabla_df) == 0:
            claves = self._configurar_columnas(tabla, pd.DataFrame({espec.get("titulo", "—"): []}))
            return

        internas = [c for c in tabla_df.columns if str(c).startswith("_")]
        visibles = [c for c in tabla_df.columns if c not in internas]
        datos = tabla_df[visibles]

        pct_col = espec.get("pct_col")
        pct_num = tabla_df["_pct_num"] if "_pct_num" in tabla_df.columns else None

        claves = self._configurar_columnas(tabla, datos)
        for i, (_, fila) in enumerate(datos.iterrows()):
            valores = [_texto(self._formatear_celda(valor)) for valor in fila]
            etiquetas = []
            if pct_num is not None and pct_col:
                color = self._color_pct(pct_num.iloc[i])
                if color:
                    etiquetas.append(color)
            if i % 2 == 1:
                etiquetas.append("par")
            tabla.insert("", "end", values=valores, tags=etiquetas)

    def _formatear_celda(self, valor):
        if valor is None or (isinstance(valor, float) and pd.isna(valor)):
            return ""
        if isinstance(valor, bool):
            return str(valor)
        if isinstance(valor, int):
            return f"{valor:,}"
        if isinstance(valor, float):
            if valor.is_integer():
                return f"{int(valor):,}"
            return f"{valor:,.1f}"
        return valor

    def _poblar_detalle(self, detalle):
        # Antes de cambiar la lista de columnas hay que borrar las filas: si no,
        # quedan celdas huerfanas de las columnas del archivo anterior.
        for fila in self.tabla_detalle.get_children():
            self.tabla_detalle.delete(fila)

        total = len(detalle)
        mostrar = min(total, MAX_FILAS_DETALLE)
        recorte = detalle.head(mostrar)

        self._configurar_columnas(self.tabla_detalle, recorte, ancho_max_primera=420)

        for i, (_, fila) in enumerate(recorte.iterrows()):
            etiquetas = ("par",) if i % 2 == 1 else ()
            self.tabla_detalle.insert(
                "", "end", values=[_texto(valor) for valor in fila], tags=etiquetas,
            )

        if total > mostrar:
            self.etiqueta_detalle.configure(
                text=f"Pantalla: {mostrar:,} de {total:,} registros. "
                     f"El Excel guardado lleva los {total:,} completos."
            )
        else:
            self.etiqueta_detalle.configure(text=f"{total:,} registros (todos). Usa los encabezados para ubicarte; el Excel tiene autofiltro.")


def _clave_columna(nombre):
    """Treeview no acepta tildes ni espacios en el nombre interno de una
    columna, asi que se genera una clave corta y el titulo va aparte."""
    clave = "".join(c for c in str(nombre) if c.isalnum())
    return clave or "col"


def _rueda_interna(widgets):
    """Hace que la rueda del raton mueva una sola cosa a la vez.

    El problema: la tabla de detalle tiene 3.000 filas y la de resumen 18. Si las
    dos tuvieran el mismo manejador de rueda, al pasar sobre el detalle se
    desplazaria la tabla equivocada y ademas la pagina, y la hoja "rebotaria"
    sin dejar leer nada.

    Aqui cada widget se enlaza por separado, de modo que se sabe exactamente
    cual esta bajo el puntero. Si ese widget todavia tiene contenido hacia ese
    lado, se mueve el y el evento se corta para que la pagina no se mueva. Si ya
    llego al extremo, el evento sigue y entonces si scrollea la pagina.
    """
    for widget in widgets:
        # Un tag por widget, no uno comun: si comparten tag, los manejadores de
        # los tres se disparan en el mismo evento y el primero que responde
        # "break" se lleva el evento, moviendo la tabla que no estaba bajo el
        # raton. Con tag propio cada uno sabe cual es su tabla.
        tag = f"SabanaRueda{id(widget):x}"

        def al_girar(evento, objetivo=widget):
            if evento.num in ("4", "5", 4, 5):
                return  # boton central del raton
            try:
                cantidad = -int(round(evento.delta / 120))
            except (AttributeError, TypeError, ValueError):
                return
            if not cantidad:
                return

            # Shift + rueda desplaza horizontalmente (columnas anchas).
            if evento.state & 0x0001:
                objetivo.xview_scroll(cantidad, "units")
                return "break"

            primero, ultimo = objetivo.yview()
            if not (ultimo - primero < 0.999):
                return  # no hay nada que desplazar: que scrollee la pagina
            if (cantidad < 0 and primero <= 0.0) or (cantidad > 0 and ultimo >= 1.0):
                return  # ya esta en el extremo: que scrollee la pagina

            objetivo.yview_scroll(cantidad, "units")
            return "break"

        widget.bind_class(tag, "<MouseWheel>", al_girar, "+")
        # El tag va al principio para que se ejecute antes que el del Treeview.
        widget.bindtags((tag,) + tuple(widget.bindtags()))

    return True


def _texto(valor):
    if valor is None:
        return ""
    try:
        if pd.isna(valor):
            return ""
    except (TypeError, ValueError):
        pass
    return str(valor)


class App:
    """Ventana principal: barra lateral con los tres informes y el area de
    trabajo a la derecha. Las secciones se muestran una a la vez; todas
    conservan su estado al cambiar de pestaña."""

    def __init__(self, ventana):
        self.ventana = ventana
        self.ventana.title("Reportes de Trazabilidad — Aseo, Alimentos y Lavandería")
        self.ventana.configure(bg=FONDO)
        _configurar_estilos()

        self.secciones = {}
        self._construir_widgets()

        # Cada seccion mantiene su propio bombeo de eventos (ver
        # SeccionInforme._revisar_eventos).
        for seccion in self.secciones.values():
            seccion.iniciar_bombeo()

        self._mostrar("aseo")

    # -- barra lateral ------------------------------------------------------

    def _construir_widgets(self):
        self.ventana.columnconfigure(1, weight=1)
        self.ventana.rowconfigure(0, weight=1)

        lateral = tk.Frame(self.ventana, bg=NAVY, width=250)
        lateral.grid(row=0, column=0, sticky="nsw")
        lateral.grid_propagate(False)
        lateral.columnconfigure(0, weight=1)
        lateral.rowconfigure(3, weight=1)

        marca = tk.Frame(lateral, bg=NAVY, padx=20, pady=22)
        marca.grid(row=0, column=0, sticky="ew")
        tk.Label(marca, text="REPORTES", font=("Segoe UI", 9, "bold"),
                 fg=AZUL_TEXTO, bg=NAVY, anchor="w").pack(anchor="w")
        tk.Label(marca, text="Trazabilidad", font=("Segoe UI", 22, "bold"),
                 fg="#FFFFFF", bg=NAVY, anchor="w").pack(anchor="w", pady=(2, 0))
        tk.Label(marca, text="Aseo · Alimentos · Lavandería",
                 font=FUENTE_CHICA, fg=AZUL_TEXTO, bg=NAVY,
                 anchor="w").pack(anchor="w", pady=(2, 0))

        tk.Frame(lateral, bg=NAVY_SUAVE, height=1).grid(row=1, column=0, sticky="ew", padx=20)

        nav = tk.Frame(lateral, bg=NAVY, padx=12, pady=14)
        nav.grid(row=2, column=0, sticky="ew")
        nav.columnconfigure(0, weight=1)

        self._botones_nav = {}
        descripciones = {
            "aseo": "Limpieza por piso y servicio",
            "alimentos": "Entregas de comida por piso",
            "lavanderia": "Prendas entregadas por área",
        }
        nombres = {"aseo": "Aseo", "alimentos": "Alimentos", "lavanderia": "Lavandería"}
        for fila, clave in enumerate(ORDEN_MODULOS):
            self._botones_nav[clave] = self._crear_item_nav(
                nav, fila, clave, nombres[clave], descripciones[clave],
            )

        pie = tk.Frame(lateral, bg=NAVY, padx=20)
        pie.grid(row=4, column=0, sticky="sew", pady=(0, 18))
        tk.Frame(pie, bg=NAVY_SUAVE, height=1).pack(fill="x", pady=(0, 10))
        tk.Label(pie, text="Procesamiento local.\nLos datos no salen del equipo.",
                 font=("Segoe UI", 8), fg=AZUL_TEXTO, bg=NAVY,
                 justify="left", anchor="w").pack(anchor="w")

        self.contenedor = tk.Frame(self.ventana, bg=FONDO, padx=18, pady=14)
        self.contenedor.grid(row=0, column=1, sticky="nsew")
        self.contenedor.columnconfigure(0, weight=1)
        self.contenedor.rowconfigure(0, weight=1)

        for clave in ORDEN_MODULOS:
            seccion = SeccionInforme(self.contenedor, clave, SECCIONES[clave])
            seccion.grid(row=0, column=0, sticky="nsew")
            self.secciones[clave] = seccion

        self.ventana.geometry("1280x860")
        self.ventana.minsize(1080, 640)

    def _crear_item_nav(self, padre, fila, clave, nombre, descripcion):
        item = tk.Frame(padre, bg=NAVY, cursor="hand2")
        item.grid(row=fila, column=0, sticky="ew", pady=3)
        item.columnconfigure(1, weight=1)

        barra = tk.Frame(item, bg=NAVY, width=4)
        barra.grid(row=0, column=0, rowspan=2, sticky="ns")

        titulo = tk.Label(item, text=nombre, font=("Segoe UI", 11, "bold"),
                          fg="#FFFFFF", bg=NAVY, anchor="w", padx=12, pady=2)
        titulo.grid(row=0, column=1, sticky="ew", pady=(8, 0))
        detalle = tk.Label(item, text=descripcion, font=("Segoe UI", 8),
                           fg=AZUL_TEXTO, bg=NAVY, anchor="w", padx=12, pady=0)
        detalle.grid(row=1, column=1, sticky="ew", pady=(0, 8))

        def seleccionar(_evento=None, c=clave):
            self._mostrar(c)

        for widget in (item, barra, titulo, detalle):
            widget.bind("<Button-1>", seleccionar)
            widget.bind("<Enter>", lambda e, i=item, t=titulo, d=detalle: self._hover_nav(i, t, d, True))
            widget.bind("<Leave>", lambda e, i=item, t=titulo, d=detalle: self._hover_nav(i, t, d, False))

        return {"item": item, "barra": barra, "titulo": titulo, "detalle": detalle}

    def _hover_nav(self, item, titulo, detalle, entrando):
        actual = getattr(self, "_modulo_activo", None)
        clave = next((c for c, w in self._botones_nav.items() if w["item"] is item), None)
        if clave == actual:
            return
        color = NAVY_SUAVE if entrando else NAVY
        for widget in (item, titulo, detalle):
            widget.configure(bg=color)

    def _mostrar(self, clave):
        self._modulo_activo = clave
        self.secciones[clave].tkraise()
        for c, widgets in self._botones_nav.items():
            activo = c == clave
            color = NAVY_SUAVE if activo else NAVY
            widgets["barra"].configure(bg=ACENTO[c] if activo else NAVY)
            widgets["item"].configure(bg=color)
            widgets["titulo"].configure(bg=color)
            widgets["detalle"].configure(bg=color)


def main():
    ventana = ttk.Window(themename=TEMA)
    ventana.iconname("Reportes de Trazabilidad")
    try:
        App(ventana)
    except Exception as error:
        messagebox.showerror(
            "No se pudo iniciar la aplicacion", f"{type(error).__name__}: {error}", parent=ventana
        )
        raise
    ventana.mainloop()


if __name__ == "__main__":
    main()
