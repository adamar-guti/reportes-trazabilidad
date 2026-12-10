"""
Genera un reporte navegable (una hoja de inicio + una hoja por piso) a partir
del Excel "Detalle de aseo" que exporta el sistema de trazabilidad de aseo.

USO
----
    python reporte_aseo.py
        Busca automaticamente el unico .xlsx que haya en esta misma carpeta
        (ignora archivos temporales que empiezan con "~$") y genera el reporte.

    python reporte_aseo.py "Detalle de aseo septiembre.xlsx"
        Procesa el archivo indicado explicitamente. Asi se usa cada mes:
        se reemplaza/agrega el Excel del mes nuevo y se corre el script
        (o se arrastra el archivo sobre Generar_Reporte.bat).

    python reporte_aseo.py "archivo.xlsx" --salida "Reporte.xlsx"
        Fuerza el nombre/ruta del archivo de salida.

El reporte de salida se guarda en la subcarpeta "reportes" con el nombre
"Reporte_Aseo_<AAAA-MM>.xlsx", tomando el mes/anio de los datos, asi que
cada mes queda un archivo distinto sin pisar los anteriores.
"""

import argparse
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# ---------------------------------------------------------------------------
# CONFIGURACION - ajustar aqui si algo cambia en los datos de entrada
# ---------------------------------------------------------------------------

HOJA_POR_DEFECTO = "Detalle de Entrega"

# Distintas formas de escribir el mismo piso en el Excel de origen se unifican
# aqui. Si en un mes nuevo aparece una variante nueva (ej. "PISO 3 ", "3.0"),
# agregarla a este diccionario (izquierda = como viene en el Excel, en
# mayusculas y sin espacios sobrantes; derecha = nombre final en el reporte).
NORMALIZACION_PISO = {
    "SOTANO": "Sotano",
    "S1": "Sotano 1",
}

# Algunos pisos tienen mas de un servicio/area clinica y el reporte necesita
# una hoja separada por cada uno (en vez de una sola hoja para todo el piso).
# La clasificacion se hace mirando "Ubicacion" (y "Area" como respaldo) de
# cada fila, normalizando mayusculas/acentos para que no importen variantes
# de escritura (ej. "CENTRO DE INVESTIGACION" vs "CENTRO DE IVESTIGACION").
#
# Si el mes que viene aparece en piso 3/5 una fila con un "Ubicacion" nuevo
# que no encaja en ninguna regla, esa fila cae en el servicio "Otros" y el
# script imprime un aviso en consola: hay que revisar esos casos y agregar
# la regla que falte aqui.
REGLAS_SERVICIO_POR_PISO = {
    "3": [
        ("UCI", lambda area, ubicacion: (
            "CUIDADO INTENSIVO" in ubicacion or "CUIDADOS INTENSIVOS" in ubicacion
            or ubicacion == "RUTA SANITARIA UCI" or area == "UCI"
        )),
        ("Salas", lambda area, ubicacion: (
            "SALAS DE CIRUGIA" in ubicacion or "SALA DE CIRUGIA" in ubicacion
            or ubicacion == "RUTA SANITARIA RECUPERACION SALAS" or area == "SALA DE CIRUGIA"
        )),
        ("Centro Investigacion", lambda area, ubicacion: "INVESTIGACION" in ubicacion),
    ],
    "5": [
        ("Endoscopia", lambda area, ubicacion: "ENDOSCOPIA" in ubicacion or "GASTRO" in ubicacion),
        ("Infusiones", lambda area, ubicacion: (
            "INFUSION" in ubicacion or "INFUSION" in area or ubicacion in ("ADULTO", "VIP")
        )),
    ],
}

# Pisos donde TODO el piso es un unico servicio: no se divide fila por fila,
# solo se le pone ese nombre a la (unica) hoja del piso.
SERVICIO_UNICO_POR_PISO = {
    "4": "Centro Investigacion",
}

# Subcarpeta (dentro de la carpeta del Excel de origen) donde se deja el
# reporte generado.
CARPETA_SALIDA_POR_DEFECTO = "reportes"

# Orden en el que deben aparecer las hojas de servicio dentro de un piso
# (tanto en la hoja "Inicio" como en el orden de las pestañas). Un servicio
# que no este en esta lista (ej. "Otros") se pone al final.
ORDEN_SERVICIOS_POR_PISO = {
    "3": ["UCI", "Salas", "Centro Investigacion"],
    "5": ["Infusiones", "Endoscopia"],
}


def _normalizar_para_comparar(valor):
    texto = str(valor).strip().upper()
    sin_acentos = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in sin_acentos if not unicodedata.combining(c))


def clasificar_servicio(piso, area, ubicacion):
    """Devuelve el nombre del servicio/sub-hoja de una fila, o None si ese
    piso no se divide por servicio (se queda en una sola hoja para todo el
    piso, como hasta ahora)."""
    if piso in SERVICIO_UNICO_POR_PISO:
        return SERVICIO_UNICO_POR_PISO[piso]
    reglas = REGLAS_SERVICIO_POR_PISO.get(piso)
    if reglas is None:
        return None
    area_norm = _normalizar_para_comparar(area)
    ubicacion_norm = _normalizar_para_comparar(ubicacion)
    for nombre, prueba in reglas:
        if prueba(area_norm, ubicacion_norm):
            return nombre
    return "Otros"


# Una duracion mayor a este numero de horas casi siempre significa que
# alguien no "cerro" el registro (queda contando dias), no una tarea real de
# esa duracion. Esas filas se excluyen del tiempo total/promedio para no
# inflarlos con errores de captura (pero se siguen contando como tarea).
UMBRAL_HORAS_ATIPICO = 8

# Umbrales (en %) para el color del indicador de cumplimiento por piso/area/persona.
UMBRAL_VERDE = 60
UMBRAL_AMARILLO = 35

COLUMNAS_REQUERIDAS = [
    "Responsable", "Area", "Piso", "Fecha inicio", "Duración",
    "Cumplimiento", "Clase de Desinfección", "Ubicacion", "Ubicación QR",
]

CLASES_TERMINAL = {
    "TERMINAL": "TERMINAL",
    "TERMINAL CON PACIENTE": "TERMINAL CON PACIENTE",
    "TERMINAL SIN PACIENTE": "TERMINAL SIN PACIENTE",
}

MESES_ES = {
    1: "Enero", 2: "Febrero", 3: "Marzo", 4: "Abril", 5: "Mayo", 6: "Junio",
    7: "Julio", 8: "Agosto", 9: "Septiembre", 10: "Octubre", 11: "Noviembre",
    12: "Diciembre",
}

# ---- estilos reutilizables -------------------------------------------------

FUENTE_TITULO = Font(size=16, bold=True, color="1F4E78")
FUENTE_SUBTITULO = Font(size=10, italic=True, color="595959")
FUENTE_SECCION = Font(size=12, bold=True, color="FFFFFF")
RELLENO_SECCION = PatternFill("solid", fgColor="2E75B6")
FUENTE_ENCABEZADO_TABLA = Font(color="FFFFFF", bold=True)
RELLENO_ENCABEZADO_TABLA = PatternFill("solid", fgColor="1F4E78")
FUENTE_ENLACE = Font(color="0563C1", underline="single")
FUENTE_NOTA = Font(size=10, color="595959", italic=True)

COLOR_VERDE_FONDO, COLOR_VERDE_TEXTO = "C6EFCE", "006100"
COLOR_AMARILLO_FONDO, COLOR_AMARILLO_TEXTO = "FFEB9C", "9C6500"
COLOR_ROJO_FONDO, COLOR_ROJO_TEXTO = "FFC7CE", "9C0006"
COLOR_NEUTRO_FONDO, COLOR_NEUTRO_TEXTO = "EDEDED", "595959"
COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO = "F2F2F2", "1F1F1F"


# ---------------------------------------------------------------------------
# CARGA Y LIMPIEZA
# ---------------------------------------------------------------------------

def encontrar_archivo_entrada(argumento):
    if argumento:
        ruta = Path(argumento)
        if not ruta.exists():
            sys.exit(f"No se encontro el archivo indicado: {ruta}")
        return ruta

    carpeta = Path(__file__).resolve().parent
    candidatos = [
        p for p in carpeta.glob("*.xlsx")
        if not p.name.startswith("~$") and not p.name.startswith("Reporte_Aseo")
    ]
    if not candidatos:
        sys.exit(
            "No se encontro ningun archivo .xlsx en esta carpeta.\n"
            "Indica la ruta manualmente: python reporte_aseo.py \"ruta\\archivo.xlsx\""
        )
    if len(candidatos) == 1:
        return candidatos[0]
    return elegir_archivo(candidatos)


def elegir_archivo(candidatos):
    """Varios .xlsx conviven en la carpeta (ej. el de agosto y el de
    septiembre): en vez de obligar a escribir el nombre completo, se muestra
    una lista numerada y basta con escribir el numero. El mas reciente queda
    primero, ya que normalmente es el mes que se quiere procesar.
    """
    candidatos = sorted(candidatos, key=lambda p: p.stat().st_mtime, reverse=True)
    print("Hay varios archivos de Excel en esta carpeta. ¿Cual quieres procesar?\n")
    for i, p in enumerate(candidatos, start=1):
        print(f"  {i}. {p.name}")
    print()
    try:
        while True:
            eleccion = input(f"Escribe el numero (1-{len(candidatos)}) y presiona Enter: ").strip()
            if eleccion.isdigit() and 1 <= int(eleccion) <= len(candidatos):
                return candidatos[int(eleccion) - 1]
            print("Numero no valido, intenta de nuevo.")
    except EOFError:
        sys.exit(
            "No se pudo pedir la eleccion por teclado. Indica el archivo directamente:\n"
            "python reporte_aseo.py \"nombre_del_archivo.xlsx\""
        )


def cargar_datos(ruta, hoja):
    try:
        df = pd.read_excel(ruta, sheet_name=hoja)
    except ValueError:
        sys.exit(
            f"La hoja '{hoja}' no existe en {ruta.name}. "
            "Usa --hoja para indicar el nombre correcto."
        )
    df.columns = [str(c).strip() for c in df.columns]

    faltantes = [c for c in COLUMNAS_REQUERIDAS if c not in df.columns]
    if faltantes:
        sys.exit(
            "El Excel no tiene las columnas esperadas: " + ", ".join(faltantes) +
            "\nColumnas encontradas: " + ", ".join(df.columns)
        )
    return df


def duracion_a_minutos(valor):
    texto = str(valor).strip()
    partes = texto.split(":")
    if len(partes) != 3:
        return None
    try:
        h, m, s = (int(p) for p in partes)
    except ValueError:
        return None
    return h * 60 + m + s / 60


def normalizar_piso(valor):
    texto = str(valor).strip()
    if texto == "" or texto.lower() == "nan":
        return "Sin piso registrado"
    clave = texto.upper()
    if clave in NORMALIZACION_PISO:
        return NORMALIZACION_PISO[clave]
    return texto


def orden_piso(piso):
    if piso == "Sotano":
        return -2
    if piso == "Sotano 1":
        return -1
    if piso.isdigit():
        return int(piso)
    return 999


def limpiar_datos(df):
    df = df.copy()
    df["Responsable"] = df["Responsable"].astype(str).str.strip()
    df["Area"] = df["Area"].astype(str).str.strip().replace("", "Sin area registrada")
    df["Piso"] = df["Piso"].apply(normalizar_piso)
    df["Duracion (min)"] = df["Duración"].apply(duracion_a_minutos)
    df["Duracion atipica"] = df["Duracion (min)"] > (UMBRAL_HORAS_ATIPICO * 60)
    df["Cumple"] = df["Cumplimiento"].astype(str).str.strip().eq("Cumple")
    df["Mes"] = pd.to_datetime(df["Fecha inicio"]).dt.to_period("M")
    df["Ubicacion"] = df["Ubicacion"].astype(str).str.strip().replace({"nan": ""})
    df["Ubicación QR"] = df["Ubicación QR"].astype(str).str.strip().replace({"nan": ""})
    df["Servicio"] = [
        clasificar_servicio(p, a, u)
        for p, a, u in zip(df["Piso"], df["Area"], df["Ubicacion"])
    ]
    if "Observaciones" in df.columns:
        df["Observaciones"] = df["Observaciones"].astype(str).str.strip().replace({"nan": ""})
    else:
        df["Observaciones"] = ""
    return df


def periodo_del_reporte(df):
    """Mes con mas registros: es el periodo que da nombre al reporte."""
    periodo = df["Mes"].value_counts().idxmax()
    return periodo.year, periodo.month


# ---------------------------------------------------------------------------
# FORMATO DE TIEMPOS Y COLORES
# ---------------------------------------------------------------------------

def formatear_duracion(minutos):
    if minutos is None or pd.isna(minutos):
        return "N/A"
    total_seg = round(minutos * 60)
    h, resto = divmod(total_seg, 3600)
    m, s = divmod(resto, 60)
    if h > 0:
        return f"{h}h {m:02d}m"
    if m > 0:
        return f"{m}m {s:02d}s"
    return f"{s}s"


def formatear_pct(pct):
    return "N/A" if pct is None or pd.isna(pct) else f"{pct:.1f}%"


def color_cumplimiento(pct):
    if pct is None or pd.isna(pct):
        return COLOR_NEUTRO_FONDO, COLOR_NEUTRO_TEXTO
    if pct >= UMBRAL_VERDE:
        return COLOR_VERDE_FONDO, COLOR_VERDE_TEXTO
    if pct >= UMBRAL_AMARILLO:
        return COLOR_AMARILLO_FONDO, COLOR_AMARILLO_TEXTO
    return COLOR_ROJO_FONDO, COLOR_ROJO_TEXTO


def resumen_grupo(grupo):
    """Metricas de un grupo de registros (un piso, un area, una persona...).

    El tiempo total/promedio se calcula excluyendo las duraciones inusuales
    (ver UMBRAL_HORAS_ATIPICO), que igual se cuentan como tarea realizada.
    """
    validas = grupo[~grupo["Duracion atipica"]]
    total_min = validas["Duracion (min)"].sum() if len(validas) else 0.0
    promedio_min = validas["Duracion (min)"].mean() if len(validas) else None
    pct_cumplimiento = round(100 * grupo["Cumple"].mean(), 1) if len(grupo) else None
    return pd.Series({
        "registros": len(grupo),
        "cumple": int(grupo["Cumple"].sum()),
        "no_cumple": int(len(grupo) - grupo["Cumple"].sum()),
        "pct_cumplimiento": pct_cumplimiento,
        "duracion_inusual": int(grupo["Duracion atipica"].sum()),
        "tiempo_total_min": total_min,
        "tiempo_total": formatear_duracion(total_min),
        "tiempo_promedio": formatear_duracion(promedio_min),
    })


# ---------------------------------------------------------------------------
# CONSTRUCCION DE HOJAS
# ---------------------------------------------------------------------------

def escribir_titulo(ws, fila, texto, ancho_cols):
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=ancho_cols)
    celda = ws.cell(row=fila, column=1, value=texto)
    celda.font = FUENTE_TITULO
    return fila + 1


def escribir_subtitulo(ws, fila, texto, ancho_cols):
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=ancho_cols)
    celda = ws.cell(row=fila, column=1, value=texto)
    celda.font = FUENTE_SUBTITULO
    return fila + 1


def escribir_nota(ws, fila, texto, ancho_cols, alto_filas=2):
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila + alto_filas - 1, end_column=ancho_cols)
    celda = ws.cell(row=fila, column=1, value=texto)
    celda.font = FUENTE_NOTA
    celda.alignment = Alignment(wrap_text=True, vertical="top")
    return fila + alto_filas + 1


def escribir_enlace_inicio(ws, fila):
    celda = ws.cell(row=fila, column=1, value="⬅ Volver al inicio")
    celda.hyperlink = "#'Inicio'!A1"
    celda.font = FUENTE_ENLACE
    return fila + 2


def escribir_tarjeta(ws, fila, col_inicio, ancho, etiqueta, valor, color_fondo=COLOR_TARJETA_FONDO, color_texto=COLOR_TARJETA_TEXTO):
    col_fin = col_inicio + ancho - 1
    ws.merge_cells(start_row=fila, start_column=col_inicio, end_row=fila, end_column=col_fin)
    c1 = ws.cell(row=fila, column=col_inicio, value=etiqueta)
    c1.font = Font(size=9, color="595959")
    c1.alignment = Alignment(horizontal="center", wrap_text=True)

    ws.merge_cells(start_row=fila + 1, start_column=col_inicio, end_row=fila + 1, end_column=col_fin)
    c2 = ws.cell(row=fila + 1, column=col_inicio, value=valor)
    c2.font = Font(size=15, bold=True, color=color_texto)
    c2.alignment = Alignment(horizontal="center")

    for r in (fila, fila + 1):
        for c in range(col_inicio, col_fin + 1):
            ws.cell(row=r, column=c).fill = PatternFill("solid", fgColor=color_fondo)
    ws.row_dimensions[fila].height = 22
    ws.row_dimensions[fila + 1].height = 24


def escribir_tarjetas_resumen(ws, fila, stats, ancho_tarjeta=2):
    color_fondo, color_texto = color_cumplimiento(stats["pct_cumplimiento"])
    tarjetas = [
        ("Registros", str(stats["registros"]), COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("Tiempo total", stats["tiempo_total"], COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("Tiempo promedio", stats["tiempo_promedio"], COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("% Cumplimiento", formatear_pct(stats["pct_cumplimiento"]), color_fondo, color_texto),
    ]
    col = 1
    for etiqueta, valor, cf, ct in tarjetas:
        escribir_tarjeta(ws, fila, col, ancho_tarjeta, etiqueta, valor, cf, ct)
        col += ancho_tarjeta
    return fila + 3


def escribir_seccion(ws, fila, texto, ancho_cols):
    ws.merge_cells(start_row=fila, start_column=1, end_row=fila, end_column=ancho_cols)
    celda = ws.cell(row=fila, column=1, value=texto)
    celda.font = FUENTE_SECCION
    celda.fill = RELLENO_SECCION
    celda.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    ws.row_dimensions[fila].height = 20
    return fila + 1


def escribir_tabla(ws, fila_inicio, df, colorear_pct_col=None, con_autofiltro=False, con_freeze=False, registro_columnas=None):
    """Escribe df como tabla desde fila_inicio. Devuelve la fila siguiente libre.

    registro_columnas (opcional): dict {columna: {"real"|"interna", ...}} que
    se va acumulando cuando varias tablas comparten las mismas columnas en
    una misma hoja (hojas de piso), para poder ocultar al final SOLO las
    columnas que nunca tuvieron dato real en ninguna tabla de esa hoja.
    """
    fila = fila_inicio
    for j, col in enumerate(df.columns, start=1):
        c = ws.cell(row=fila, column=j, value=col)
        c.font = FUENTE_ENCABEZADO_TABLA
        c.fill = RELLENO_ENCABEZADO_TABLA
        c.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
        if registro_columnas is not None:
            registro_columnas.setdefault(j, set()).add("interna" if col.startswith("_") else "real")
    fila_encabezado = fila
    fila += 1

    for _, renglon in df.iterrows():
        for j, col in enumerate(df.columns, start=1):
            valor = renglon[col]
            celda = ws.cell(row=fila, column=j, value=valor)
            if colorear_pct_col is not None and col == colorear_pct_col:
                pct = renglon.get("_pct_num")
                cf, ct = color_cumplimiento(pct)
                celda.fill = PatternFill("solid", fgColor=cf)
                celda.font = Font(color=ct, bold=True)
                celda.alignment = Alignment(horizontal="center")
        fila += 1

    if con_autofiltro and len(df):
        ultima_col = get_column_letter(len(df.columns))
        ws.auto_filter.ref = f"A{fila_encabezado}:{ultima_col}{fila - 1}"
    if con_freeze:
        ws.freeze_panes = f"A{fila_encabezado + 1}"
    return fila + 1


def ocultar_columnas_internas(ws, registro_columnas):
    """Oculta solo las columnas que en NINGUNA tabla de la hoja tuvieron un
    dato real (siempre fueron la columna auxiliar "_pct_num" usada para
    colorear el % de cumplimiento)."""
    for columna, usos in registro_columnas.items():
        ws.column_dimensions[get_column_letter(columna)].hidden = (usos == {"interna"})


def ajustar_anchos_columnas(ws, ancho_minimo=10, ancho_maximo=45):
    """Calcula el ancho de cada columna mirando TODO el contenido de la hoja
    (varias tablas comparten las mismas columnas en una hoja de piso), para
    que ninguna tabla se quede con el ancho que dejo otra tabla distinta.
    Las celdas combinadas (titulos, tarjetas) no cuentan para el calculo,
    porque su texto no debe forzar el ancho de una sola columna.
    """
    celdas_combinadas = set()
    for rango in ws.merged_cells.ranges:
        if rango.min_col != rango.max_col:
            for fila in range(rango.min_row, rango.max_row + 1):
                for col in range(rango.min_col, rango.max_col + 1):
                    celdas_combinadas.add((fila, col))

    anchos = {}
    for fila_celdas in ws.iter_rows():
        for celda in fila_celdas:
            if celda.value is None or (celda.row, celda.column) in celdas_combinadas:
                continue
            anchos[celda.column] = max(anchos.get(celda.column, 0), len(str(celda.value)))

    for columna, ancho in anchos.items():
        letra = get_column_letter(columna)
        if ws.column_dimensions[letra].hidden:
            continue
        ws.column_dimensions[letra].width = min(max(ancho + 2, ancho_minimo), ancho_maximo)


def tabla_resumen_por(df, columna):
    tabla = df.groupby(columna, group_keys=False).apply(resumen_grupo, include_groups=False).reset_index()
    tabla["_pct_num"] = tabla["pct_cumplimiento"]
    salida = pd.DataFrame({
        columna: tabla[columna],
        "Registros": tabla["registros"],
        "Tiempo total": tabla["tiempo_total"],
        "Tiempo promedio": tabla["tiempo_promedio"],
        "% Cumplimiento": tabla["pct_cumplimiento"].apply(formatear_pct),
        "_pct_num": tabla["_pct_num"],
        "_orden": tabla["registros"],
    })
    salida = salida.sort_values("_orden", ascending=False).drop(columns="_orden")
    return salida


def _preparar_terminales(df):
    """Base comun para los KPI de terminales: filtra las tres clases y
    normaliza servicio, area, operaria y operarios. None si no hay
    terminales en el mes."""
    terminales = df.copy()
    terminales["Clase de terminal"] = terminales["Clase de Desinfección"].apply(
        lambda valor: CLASES_TERMINAL.get(_normalizar_para_comparar(valor))
    )
    terminales = terminales[terminales["Clase de terminal"].notna()].copy()
    if terminales.empty:
        return None

    terminales["Servicio"] = terminales["Ubicacion"].astype(str).str.strip().replace(
        {"": "Sin ubicación", "nan": "Sin ubicación"}
    )
    terminales["Area"] = terminales["Area"].astype(str).str.strip().replace(
        {"": "Sin área", "nan": "Sin área"}
    )
    terminales["Responsable"] = terminales["Responsable"].astype(str).apply(
        lambda valor: re.sub(r"\s+", " ", valor).strip()
    ).replace({"": "Sin responsable", "nan": "Sin responsable"})
    terminales["Ubicación QR"] = terminales["Ubicación QR"].astype(str).str.strip().replace(
        {"": "Sin ubicación", "nan": "Sin ubicación"}
    )
    terminales["_operarios"] = pd.to_numeric(
        terminales["Cantidad Operarios"], errors="coerce"
    ) if "Cantidad Operarios" in terminales.columns else float("nan")
    terminales["_clave"] = terminales["Responsable"].apply(_normalizar_para_comparar)
    return terminales


def tabla_terminales_por_area(df):
    """Resume operarios registrados por servicio, area y clase de terminal.

    El promedio se calcula solo con tareas que tienen cantidad de operarios;
    las tareas sin ese dato se cuentan aparte y no se interpretan como cero.
    """
    columnas = [
        "Servicio", "Area", "Clase de terminal", "Tareas",
        "Suma de operarios por tarea", "Promedio operarios/tarea", "Tareas sin dato",
    ]
    if "Cantidad Operarios" not in df.columns:
        return pd.DataFrame(columns=columnas)
    terminales = _preparar_terminales(df)
    if terminales is None:
        return pd.DataFrame(columns=columnas)

    claves = ["Servicio", "Area", "Clase de terminal"]
    grupos = terminales.groupby(claves, sort=False, dropna=False)
    salida = grupos.agg(
        Tareas=("Clase de terminal", "size"),
        **{
            "Promedio operarios/tarea": ("_operarios", "mean"),
            "Tareas sin dato": ("_operarios", lambda valores: int(valores.isna().sum())),
        },
    ).reset_index()
    totales = grupos["_operarios"].sum(min_count=1).reset_index(
        name="Suma de operarios por tarea"
    )
    totales["Suma de operarios por tarea"] = totales[
        "Suma de operarios por tarea"
    ].map(
        lambda valor: int(valor) if pd.notna(valor) else None
    )
    salida = salida.merge(totales, on=claves, how="left")
    salida = salida[columnas]
    return salida


def tabla_terminales_por_operaria(df):
    """Cuenta las desinfecciones terminales que ejecuto cada operaria.

    Las tres clases se muestran por separado y se suman en "Total terminales".
    El nombre se agrupa sin tildes ni mayusculas/minusculas para no dividir a
    una misma persona por variantes de captura; la etiqueta mostrada es la
    grafia mas frecuente en el mes.
    """
    columnas = [
        "Responsable", "TERMINAL", "TERMINAL CON PACIENTE",
        "TERMINAL SIN PACIENTE", "Total terminales",
    ]
    terminales = _preparar_terminales(df)
    if terminales is None:
        return pd.DataFrame(columns=columnas)

    terminales = terminales.copy()
    terminales["_clave"] = terminales["Responsable"].apply(_normalizar_para_comparar)
    grafias = (
        terminales.groupby("_clave")["Responsable"]
        .agg(lambda valores: valores.value_counts().idxmax())
    )
    conteo = (
        terminales.pivot_table(
            index="_clave", columns="Clase de terminal",
            values="Responsable", aggfunc="size", fill_value=0,
        )
        .reindex(columns=list(CLASES_TERMINAL.values()), fill_value=0)
        .reset_index()
    )
    conteo["Responsable"] = conteo["_clave"].map(grafias)
    conteo["Total terminales"] = conteo[list(CLASES_TERMINAL.values())].sum(axis=1)
    conteo = conteo.sort_values(
        ["Total terminales", "Responsable"], ascending=[False, True]
    )
    for clase in CLASES_TERMINAL.values():
        conteo[clase] = conteo[clase].astype(int)
    conteo["Total terminales"] = conteo["Total terminales"].astype(int)
    return conteo[columnas].reset_index(drop=True)


def detalle_terminales_por_operaria(df, clave_responsable):
    """Donde ejecuto cada operaria sus tareas terminales.

    Devuelve fecha, hora, area, servicio, clase de terminal, cantidad de
    operarios y duracion de cada tarea terminal de la operaria identificada
    por su clave normalizada (sin tildes ni mayusculas).
    """
    columnas = ["Fecha", "Hora inicio", "Area", "Servicio", "Ubicación QR",
                "Clase de terminal", "Cantidad Operarios", "Duracion"]
    terminales = _preparar_terminales(df)
    if terminales is None:
        return pd.DataFrame(columns=columnas)

    detalle = terminales[terminales["_clave"] == clave_responsable].copy()
    if detalle.empty:
        return pd.DataFrame(columns=columnas)

    detalle = detalle.sort_values(["Fecha inicio", "Hora Inicio"])
    tabla = pd.DataFrame({
        "Fecha": pd.to_datetime(detalle["Fecha inicio"]).dt.strftime("%d/%m/%Y"),
        "Hora inicio": detalle["Hora Inicio"],
        "Area": detalle["Area"],
        "Servicio": detalle["Servicio"],
        "Ubicación QR": detalle["Ubicación QR"],
        "Clase de terminal": detalle["Clase de terminal"],
        "Cantidad Operarios": detalle["Cantidad Operarios"],
        "Duracion": detalle["Duración"],
    })
    return tabla[columnas]


def tabla_detalle_registros(df_grupo):
    """Detalle registro por registro (una fila por tarea de limpieza), en el
    orden en que se muestran dentro de las hojas del Excel.

    Vive fuera de construir_hoja_grupo porque la app de escritorio usa la misma
    tabla para mostrar el detalle en pantalla.
    """
    detalle = df_grupo.sort_values(["Fecha inicio", "Hora Inicio"])
    tabla = {
        "Fecha": pd.to_datetime(detalle["Fecha inicio"]).dt.strftime("%d/%m/%Y"),
        "Hora inicio": detalle["Hora Inicio"],
        "Hora fin": detalle["Hora Fin"],
        "Responsable": detalle["Responsable"],
        "Area": detalle["Area"],
        "Ubicacion": detalle["Ubicacion"],
        "Ubicacion QR": detalle["Ubicación QR"],
        "Clase de Desinfección": detalle["Clase de Desinfección"].astype(str).str.strip(),
        "Duracion": detalle["Duración"],
        "Cumplimiento": detalle["Cumplimiento"].astype(str).str.strip(),
        "Observaciones": detalle["Observaciones"],
    }
    if "Cantidad Operarios" in detalle.columns:
        tabla["Cantidad Operarios"] = detalle["Cantidad Operarios"]
    return pd.DataFrame(tabla)


def construir_hoja_grupo(wb, titulo, df_grupo, nombre_hoja):
    ws = wb.create_sheet(nombre_hoja)
    ws.sheet_properties.tabColor = "2E75B6"
    ancho_cols = 10

    stats = resumen_grupo(df_grupo)
    registro_columnas = {}

    fila = escribir_titulo(ws, 1, titulo, ancho_cols)
    fila = escribir_enlace_inicio(ws, fila)
    fila = escribir_tarjetas_resumen(ws, fila, stats)
    fila += 1

    fila = escribir_seccion(ws, fila, "Por area: que se hizo y cuanto tiempo tomo", ancho_cols)
    tabla_area = tabla_resumen_por(df_grupo, "Area")
    fila = escribir_tabla(ws, fila, tabla_area, colorear_pct_col="% Cumplimiento", registro_columnas=registro_columnas)
    fila += 1

    fila = escribir_seccion(
        ws, fila, "Terminales: operarios registrados por servicio y area", ancho_cols
    )
    fila = escribir_nota(
        ws, fila,
        "Las clases TERMINAL, TERMINAL CON PACIENTE y TERMINAL SIN PACIENTE se "
        "presentan por separado. La suma cuenta operarios reportados por tarea, "
        "no personas unicas; el promedio usa solo tareas con dato y las tareas "
        "sin dato se muestran aparte. Este resumen no evalua el tiempo esperado "
        "ni modifica Cumplimiento.",
        ancho_cols,
    )
    fila = escribir_tabla(
        ws, fila, tabla_terminales_por_area(df_grupo),
        registro_columnas=registro_columnas,
    )
    fila += 1

    fila = escribir_seccion(
        ws, fila, "Terminales: cuantas ejecuto cada operaria (las tres clases por separado)", ancho_cols
    )
    fila = escribir_nota(
        ws, fila,
        "Se cuenta la cantidad de tareas terminales reportadas por cada operaria, no "
        "personas unicas ni horas. El nombre se agrupa sin tildes ni mayusculas para "
        "no dividir a una misma persona por variantes de captura.",
        ancho_cols,
    )
    fila = escribir_tabla(
        ws, fila, tabla_terminales_por_operaria(df_grupo),
        registro_columnas=registro_columnas,
    )
    fila += 1

    fila = escribir_seccion(ws, fila, "Por persona: quien hizo que y cuanto tiempo tomo", ancho_cols)
    tabla_persona = tabla_resumen_por(df_grupo, "Responsable")
    fila = escribir_tabla(ws, fila, tabla_persona, colorear_pct_col="% Cumplimiento", registro_columnas=registro_columnas)
    fila += 1

    fila = escribir_seccion(ws, fila, "Detalle de todos los registros del mes en este grupo", ancho_cols)
    tabla_detalle = tabla_detalle_registros(df_grupo)
    fila = escribir_tabla(ws, fila, tabla_detalle, con_autofiltro=True, con_freeze=False, registro_columnas=registro_columnas)

    ocultar_columnas_internas(ws, registro_columnas)
    ajustar_anchos_columnas(ws)
    return stats


def construir_hoja_inicio(wb, df, ruta_entrada, grupos, stats_por_grupo, mapa_hojas):
    ws = wb.create_sheet("Inicio", 0)
    ws.sheet_properties.tabColor = "1F4E78"
    ancho_cols = 10

    anio, mes = periodo_del_reporte(df)
    fila = escribir_titulo(ws, 1, f"Reporte de Aseo — {MESES_ES[mes]} {anio}", ancho_cols)
    fila = escribir_subtitulo(
        ws, fila,
        f"Generado el {pd.Timestamp.now().strftime('%d/%m/%Y %H:%M')} a partir de: {ruta_entrada.name}",
        ancho_cols,
    )
    fila += 1

    n_sin_piso = int((df["Piso"] == "Sin piso registrado").sum())
    nota = (
        "Como leer este reporte: cada piso tiene su propia hoja (usa los enlaces de la tabla de abajo); los pisos "
        "3, 4 y 5 ademas estan divididos por servicio (UCI/Salas/Centro de Investigacion en el piso 3, Centro de "
        "Investigacion en el piso 4, Infusiones/Endoscopia en el piso 5). Cada hoja trae el detalle de fecha, hora, "
        "responsable, area, ubicacion, codigo QR, clase de desinfeccion y duracion de CADA registro del mes. "
        f"Se incluyen los {len(df)} registros completos del Excel de origen: ninguno queda fuera del reporte. "
        "Filtra la columna 'Clase de Desinfeccion' del detalle para diferenciar las limpiezas de los puntos "
        "de control de residuos / ruta sanitaria. 'Cumplimiento' conserva el valor reportado por el sistema "
        "y no se usa aqui para concluir si una terminal cumplio el tiempo esperado."
    )
    if n_sin_piso:
        nota += f" ({n_sin_piso} registros no tienen piso asignado en el Excel de origen; estan en la hoja 'Datos completos'.)"
    fila = escribir_nota(ws, fila, nota, ancho_cols, alto_filas=3)
    fila += 1

    stats_globales = resumen_grupo(df)
    fila = escribir_seccion(ws, fila, "Resumen del mes completo", ancho_cols)
    fila = escribir_tarjetas_resumen(ws, fila, stats_globales)
    fila += 1

    fila = escribir_seccion(ws, fila, "Pisos y servicios — haz clic en \"Ver piso\" para navegar al detalle", ancho_cols)
    filas_tabla = []
    for piso, servicio, titulo, _ in grupos:
        s = stats_por_grupo[(piso, servicio)]
        filas_tabla.append({
            "Piso / Servicio": titulo,
            "Registros": s["registros"],
            "Tiempo total": s["tiempo_total"],
            "Tiempo promedio": s["tiempo_promedio"],
            "% Cumplimiento": formatear_pct(s["pct_cumplimiento"]),
            "_pct_num": s["pct_cumplimiento"],
            "Ver piso": "Abrir hoja →",
            "_hoja": mapa_hojas[(piso, servicio)],
        })
    tabla_pisos = pd.DataFrame(filas_tabla)
    fila_tabla_inicio = fila
    registro_columnas = {}
    fila = escribir_tabla(ws, fila, tabla_pisos.drop(columns="_hoja"), colorear_pct_col="% Cumplimiento", registro_columnas=registro_columnas)

    # convertir la columna "Ver piso" en hipervinculo a cada hoja
    col_ver_piso = list(tabla_pisos.drop(columns="_hoja").columns).index("Ver piso") + 1
    for i, hoja in enumerate(tabla_pisos["_hoja"].tolist()):
        celda = ws.cell(row=fila_tabla_inicio + 1 + i, column=col_ver_piso)
        celda.hyperlink = f"#'{hoja}'!A1"
        celda.font = FUENTE_ENLACE
        celda.alignment = Alignment(horizontal="center")

    ocultar_columnas_internas(ws, registro_columnas)
    fila += 1
    fila = escribir_seccion(
        ws, fila, "Terminales: operarios registrados por servicio y area", ancho_cols
    )
    fila = escribir_nota(
        ws, fila,
        "Las tres clases de terminal se mantienen separadas. La suma cuenta "
        "operarios reportados por tarea, no personas unicas. El promedio se "
        "calcula solo con tareas que tienen dato; las faltantes se cuentan "
        "aparte. No se infiere cumplimiento de tiempo.",
        ancho_cols,
    )
    fila = escribir_tabla(ws, fila, tabla_terminales_por_area(df))
    fila += 1
    fila = escribir_seccion(
        ws, fila, "Terminales: cuantas ejecuto cada operaria (las tres clases por separado)", ancho_cols
    )
    fila = escribir_tabla(ws, fila, tabla_terminales_por_operaria(df))
    ajustar_anchos_columnas(ws)
    return fila


def construir_hoja_datos_completos(wb, df):
    ws = wb.create_sheet("Datos completos")
    ws.sheet_properties.tabColor = "A6A6A6"
    fila = escribir_titulo(ws, 1, "Datos completos del mes (todas las filas, para referencia)", 11)
    fila = escribir_enlace_inicio(ws, fila)
    detalle = df.sort_values(["Piso", "Fecha inicio", "Hora Inicio"])
    tabla = pd.DataFrame({
        "Piso": detalle["Piso"],
        "Fecha": pd.to_datetime(detalle["Fecha inicio"]).dt.strftime("%d/%m/%Y"),
        "Hora inicio": detalle["Hora Inicio"],
        "Hora fin": detalle["Hora Fin"],
        "Responsable": detalle["Responsable"],
        "Area": detalle["Area"],
        "Ubicacion": detalle["Ubicacion"],
        "Ubicacion QR": detalle["Ubicación QR"],
        "Clase de Desinfección": detalle["Clase de Desinfección"].astype(str).str.strip(),
        "Duracion": detalle["Duración"],
        "Cumplimiento": detalle["Cumplimiento"].astype(str).str.strip(),
        "Observaciones": detalle["Observaciones"],
    })
    if "Cantidad Operarios" in detalle.columns:
        tabla["Cantidad Operarios"] = detalle["Cantidad Operarios"]
    escribir_tabla(ws, fila, tabla, con_autofiltro=True, con_freeze=True)
    ajustar_anchos_columnas(ws)


def calcular_grupos(df):
    """Reparte los registros en los grupos, donde cada grupo tiene su hoja.

    Devuelve (grupos, mapa_hojas) donde:
      grupos     = lista de (piso, servicio_o_None, titulo, df_grupo)
      mapa_hojas = dict {(piso, servicio): nombre_de_la_hoja}

    Se separa de construir_reporte porque la app de escritorio necesita la
    misma division para mostrar su tabla de pisos sin tener que construir el
    Excel entero.
    """
    pisos = sorted(
        [p for p in df["Piso"].unique() if p != "Sin piso registrado"],
        key=orden_piso,
    )

    # Para la mayoria de pisos es un solo grupo (piso completo); para los pisos
    # con servicios definidos (ver REGLAS_SERVICIO_POR_PISO /
    # SERVICIO_UNICO_POR_PISO) hay un grupo por cada servicio presente ese mes,
    # en el orden de ORDEN_SERVICIOS_POR_PISO (lo que no este en esa lista, ej.
    # "Otros", va al final).
    grupos = []  # lista de (piso, servicio_o_None, titulo, df_grupo)
    for piso in pisos:
        df_piso = df[df["Piso"] == piso]
        etiqueta_piso = piso if piso in ("Sotano", "Sotano 1") else f"Piso {piso}"

        if df_piso["Servicio"].isna().all():
            grupos.append((piso, None, etiqueta_piso, df_piso))
            continue

        servicios_presentes = sorted(df_piso["Servicio"].dropna().unique().tolist())
        orden = ORDEN_SERVICIOS_POR_PISO.get(piso, [])
        servicios_presentes.sort(key=lambda s: orden.index(s) if s in orden else len(orden))
        for servicio in servicios_presentes:
            df_servicio = df_piso[df_piso["Servicio"] == servicio]
            if servicio == "Otros":
                print(
                    f"AVISO: {len(df_servicio)} registro(s) del piso {piso} no encajaron en "
                    "ninguna regla de servicio conocida y quedaron en 'Otros'. Revisa las "
                    "columnas Area/Ubicacion de esas filas (hoja de detalle del grupo 'Otros') "
                    "y agrega la regla que falte en REGLAS_SERVICIO_POR_PISO."
                )
            grupos.append((piso, servicio, f"{etiqueta_piso} - {servicio}", df_servicio))

    nombres_usados = set()
    mapa_hojas = {}
    for piso, servicio, titulo, _ in grupos:
        base = titulo
        nombre = base[:31]
        sufijo = 1
        while nombre in nombres_usados:
            sufijo += 1
            nombre = f"{base[:28]} {sufijo}"
        nombres_usados.add(nombre)
        mapa_hojas[(piso, servicio)] = nombre

    return grupos, mapa_hojas


def calcular_resumen(df):
    """Todo lo que la app necesita mostrar sin construir el Excel:
    el periodo, las metricas globales y las de cada grupo."""
    anio, mes = periodo_del_reporte(df)
    grupos, mapa_hojas = calcular_grupos(df)
    stats_por_grupo = {
        (piso, servicio): resumen_grupo(df_grupo)
        for piso, servicio, _, df_grupo in grupos
    }
    terminales_por_area = tabla_terminales_por_area(df)
    return {
        "anio": anio,
        "mes": mes,
        "grupos": grupos,
        "mapa_hojas": mapa_hojas,
        "global": resumen_grupo(df),
        "stats_por_grupo": stats_por_grupo,
        "sin_piso": int((df["Piso"] == "Sin piso registrado").sum()),
        "por_area": tabla_resumen_por(df, "Area"),
        "por_persona": tabla_resumen_por(df, "Responsable"),
        "terminales_por_area": terminales_por_area,
        "terminales_por_operaria": tabla_terminales_por_operaria(df),
        "aviso_terminales": (
            "El archivo no contiene la columna 'Cantidad Operarios'; "
            "no se pudieron calcular los KPI de operarios."
            if "Cantidad Operarios" not in df.columns else
            "No se encontraron registros de las tres clases de terminal."
            if terminales_por_area.empty else None
        ),
    }


def construir_reporte(df, ruta_entrada):
    wb = Workbook()
    wb.remove(wb.active)

    grupos, mapa_hojas = calcular_grupos(df)

    stats_por_grupo = {}
    for piso, servicio, titulo, df_grupo in grupos:
        stats_por_grupo[(piso, servicio)] = construir_hoja_grupo(
            wb, titulo, df_grupo, mapa_hojas[(piso, servicio)]
        )

    construir_hoja_inicio(wb, df, ruta_entrada, grupos, stats_por_grupo, mapa_hojas)
    construir_hoja_datos_completos(wb, df)

    orden_final = ["Inicio"] + [mapa_hojas[(p, s)] for p, s, _, _ in grupos] + ["Datos completos"]
    wb._sheets.sort(key=lambda ws: orden_final.index(ws.title))
    wb.active = 0
    return wb


def guardar(wb, ruta_salida):
    """Guarda el reporte y resuelve los dos problemas tipicos al usarlo como
    app de escritorio:

    - el archivo del mes anterior esta abierto en Excel, y Windows no deja
      sobrescribirlo: se guarda con la hora pegada al nombre;
    - la carpeta del Excel de origen no tiene permiso de escritura (esta en
      solo lectura, o en un recurso de red): se cae a la carpeta Documentos.
    """
    try:
        ruta_salida.parent.mkdir(parents=True, exist_ok=True)
        wb.save(ruta_salida)
        return ruta_salida
    except PermissionError as error:
        # Puede ser por el archivo abierto o por la carpeta sin permiso; se
        # averigua guardando en otro lado para dar el mensaje que corresponde.
        try:
            alterna = ruta_salida.with_stem(
                ruta_salida.stem + "_" + pd.Timestamp.now().strftime("%H%M%S")
            )
            wb.save(alterna)
            print(f"AVISO: '{ruta_salida.name}' esta abierto en Excel, no se pudo sobrescribir.")
            print(f"       Se guardo como '{alterna.name}' en su lugar. Cierra el archivo anterior e intenta de nuevo.")
            return alterna
        except PermissionError:
            respaldo = Path.home() / "Documentos" / CARPETA_SALIDA_POR_DEFECTO / ruta_salida.name
            respaldo.parent.mkdir(parents=True, exist_ok=True)
            wb.save(respaldo)
            print(f"AVISO: no se pudo escribir en '{ruta_salida.parent}' (puede ser solo lectura).")
            print(f"       El reporte se guardo en: {respaldo}")
            return respaldo
        except OSError:
            print(f"AVISO: no se pudo guardar el reporte en '{ruta_salida.parent}': {error}")
            raise


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Genera el reporte de aseo navegable por piso.")
    parser.add_argument("archivo", nargs="?", help="Ruta al Excel 'Detalle de aseo' del mes a procesar")
    parser.add_argument("--hoja", default=HOJA_POR_DEFECTO, help="Nombre de la hoja dentro del Excel")
    parser.add_argument("--salida", help="Ruta/nombre del archivo de reporte de salida")
    args = parser.parse_args()

    ruta_entrada = encontrar_archivo_entrada(args.archivo)
    print(f"Leyendo: {ruta_entrada}")

    df_crudo = cargar_datos(ruta_entrada, args.hoja)
    df = limpiar_datos(df_crudo).reset_index(drop=True)
    anio, mes = periodo_del_reporte(df)

    wb = construir_reporte(df, ruta_entrada)

    if args.salida:
        ruta_salida = Path(args.salida)
    else:
        nombre = f"Reporte_Aseo_{anio}-{mes:02d}.xlsx"
        ruta_salida = ruta_entrada.resolve().parent / CARPETA_SALIDA_POR_DEFECTO / nombre

    ruta_final = guardar(wb, ruta_salida)
    print(f"Listo. Reporte guardado en: {ruta_final}")


if __name__ == "__main__":
    main()
