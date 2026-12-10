"""
Genera el reporte de entrega de alimentos a partir del Excel que exporta el
sistema de trazabilidad de alimentos (hoja "Detalle de Entregas").

A diferencia del reporte de aseo (reporte_aseo.py), aqui no hay duraciones ni
horas de inicio/fin: cada fila es una entrega (desayuno, almuerzo, once...) a
una habitacion, con su hora, su responsable y si cumplio o no. Por eso el
reporte se organiza por piso y, dentro de cada piso, por tipo de entrega.

    python reporte_alimentos.py "Detalle de Entregas septiembre 2026.xlsx"
    python reporte_alimentos.py "archivo.xlsx" --salida "Reporte.xlsx"

El archivo de salida se guarda en la subcarpeta "reportes" con el nombre
"Reporte_Alimentos_<AAAA-MM>.xlsx", tomando el mes/anio de los datos.

Este modulo es el equivalente de reporte_aseo.py para alimentos: la app de
escritorio (app_aseo.py) usa las mismas funciones para mostrar el resumen antes
de generar el Excel.
"""

import argparse
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment

# Se reaprovechan los estilos y las funciones de escritura del modulo de aseo
# para que los dos reportes se vean iguales.
from reporte_aseo import (
    COLOR_NEUTRO_FONDO, COLOR_NEUTRO_TEXTO, COLOR_TARJETA_FONDO,
    COLOR_TARJETA_TEXTO, COLOR_VERDE_FONDO, COLOR_VERDE_TEXTO,
    COLOR_AMARILLO_FONDO, COLOR_AMARILLO_TEXTO, COLOR_ROJO_FONDO,
    COLOR_ROJO_TEXTO, FUENTE_ENLACE, MESES_ES, UMBRAL_AMARILLO, UMBRAL_VERDE,
    ajustar_anchos_columnas, escribir_enlace_inicio, escribir_nota,
    escribir_seccion, escribir_subtitulo, escribir_tabla, escribir_tarjeta,
    escribir_titulo, formatear_pct, guardar, normalizar_piso,
    ocultar_columnas_internas, orden_piso,
)

# ---------------------------------------------------------------------------
# CONFIGURACION - ajustar aqui si algo cambia en los datos de entrada
# ---------------------------------------------------------------------------

HOJA_POR_DEFECTO = "Detalle de Entregas"

COLUMNAS_REQUERIDAS = [
    "Responsable", "Entrega", "Habitación", "Ubicación", "Piso",
    "Fecha Entrega", "Hora Entrega", "Botellas de agua x tipo",
    "Cumplimiento", "Novedad",
]

CARPETA_SALIDA_POR_DEFECTO = "reportes"

# En el Excel las entregas vienen todas en mayusculas pero con variantes
# ("COMIDA (HIPOGLUCIDAS)", "INFUSIONES MAÑANA"). Se agrupan por el nombre
# principal de la comida para que las variantes hipoglucidas se sumen a su
# grupo en lugar de crear una hoja distinta cada una.
#
# Si un mes nuevo trae un tipo de comida nuevo, cae en "Otros" y el script
# avisa en consola; hay que agregar la regla aqui.
ORDEN_ENTREGAS = [
    "Desayuno", "Almuerzo", "Comida", "Once", "Refrigerio",
    "Infusiones", "Nieves", "Otros",
]

# Palabras que identifican cada tipo de entrega (se comparan en mayusculas y
# sin tildes). El orden importa: la primera que coincide gana.
REGLAS_ENTREGA = [
    ("Infusiones", ("INFUSION",)),
    ("Desayuno", ("DESAYUNO", "CHEQUEO EJECUTIVO DESAYUNO")),
    ("Almuerzo", ("ALMUERZO",)),
    ("Once", ("ONCES", "NUEVES", "MERIENDA")),
    ("Refrigerio", ("REFRIGERIO",)),
    ("Comida", ("COMIDA", "CENA")),
    # "SALAS DE CIRUGIA SCX" no es una comida sino un destino: la bandeja va a
    # las salas de cirugia. Se agrupa con Comida para que esas entregas no
    # queden sueltas en "Otros".
    ("Comida", ("SALAS DE CIRUGIA", "QUIROFANO", "CIRUGIA SCX")),
]

# ---------------------------------------------------------------------------
# UTILIDADES
# ---------------------------------------------------------------------------

def _normalizar_para_comparar(valor):
    texto = str(valor).strip().upper()
    sin_acentos = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in sin_acentos if not unicodedata.combining(c))


def clasificar_entrega(entrega):
    """Nombre corto del tipo de comida, quitando el "(...)" y los codigos
    internos, para agrupar variantes bajo un mismo nombre."""
    texto = _normalizar_para_comparar(entrega)
    if not texto or texto == "NAN":
        return "Otros"
    for nombre, palabras in REGLAS_ENTREGA:
        if any(palabra in texto for palabra in palabras):
            return nombre
    return "Otros"


def texto_original(entrega):
    """Como viene la entrega en el Excel, sin limpiar (para el detalle)."""
    return str(entrega).strip()


def ordenar_grupos(nombres, orden=ORDEN_ENTREGAS):
    """Ordena los nombres de entrega segun ORDEN_ENTREGAS: lo que no este en la
    lista (incluido "Otros") queda al final."""
    return sorted(nombres, key=lambda n: orden.index(n) if n in orden else len(orden))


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
    candidatos = [p for p in carpeta.glob("*.xlsx") if not p.name.startswith("~$")]
    if not candidatos:
        sys.exit(
            "No se encontro ningun archivo .xlsx en esta carpeta.\n"
            "Indica la ruta manualmente: python reporte_alimentos.py \"ruta\\archivo.xlsx\""
        )
    return sorted(candidatos, key=lambda p: p.stat().st_mtime, reverse=True)[0]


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


def limpiar_datos(df):
    df = df.copy()
    df["Responsable"] = df["Responsable"].astype(str).str.strip().replace({"nan": "Sin responsable"})
    df["Piso"] = df["Piso"].apply(normalizar_piso)
    df["Habitacion"] = df["Habitación"].astype(str).str.strip().replace({"nan": ""})
    df["Ubicacion"] = df["Ubicación"].astype(str).str.strip().replace({"nan": ""})
    df["Entrega"] = df["Entrega"].apply(texto_original).replace({"": "Sin entrega registrada"})
    df["Tipo de entrega"] = df["Entrega"].apply(clasificar_entrega)
    df["Botellas de agua"] = df["Botellas de agua x tipo"].astype(str).str.strip().replace({"nan": "", "": ""})
    df["Cumple"] = df["Cumplimiento"].astype(str).str.strip().eq("Cumple")
    df["Con novedad"] = df["Novedad"].astype(str).str.strip().str.upper().eq("SI")
    df["Mes"] = pd.to_datetime(df["Fecha Entrega"]).dt.to_period("M")
    return df


def periodo_del_reporte(df):
    """Mes con mas registros: es el periodo que da nombre al reporte."""
    periodo = df["Mes"].value_counts().idxmax()
    return periodo.year, periodo.month


# ---------------------------------------------------------------------------
# RESUMEN
# ---------------------------------------------------------------------------

def resumen_grupo(grupo):
    """Metricas de un grupo de entregas (un piso, una entrega, una persona...).

    Aqui no hay duraciones, asi que en vez de tiempo se reporta cuantas
    entregas hubo, cuantas cumplieron y cuantas fueron con novedad.
    """
    total = len(grupo)
    cumplen = int(grupo["Cumple"].sum())
    novedades = int(grupo["Con novedad"].sum())
    pct_cumplimiento = round(100 * cumplen / total, 1) if total else None
    pct_noveldad = round(100 * novedades / total, 1) if total else None
    return pd.Series({
        "registros": total,
        "cumple": cumplen,
        "no_cumple": total - cumplen,
        "pct_cumplimiento": pct_cumplimiento,
        "novedades": novedades,
        "pct_noveldad": pct_noveldad,
    })


def formatear_pct_noveldad(pct):
    return "N/A" if pct is None or pd.isna(pct) else f"{pct:.1f}%"


def color_umbral(pct, thresholds):
    """ thresholds = (verde, amarillo). Devuelve el par de colores para pintar
    una celda segun si el porcentaje pasa el umbral."""
    if pct is None or pd.isna(pct):
        return COLOR_NEUTRO_FONDO, COLOR_NEUTRO_TEXTO
    verde, amarillo = thresholds
    if pct >= verde:
        return COLOR_VERDE_FONDO, COLOR_VERDE_TEXTO
    if pct >= amarillo:
        return COLOR_AMARILLO_FONDO, COLOR_AMARILLO_TEXTO
    return COLOR_ROJO_FONDO, COLOR_ROJO_TEXTO


# El % de novedades se lee al reves que el de cumplimiento: pocas novedades es
# bueno. Por eso los umbrales estan invertidos para que de todos modos rojo =
# Many novedades.
UMBRALES_NOVEDAD = (10, 30)


def formatear_hora(valor):
    """La columna "Hora Entrega" a veces viene como texto "08:30:00" y a veces
    como hora de Excel; se pasa a texto en HH:MM para que se vea igual."""
    if valor is None or pd.isna(valor):
        return ""
    if hasattr(valor, "strftime"):
        return valor.strftime("%H:%M")
    return str(valor).strip()[:5]


def formatear_cantidad(valor):
    """Las botellas de agua vienen como texto; vacio significa que no se
    pidio ninguna."""
    texto = str(valor).strip()
    return texto if texto else "-"


# ---------------------------------------------------------------------------
# CONSTRUCCION DE HOJAS
# ---------------------------------------------------------------------------

def tabla_detalle_registros(df_grupo):
    """Detalle entrega por entrega (una fila por entrega de comida), en el
    orden en que se muestran dentro de las hojas del Excel.

    Vive fuera de construir_hoja_grupo porque la app de escritorio usa la misma
    tabla para mostrar el detalle en pantalla.
    """
    detalle = df_grupo.sort_values(["Fecha Entrega", "Hora Entrega"])
    return pd.DataFrame({
        "Fecha": pd.to_datetime(detalle["Fecha Entrega"]).dt.strftime("%d/%m/%Y"),
        "Hora": detalle["Hora Entrega"].apply(formatear_hora),
        "Responsable": detalle["Responsable"],
        "Piso": detalle["Piso"],
        "Entrega": detalle["Entrega"],
        "Habitacion": detalle["Habitacion"],
        "Ubicacion": detalle["Ubicacion"],
        "Botellas agua": detalle["Botellas de agua"].apply(formatear_cantidad),
        "Cumplimiento": detalle["Cumplimiento"].astype(str).str.strip(),
        "Novedad": detalle["Novedad"].astype(str).str.strip().replace({"nan": "NO"}),
    })


def _tarjetas_resumen(ws, fila, stats, ancho_cols):
    """Tarjetas del resumen. A diferencia del aseo no hay tiempo, asi que se
    muestran entregas, cumplimiento y novedades."""
    color_cumplimiento = color_umbral(stats["pct_cumplimiento"], (UMBRAL_VERDE, UMBRAL_AMARILLO))
    color_noveldad = color_umbral(stats["pct_noveldad"], UMBRALES_NOVEDAD)
    tarjetas = [
        ("Entregas", f"{stats['registros']:,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("Cumple", f"{stats['cumple']:,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("No cumple", f"{stats['no_cumple']:,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("% Cumplimiento", formatear_pct(stats["pct_cumplimiento"]), *color_cumplimiento),
        ("Con novedad", f"{stats['novedades']:,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("% Novedad", formatear_pct_noveldad(stats["pct_noveldad"]), *color_noveldad),
    ]
    ancho_tarjeta = max(1, ancho_cols // len(tarjetas))
    col = 1
    for etiqueta, valor, cf, ct in tarjetas:
        escribir_tarjeta(ws, fila, col, ancho_tarjeta, etiqueta, valor, cf, ct)
        col += ancho_tarjeta
    return fila + 3


def _tabla_resumen(df, columna, pct_noveldad=False):
    """Tabla de resumen por una columna (Entrega, Responsable, Habitacion...).

    Se calcula aparte de la hoja de Excel para que la app de escritorio
    muestre exactamente las mismas cifras.
    """
    tabla = df.groupby(columna, group_keys=False).apply(resumen_grupo, include_groups=False).reset_index()

    salida = pd.DataFrame({
        columna: tabla[columna],
        "Entregas": tabla["registros"].astype(int),
        "Cumple": tabla["cumple"].astype(int),
        "No cumple": tabla["no_cumple"].astype(int),
    })
    if pct_noveldad:
        salida["Con novedad"] = tabla["novedades"].astype(int)
        salida["% Novedad"] = tabla["pct_noveldad"].apply(formatear_pct_noveldad)
    salida["% Cumplimiento"] = tabla["pct_cumplimiento"].apply(formatear_pct)
    salida["_pct_num"] = tabla["pct_cumplimiento"]
    if pct_noveldad:
        salida["_novedad_num"] = tabla["pct_noveldad"]
    salida["_orden"] = tabla["registros"]
    return salida.sort_values("_orden", ascending=False).drop(columns="_orden")


def _escribir_tabla_resumen(ws, fila, df, columna, color_pct=True, pct_noveldad=False):
    """Compatibilidad con las hojas de Excel: mismas columnas que _tabla_resumen."""
    return _tabla_resumen(df, columna, pct_noveldad=pct_noveldad)


def construir_hoja_grupo(wb, titulo, df_grupo, nombre_hoja):
    ws = wb.create_sheet(nombre_hoja)
    ws.sheet_properties.tabColor = "2E75B6"
    ancho_cols = 10

    stats = resumen_grupo(df_grupo)
    registro_columnas = {}

    fila = escribir_titulo(ws, 1, titulo, ancho_cols)
    fila = escribir_enlace_inicio(ws, fila)
    fila = _tarjetas_resumen(ws, fila, stats, ancho_cols)
    fila += 1

    fila = escribir_seccion(ws, fila, "Por tipo de entrega: que se entrego y cuanto cumplio", ancho_cols)
    tabla_entrega = _escribir_tabla_resumen(ws, fila, df_grupo, "Tipo de entrega", pct_noveldad=True)
    fila = escribir_tabla(ws, fila, tabla_entrega, colorear_pct_col="% Cumplimiento", registro_columnas=registro_columnas)
    fila += 1

    fila = escribir_seccion(ws, fila, "Por persona: quien entrego y cuanto cumplio", ancho_cols)
    tabla_persona = _escribir_tabla_resumen(ws, fila, df_grupo, "Responsable")
    fila = escribir_tabla(ws, fila, tabla_persona, colorear_pct_col="% Cumplimiento", registro_columnas=registro_columnas)
    fila += 1

    fila = escribir_seccion(ws, fila, "Por habitacion: cuantas entregas y cuanto cumplio", ancho_cols)
    tabla_habitacion = _escribir_tabla_resumen(ws, fila, df_grupo, "Habitacion")
    fila = escribir_tabla(ws, fila, tabla_habitacion, colorear_pct_col="% Cumplimiento", registro_columnas=registro_columnas)
    fila += 1

    fila = escribir_seccion(ws, fila, "Detalle de todas las entregas del mes en este grupo", ancho_cols)
    fila = escribir_tabla(ws, fila, tabla_detalle_registros(df_grupo), con_autofiltro=True, registro_columnas=registro_columnas)

    ocultar_columnas_internas(ws, registro_columnas)
    ajustar_anchos_columnas(ws)
    return stats


def construir_hoja_inicio(wb, df, ruta_entrada, grupos, stats_por_grupo, mapa_hojas):
    ws = wb.create_sheet("Inicio", 0)
    ws.sheet_properties.tabColor = "1F4E78"
    ancho_cols = 10

    anio, mes = periodo_del_reporte(df)
    fila = escribir_titulo(ws, 1, f"Reporte de Alimentos — {MESES_ES[mes]} {anio}", ancho_cols)
    fila = escribir_subtitulo(
        ws, fila,
        f"Generado el {pd.Timestamp.now().strftime('%d/%m/%Y %H:%M')} a partir de: {ruta_entrada.name}",
        ancho_cols,
    )
    fila += 1

    n_noveldad = int(df["Con novedad"].sum())
    n_piso_vacio = int((df["Piso"] == "Sin piso registrado").sum())
    nota = (
        "Como leer este reporte: cada piso tiene su propia hoja y, dentro de cada piso, una hoja por tipo de "
        "entrega (Desayuno, Almuerzo, Comida, Once, Refrigerio, Infusiones). Cada hoja trae el detalle de fecha, "
        "hora, responsable, habitacion, ubicacion, botellas de agua, cumplimiento y novedad de cada entrega del "
        f"mes. Se incluyen los {len(df):,} registros completos del Excel de origen: ninguno queda fuera."
    )
    if n_noveldad:
        nota += f" Hay {n_noveldad} entregas marcadas con novedad (columna 'Novedad' = SI)."
    if n_piso_vacio:
        nota += f" ({n_piso_vacio} registros no tienen piso asignado; quedan en la hoja 'Datos completos'.)"
    fila = escribir_nota(ws, fila, nota, ancho_cols, alto_filas=3)
    fila += 1

    stats_globales = resumen_grupo(df)
    fila = escribir_seccion(ws, fila, "Resumen del mes completo", ancho_cols)
    fila = _tarjetas_resumen(ws, fila, stats_globales, ancho_cols)
    fila += 1

    # Cumplimiento por tipo de entrega en todo el mes, para comparar de un vistazo.
    fila = escribir_seccion(ws, fila, "Cumplimiento por tipo de entrega en todo el mes", ancho_cols)
    tabla_entregas = _escribir_tabla_resumen(ws, fila, df, "Tipo de entrega", pct_noveldad=True)
    fila = escribir_tabla(ws, fila, tabla_entregas, colorear_pct_col="% Cumplimiento", registro_columnas={})
    fila += 1

    fila = escribir_seccion(ws, fila, "Pisos y entregas — haz clic en \"Ver piso\" para navegar al detalle", ancho_cols)
    filas_tabla = []
    for piso, tipo, titulo, _ in grupos:
        s = stats_por_grupo[(piso, tipo)]
        filas_tabla.append({
            "Piso / Entrega": titulo,
            "Entregas": f"{s['registros']:,}",
            "Cumple": f"{s['cumple']:,}",
            "No cumple": f"{s['no_cumple']:,}",
            "Con novedad": f"{s['novedades']:,}",
            "% Cumplimiento": formatear_pct(s["pct_cumplimiento"]),
            "_pct_num": s["pct_cumplimiento"],
            "Ver piso": "Abrir hoja →",
            "_hoja": mapa_hojas[(piso, tipo)],
        })
    tabla_pisos = pd.DataFrame(filas_tabla)
    fila_tabla_inicio = fila
    registro_columnas = {}
    fila = escribir_tabla(ws, fila, tabla_pisos.drop(columns="_hoja"), colorear_pct_col="% Cumplimiento", registro_columnas=registro_columnas)

    col_ver_piso = list(tabla_pisos.drop(columns="_hoja").columns).index("Ver piso") + 1
    for i, hoja in enumerate(tabla_pisos["_hoja"].tolist()):
        celda = ws.cell(row=fila_tabla_inicio + 1 + i, column=col_ver_piso)
        celda.hyperlink = f"#'{hoja}'!A1"
        celda.font = FUENTE_ENLACE
        celda.alignment = Alignment(horizontal="center")

    ocultar_columnas_internas(ws, registro_columnas)
    ajustar_anchos_columnas(ws)
    return fila


def construir_hoja_datos_completos(wb, df):
    ws = wb.create_sheet("Datos completos")
    ws.sheet_properties.tabColor = "A6A6A6"
    fila = escribir_titulo(ws, 1, "Datos completos del mes (todas las entregas, para referencia)", 11)
    fila = escribir_enlace_inicio(ws, fila)
    detalle = df.sort_values(["Piso", "Fecha Entrega", "Hora Entrega"])
    tabla = tabla_detalle_registros(detalle)
    escribir_tabla(ws, fila, tabla, con_autofiltro=True, con_freeze=True)
    ajustar_anchos_columnas(ws)


# ---------------------------------------------------------------------------
# CONSTRUCCION DEL REPORTE
# ---------------------------------------------------------------------------

def calcular_grupos(df):
    """Reparte las entregas en grupos: uno por piso, y dentro de cada piso uno
    por tipo de entrega presente.

    Devuelve (grupos, mapa_hojas) donde:
      grupos     = lista de (piso, tipo_o_None, titulo, df_grupo)
      mapa_hojas = dict {(piso, tipo): nombre_de_la_hoja}
    """
    pisos = sorted(
        [p for p in df["Piso"].unique() if p != "Sin piso registrado"],
        key=orden_piso,
    )

    grupos = []
    for piso in pisos:
        df_piso = df[df["Piso"] == piso]
        etiqueta_piso = piso if piso in ("Sotano", "Sotano 1") else f"Piso {piso}"

        tipos = ordenar_grupos(df_piso["Tipo de entrega"].unique().tolist())
        for tipo in tipos:
            df_tipo = df_piso[df_piso["Tipo de entrega"] == tipo]
            if tipo == "Otros":
                print(
                    f"AVISO: {len(df_tipo)} entrega(s) del piso {piso} tienen un tipo de comida no "
                    "reconocido y quedaron en 'Otros'. Revisa la columna 'Entrega' de esas filas y "
                    "agrega la regla que falte en REGLAS_ENTREGA."
                )
            grupos.append((piso, tipo, f"{etiqueta_piso} - {tipo}", df_tipo))

    nombres_usados = set()
    mapa_hojas = {}
    for piso, tipo, titulo, _ in grupos:
        base = titulo
        nombre = base[:31]
        sufijo = 1
        while nombre in nombres_usados:
            sufijo += 1
            nombre = f"{base[:28]} {sufijo}"
        nombres_usados.add(nombre)
        mapa_hojas[(piso, tipo)] = nombre

    return grupos, mapa_hojas


def calcular_resumen(df):
    """Todo lo que la app necesita mostrar sin construir el Excel."""
    anio, mes = periodo_del_reporte(df)
    grupos, mapa_hojas = calcular_grupos(df)
    stats_por_grupo = {
        (piso, tipo): resumen_grupo(df_grupo)
        for piso, tipo, _, df_grupo in grupos
    }
    return {
        "anio": anio,
        "mes": mes,
        "grupos": grupos,
        "mapa_hojas": mapa_hojas,
        "global": resumen_grupo(df),
        "stats_por_grupo": stats_por_grupo,
        "por_entrega": {
            tipo: resumen_grupo(df[df["Tipo de entrega"] == tipo])
            for tipo in sorted(df["Tipo de entrega"].unique())
        },
        "tabla_por_entrega": _tabla_resumen(df, "Tipo de entrega", pct_noveldad=True),
        "por_persona": _tabla_resumen(df, "Responsable"),
        "por_habitacion": _tabla_resumen(df, "Habitacion"),
        "sin_piso": int((df["Piso"] == "Sin piso registrado").sum()),
    }


def construir_reporte(df, ruta_entrada):
    wb = Workbook()
    wb.remove(wb.active)

    grupos, mapa_hojas = calcular_grupos(df)

    stats_por_grupo = {}
    for piso, tipo, titulo, df_grupo in grupos:
        stats_por_grupo[(piso, tipo)] = construir_hoja_grupo(
            wb, titulo, df_grupo, mapa_hojas[(piso, tipo)]
        )

    construir_hoja_inicio(wb, df, ruta_entrada, grupos, stats_por_grupo, mapa_hojas)
    construir_hoja_datos_completos(wb, df)

    orden_final = ["Inicio"] + [mapa_hojas[(p, t)] for p, t, _, _ in grupos] + ["Datos completos"]
    wb._sheets.sort(key=lambda ws: orden_final.index(ws.title))
    wb.active = 0
    return wb


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(description="Genera el reporte de entrega de alimentos por piso.")
    parser.add_argument("archivo", nargs="?", help="Ruta al Excel 'Detalle de Entregas' del mes")
    parser.add_argument("--hoja", default=HOJA_POR_DEFECTO, help="Nombre de la hoja dentro del Excel")
    parser.add_argument("--salida", help="Ruta/nombre del archivo de reporte de salida")
    args = parser.parse_args()

    ruta_entrada = encontrar_archivo_entrada(args.archivo)
    print(f"Leyendo: {ruta_entrada}")

    df = limpiar_datos(cargar_datos(ruta_entrada, args.hoja))
    anio, mes = periodo_del_reporte(df)

    wb = construir_reporte(df, ruta_entrada)

    if args.salida:
        ruta_salida = Path(args.salida)
    else:
        nombre = f"Reporte_Alimentos_{anio}-{mes:02d}.xlsx"
        ruta_salida = ruta_entrada.resolve().parent / CARPETA_SALIDA_POR_DEFECTO / nombre

    ruta_final = guardar(wb, ruta_salida)
    print(f"Listo. Reporte guardado en: {ruta_final}")


if __name__ == "__main__":
    main()