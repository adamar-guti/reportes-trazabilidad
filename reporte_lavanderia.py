"""
Genera el reporte de lavanderia a partir de los libros de entrega de ropa.

Este modulo soporta dos formatos de entrada y los detecta solo:

1. Libro "Pesaje ropa" (formato por secciones): hoja por mes, con una seccion
   por area del servicio; cada seccion trae filas con la fecha y las
   cantidades por prenda, la fila "PESO DE LA PRENDA" con los pesos unitarios
   y una fila TOTAL que se ignora.

2. Archivo "CONTROL ROPA ENTREGADA EN SERVICIOS CTIC" (formato plano): una
   hoja con una fila por entrega; el area esta en "AREA / SERVICIO", las
   cantidades vienen en columnas (una por tipo de prenda) entre el area y
   "NOMBRE AUXILIAR LAVANDERIA", y no trae pesos: se usan los de la constante
   PESOS_PRENDA, heredada del libro Pesaje.

Ambos formatos producen la misma tabla limpia de entregas:

    Fecha | Area | Prenda | Cantidad | Peso unitario | Peso (kg) | Responsable

y el mismo reporte navegable:

    - Inicio: resumen del periodo, totales por area y por tipo de prenda.
    - Una hoja por area con el detalle de prendas y de entregas.
    - Datos completos: todas las filas, para referencia.

El nombre del archivo de salida sale del mes con mas registros; si el libro
cubre varios meses, el titulo del reporte incluye el rango de fechas completo.

USO
----
    python reporte_lavanderia.py "Pesaje ropa 2026.xlsx" --hoja "agos-25"
    python reporte_lavanderia.py "CONTROL ROPA ENTREGADA....xlsx" --hoja "Sheet1"
    python reporte_lavanderia.py "CONTROL ROPA ENTREGADA....xlsx" --hoja "Sheet1" --mes 2026-11

Si no se indica la hoja, se usa HOJA_POR_DEFECTO. La app de escritorio permite
elegir el archivo y la hoja desde la interfaz.
"""

import argparse
import datetime as dt
import re
import sys
import unicodedata
from pathlib import Path

import pandas as pd
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment

from reporte_aseo import (
    COLOR_TARJETA_FONDO,
    COLOR_TARJETA_TEXTO,
    FUENTE_ENLACE,
    MESES_ES,
    ajustar_anchos_columnas,
    escribir_enlace_inicio,
    escribir_nota,
    escribir_seccion,
    escribir_subtitulo,
    escribir_tabla,
    escribir_tarjeta,
    escribir_titulo,
    guardar,
    ocultar_columnas_internas,
)

# ---------------------------------------------------------------------------
# CONFIGURACION
# ---------------------------------------------------------------------------

# Hoja que se propone al abrir el libro. El usuario puede cambiarla en la app.
# El libro real trae una hoja por mes: ene-26, Feb-26, mar-26, abril-26...
# En el archivo de referencia, agos-25 es la ultima hoja con datos; cuando se
# cargue el mes nuevo, elegir la hoja correspondiente en el desplegable.
HOJA_POR_DEFECTO = "agos-25"

CARPETA_SALIDA_POR_DEFECTO = "reportes"

# Columnas de la tabla limpia que produce cargar_datos. No son columnas del
# Excel de origen: alli la informacion esta repartida en secciones.
COLUMNAS_REQUERIDAS = [
    "Fecha", "Area", "Prenda", "Cantidad", "Peso unitario (kg)", "Responsable",
]

# Columnas minimas del formato plano (archivo CONTROL). Las prendas son las
# columnas de cantidades que van entre "AREA / SERVICIO" y el responsable.
COLUMNAS_REQUERIDAS_PLANO = [
    "AREA / SERVICIO", "Hora de inicio", "NOMBRE AUXILIAR LAVANDERÍA",
]

# Pesos unitarios (kg) por prenda, heredados de la fila "PESO DE LA PRENDA"
# del libro "Pesaje ropa". El archivo plano no trae pesos, asi que el peso del
# reporte se estima con esta tabla (datos de negocio, igual que REGLAS_ENTREGA
# en alimentos). La clave es el nombre de la prenda normalizado (_normalizar):
# mayusculas, sin tildes y con espacios simples. Si el area cambia un peso o
# agrega una prenda nueva, actualizar aqui; mientras tanto, lo que no este
# listado se contabiliza con 0 kg y se emite un aviso.
PESOS_PRENDA = {
    "ALMOHADA": 0.4,
    "BATA MANGA LARGA AISLAMIENTO": 0.32,
    "BATA PACIENTE (KIMONO) ESTANDAR": 0.32,
    "BATA UCI ADULTO": 0.28,
    "COBIJA HOSPITALIZACION": 0.86,
    "COLCHA HOSPITALIZACION": 0.88,
    "FUNDA HOSPITALIZACION": 0.12,
    "SABANA BLANCA HOSPITALIZACION": 0.78,
    "SABANA CAMILLA LISA": 0.56,
    "SABANA MOVIMIENTO": 0.24,
    "TALEGO TELA ROPA SUCIA AMARILLO": 0.22,
    "TALEGO TELA ROPA SUCIA ROJO": 0.14,
    "TOALLA FISIOTERAPIA": 0.4,
    "TOALLA HOSPITALIZACION": 0.4,
    "PIJAMA CENTRAL DE MEZCLAS": 0.38,
    "PIJAMA ENFERMERIA": 0.34,
    "PIJAMA MEDICO": 0.36,
    "FORRO CAMA ACOMPANANTE": 0.4,
    "FUNDA ACOMPANANTE": 0.1,
    "SOBRESABANA ACOMPANANTE": 0.68,
}

# ---------------------------------------------------------------------------
# UTILIDADES DE TEXTO
# ---------------------------------------------------------------------------

def _texto(valor):
    if valor is None:
        return ""
    return str(valor).strip()


def _limpiar_espacios(valor):
    return re.sub(r"\s+", " ", _texto(valor)).strip()


def _normalizar(valor):
    texto = _limpiar_espacios(valor).upper()
    sin_acentos = unicodedata.normalize("NFKD", texto)
    return "".join(c for c in sin_acentos if not unicodedata.combining(c))


def _limpiar_prenda(valor):
    texto = _limpiar_espacios(valor)
    return (
        texto.replace("Ò", "Ó")
        .replace("Ì", "Í")
        .replace("À", "Á")
        .replace("È", "É")
    )


def _limpiar_area(valor):
    return _limpiar_espacios(valor).replace("\n", " ")


def _numero(valor):
    """Convierte a float los valores numericos del Excel; None si no lo es."""
    if valor is None or isinstance(valor, bool):
        return None
    if isinstance(valor, (int, float)):
        return float(valor)
    texto = _texto(valor).replace(",", ".")
    try:
        return float(texto)
    except ValueError:
        return None


def _cantidad(valor, avisos, contexto):
    """Las cantidades son enteras, pero en el origen aparecen celdas como
    'L12' (un error de captura). Se recupera el numero y se avisa.

    En el formato plano las cantidades vienen como texto ('10', '12.0'); si la
    celda es un numero limpio se toma tal cual, sin generar aviso.
    """
    if valor is None or isinstance(valor, bool):
        return 0
    if isinstance(valor, (int, float)):
        return max(0, int(round(float(valor))))

    texto = _texto(valor)
    if not texto:
        return 0
    try:
        return max(0, int(round(float(texto.replace(",", ".")))))
    except ValueError:
        pass
    coincidencia = re.search(r"\d+(?:[.,]\d+)?", texto)
    if coincidencia is None:
        avisos.append(f"{contexto}: valor no numerico '{texto}', se ignora.")
        return 0
    avisos.append(f"{contexto}: valor no numerico '{texto}', se interpreta como {coincidencia.group(0)}.")
    return max(0, int(round(float(coincidencia.group(0).replace(",", ".")))))


def _fecha(valor):
    """Convierte una celda de fecha del libro en pandas.Timestamp."""
    if valor is None:
        return None
    if isinstance(valor, pd.Timestamp):
        return valor
    if isinstance(valor, (dt.datetime, dt.date)):
        return pd.Timestamp(valor)
    if isinstance(valor, (int, float)) and not isinstance(valor, bool):
        try:
            return pd.Timestamp("1899-12-30") + pd.Timedelta(days=float(valor))
        except (ValueError, OverflowError):
            return None
    texto = _texto(valor)
    if not texto:
        return None
    fecha = pd.to_datetime(texto, errors="coerce")
    return None if pd.isna(fecha) else fecha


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
        if not p.name.startswith("~$")
        and any(clave in _normalizar(p.stem) for clave in ("LAVAND", "ROPA", "PESAJE"))
    ]
    if not candidatos:
        sys.exit(
            "No se encontro ningun archivo de lavanderia en esta carpeta.\n"
            "Indica la ruta manualmente: python reporte_lavanderia.py \"ruta\\archivo.xlsx\""
        )
    return sorted(candidatos, key=lambda p: p.stat().st_mtime, reverse=True)[0]


def _leer_hoja(ruta, hoja):
    try:
        wb = load_workbook(ruta, read_only=True, data_only=True)
    except Exception as error:
        sys.exit(f"No se pudo abrir '{ruta.name}': {error}")
    try:
        if hoja not in wb.sheetnames:
            sys.exit(
                f"La hoja '{hoja}' no existe en {ruta.name}.\n"
                "Hojas disponibles: " + ", ".join(wb.sheetnames)
            )
        ws = wb[hoja]
        # Algunos exportadores (el archivo CONTROL) guardan la dimension de la
        # hoja mal (A1:A1) y en modo read_only openpyxl confia en ese registro
        # y solo lee esa celda. Se ignora la dimension para recorrer la hoja
        # completa; sin esto el encabezado sale incompleto.
        if hasattr(ws, "reset_dimensions"):
            ws.reset_dimensions()
        return [list(fila) for fila in ws.iter_rows(values_only=True)]
    finally:
        wb.close()


def _encontrar_layout(filas, hoja):
    """Ubica la fila de pesos y la fila de nombres de prendas.

    En el libro real, la fila de pesos tiene la etiqueta "PESO DE LA PRENDA" y
    justo debajo estan los nombres de las prendas. Se busca de forma flexible
    para tolerar filas en blanco o cambios menores de formato.
    """
    fila_pesos = None
    for i, fila in enumerate(filas[:40]):
        if any(_normalizar(valor) == "PESO DE LA PRENDA" for valor in fila):
            fila_pesos = i
            break
    if fila_pesos is None:
        sys.exit(
            f"La hoja '{hoja}' no tiene el formato esperado de lavanderia: "
            "no se encontro la fila 'PESO DE LA PRENDA'."
        )

    fila_encabezados = None
    for i in range(fila_pesos + 1, min(fila_pesos + 8, len(filas))):
        if any(_normalizar(valor) == "ALMOHADA" for valor in filas[i]):
            fila_encabezados = i
            break
    if fila_encabezados is None:
        # Respaldo: versiones anteriores del libro llevaban los nombres de las
        # prendas en la misma fila que "NOMBRE AUXILIAR DE ROPA".
        for i in range(fila_pesos + 1, min(fila_pesos + 8, len(filas))):
            if any("NOMBRE AUXILIAR" in _normalizar(valor) for valor in filas[i]):
                fila_encabezados = i
                break
    if fila_encabezados is None:
        sys.exit(
            f"La hoja '{hoja}' no tiene la fila de prendas esperada "
            "(se busca la fila que empieza con 'ALMOHADA')."
        )

    col_responsable = None
    for i in range(fila_pesos, min(fila_encabezados + 3, len(filas))):
        for col, valor in enumerate(filas[i]):
            if "NOMBRE AUXILIAR" in _normalizar(valor):
                col_responsable = col
                break
        if col_responsable is not None:
            break

    return fila_pesos, fila_encabezados, col_responsable


def _prendas_del_layout(filas, fila_pesos, fila_encabezados, col_responsable):
    prendas = []
    for col, valor in enumerate(filas[fila_encabezados]):
        nombre = _limpiar_espacios(valor)
        if not nombre:
            continue
        normalizado = _normalizar(nombre)
        if "NOMBRE AUXILIAR" in normalizado:
            continue
        if normalizado in ("PESO DE LA PRENDA", "AREA", "ESTERILIZACION"):
            continue
        peso = _numero(filas[fila_pesos][col]) if col < len(filas[fila_pesos]) else None
        prendas.append((col, _limpiar_prenda(nombre), peso or 0.0))

    if not prendas:
        sys.exit("La hoja no tiene columnas de prendas reconocibles.")
    return prendas, col_responsable


def cargar_datos(ruta, hoja):
    """Lee una hoja y la convierte en una tabla de entregas.

    Detecta el formato automaticamente: si la hoja trae la fila "PESO DE LA
    PRENDA" es el libro Pesaje (secciones por area); si el encabezado trae
    "AREA / SERVICIO" es el archivo CONTROL (tabla plana, una fila por
    entrega). Cualquier otra estructura sale con un error que explica los dos
    formatos soportados.
    """
    filas = _leer_hoja(ruta, hoja)
    if any(_normalizar(valor) == "PESO DE LA PRENDA" for fila in filas[:40] for valor in fila):
        return _cargar_secciones(filas, hoja)
    encabezado = [_normalizar(valor) for valor in (filas[0] if filas else [])]
    if "AREA / SERVICIO" in encabezado:
        return _cargar_plano(filas, hoja)
    sys.exit(
        f"La hoja '{hoja}' de '{ruta.name}' no tiene un formato de lavanderia reconocido.\n"
        "Formatos admitidos: el libro 'Pesaje ropa' (con la fila 'PESO DE LA PRENDA') "
        "y el archivo 'CONTROL ROPA ENTREGADA' (con la columna 'AREA / SERVICIO' en el encabezado)."
    )


def _cargar_plano(filas, hoja):
    """Lector del archivo CONTROL: tabla plana con una fila por entrega.

    Cada fila trae el area, la hora de inicio, el responsable y las cantidades
    por tipo de prenda en columnas. El archivo no incluye pesos, asi que el
    peso unitario se toma de PESOS_PRENDA; las prendas que no esten en esa
    tabla se contabilizan con 0 kg y se avisa una sola vez por prenda.
    """
    if not filas:
        sys.exit(f"La hoja '{hoja}' esta vacia.")

    encabezado = [_texto(valor) for valor in filas[0]]
    normalizados = [_normalizar(valor) for valor in encabezado]

    def _columna(nombre):
        objetivo = _normalizar(nombre)
        for indice, valor in enumerate(normalizados):
            if valor == objetivo:
                return indice
        return None

    faltantes = [nombre for nombre in COLUMNAS_REQUERIDAS_PLANO if _columna(nombre) is None]
    if faltantes:
        encontradas = [texto for texto in encabezado if texto]
        sys.exit(
            f"La hoja '{hoja}' no tiene las columnas requeridas del formato plano: "
            + ", ".join(faltantes)
            + ".\nColumnas encontradas: " + ", ".join(encontradas)
        )

    col_area = _columna("AREA / SERVICIO")
    col_fecha = _columna("Hora de inicio")
    col_responsable = _columna("NOMBRE AUXILIAR LAVANDERÍA")

    # Las prendas son las columnas de cantidades que van entre el area y el
    # responsable; lo que esta antes es metadata del formulario (ID, horas,
    # correo...).
    prendas = []
    for col in range(col_area + 1, col_responsable):
        nombre = _limpiar_espacios(encabezado[col])
        if not nombre:
            continue
        peso_unitario = PESOS_PRENDA.get(_normalizar(nombre), 0.0)
        prendas.append((col, _limpiar_prenda(nombre), peso_unitario))
    if not prendas:
        sys.exit(
            f"La hoja '{hoja}' no tiene columnas de prendas entre "
            "'AREA / SERVICIO' y 'NOMBRE AUXILIAR LAVANDERÍA'."
        )

    registros = []
    avisos = []
    avisos_peso = set()

    for i in range(1, len(filas)):
        fila = filas[i]
        fecha = _fecha(fila[col_fecha] if col_fecha < len(fila) else None)
        if fecha is None:
            avisos.append(f"Fila {i + 1}: sin hora de inicio valida; se omite.")
            continue
        area = _limpiar_area(fila[col_area] if col_area < len(fila) else None)
        if not area:
            avisos.append(f"Fila {i + 1}: sin area/servicio; se omite.")
            continue
        responsable = _limpiar_espacios(
            fila[col_responsable] if col_responsable < len(fila) else None
        ) or "Sin responsable"

        for col, prenda, peso_unitario in prendas:
            valor = fila[col] if col < len(fila) else None
            cantidad = _cantidad(valor, avisos, f"Fila {i + 1}, prenda '{prenda}'")
            if not cantidad:
                continue
            if peso_unitario <= 0 and prenda not in avisos_peso:
                avisos_peso.add(prenda)
                avisos.append(
                    f"Prenda '{prenda}': no tiene peso unitario en PESOS_PRENDA; "
                    "se contara con 0 kg."
                )
            registros.append({
                "Fecha": fecha,
                "Area": area,
                "Prenda": prenda,
                "Cantidad": cantidad,
                "Peso unitario (kg)": peso_unitario,
                "Peso (kg)": cantidad * peso_unitario,
                "Responsable": responsable,
            })

    for aviso in avisos[:20]:
        print(f"AVISO: {aviso}")
    if len(avisos) > 20:
        print(f"AVISO: hay {len(avisos) - 20} aviso(s) mas.")

    if not registros:
        sys.exit(
            f"La hoja '{hoja}' no tiene entregas de prendas registradas.\n"
            "Revisa que el formulario ya tenga cantidades capturadas."
        )

    return pd.DataFrame(registros, columns=[
        "Fecha", "Area", "Prenda", "Cantidad", "Peso unitario (kg)",
        "Peso (kg)", "Responsable",
    ])


def _cargar_secciones(filas, hoja):
    """Lector del libro "Pesaje ropa": una seccion por area, con fechas y
    cantidades por prenda dentro de cada una.

    Se ignoran las filas TOTAL y la tabla resumen de abajo: se suman las filas
    con fecha, que son el detalle real de cada entrega. El peso se calcula con
    la fila "PESO DE LA PRENDA", que es el peso unitario de cada prenda.
    """
    fila_pesos, fila_encabezados, col_responsable = _encontrar_layout(filas, hoja)
    prendas, col_responsable = _prendas_del_layout(filas, fila_pesos, fila_encabezados, col_responsable)

    col_area_fecha = 1  # columna B del libro: area o fecha, segun la fila
    registros = []
    avisos = []
    area = None

    for i in range(fila_encabezados + 1, len(filas)):
        fila = filas[i]
        if col_area_fecha >= len(fila):
            continue

        valor_area_fecha = fila[col_area_fecha]
        fecha = _fecha(valor_area_fecha)

        if fecha is not None:
            if area is None:
                avisos.append(f"Fila {i + 1}: hay una fecha sin area asignada; se omite.")
                continue
            responsable = "Sin responsable"
            if col_responsable is not None and col_responsable < len(fila):
                responsable = _limpiar_espacios(fila[col_responsable]) or responsable
            for col, prenda, peso_unitario in prendas:
                valor = fila[col] if col < len(fila) else None
                cantidad = _cantidad(valor, avisos, f"Fila {i + 1}, prenda '{prenda}'")
                if not cantidad:
                    continue
                registros.append({
                    "Fecha": fecha,
                    "Area": area,
                    "Prenda": prenda,
                    "Cantidad": cantidad,
                    "Peso unitario (kg)": peso_unitario,
                    "Peso (kg)": cantidad * peso_unitario,
                    "Responsable": responsable,
                })
            continue

        nombre_area = _limpiar_espacios(valor_area_fecha)
        if not nombre_area:
            continue
        normalizado = _normalizar(nombre_area)
        if normalizado == "AREA":
            break  # empieza la tabla resumen del final; no es detalle
        if normalizado in ("TOTAL", "PESO DE LA PRENDA"):
            continue
        if normalizado.startswith("CONTROL PESAJE"):
            continue
        area = _limpiar_area(nombre_area)

    for aviso in avisos[:20]:
        print(f"AVISO: {aviso}")
    if len(avisos) > 20:
        print(f"AVISO: hay {len(avisos) - 20} aviso(s) mas de celdas no numericas.")

    if not registros:
        sys.exit(
            f"La hoja '{hoja}' no tiene entregas de prendas registradas.\n"
            "Elige otra hoja del libro o revisa que el mes ya este diligenciado."
        )

    df = pd.DataFrame(registros, columns=[
        "Fecha", "Area", "Prenda", "Cantidad", "Peso unitario (kg)",
        "Peso (kg)", "Responsable",
    ])
    return df


def _responsable_canonico(valores):
    """Une las variantes de captura de una misma persona y devuelve la grafia
    mas frecuente de cada grupo.

    El origen trae una misma persona escrita de varias formas ("Martha
    Rodriguez", "martha rodriguez", "Martha Rodriguez "); agrupar sin tildes
    ni mayusculas evita dividirla en varias filas, igual que los KPI de
    operarias en aseo. La grafia que se muestra es la mas frecuente del grupo.
    """
    conteos = {}
    for valor in valores:
        clave = _normalizar(valor)
        grupo = conteos.setdefault(clave, {})
        grupo[valor] = grupo.get(valor, 0) + 1
    canonico = {clave: max(grupo, key=grupo.get) for clave, grupo in conteos.items()}
    return [canonico[_normalizar(valor)] for valor in valores]


def limpiar_datos(df):
    df = df.copy()
    df["Area"] = df["Area"].astype(str).apply(_limpiar_area).replace(
        {"": "Sin area registrada", "nan": "Sin area registrada"}
    )
    df["Prenda"] = df["Prenda"].astype(str).apply(_limpiar_prenda).replace(
        {"": "Sin prenda", "nan": "Sin prenda"}
    )
    df["Responsable"] = (
        df["Responsable"].astype(str).apply(_limpiar_espacios).replace(
            {"": "Sin responsable", "nan": "Sin responsable"}
        )
    )
    df["Responsable"] = _responsable_canonico(df["Responsable"])
    df["Cantidad"] = pd.to_numeric(df["Cantidad"], errors="coerce").fillna(0).astype(int)
    df["Peso unitario (kg)"] = pd.to_numeric(
        df["Peso unitario (kg)"], errors="coerce"
    ).fillna(0.0)
    df["Peso (kg)"] = df["Cantidad"] * df["Peso unitario (kg)"]
    df["Fecha"] = pd.to_datetime(df["Fecha"], errors="coerce")
    df = df[df["Fecha"].notna()].copy()
    return df


def periodo_del_reporte(df):
    """Mes con mas registros: es el periodo que da nombre al reporte."""
    periodo = df["Fecha"].dt.to_period("M").value_counts().idxmax()
    return periodo.year, periodo.month


def rango_fechas(df):
    """Rango cubierto por el reporte: '02/10/2026 - 03/12/2026'.

    Devuelve None cuando todo el reporte cae en un solo mes, de modo que los
    titulos se mantengan identicos a los de los otros modulos.
    """
    if not len(df):
        return None
    minimo = df["Fecha"].min()
    maximo = df["Fecha"].max()
    if (minimo.year, minimo.month) == (maximo.year, maximo.month):
        return None
    return f"{minimo.strftime('%d/%m/%Y')} - {maximo.strftime('%d/%m/%Y')}"


def _periodo_txt(df):
    """'mes' o 'periodo' segun cuantos meses cubre el reporte; para los
    textos de seccion ("Detalle de todas las entregas del mes/periodo...")."""
    return "periodo" if rango_fechas(df) else "mes"


def filtrar_mes(df, anio, mes):
    """Devuelve solo las filas del mes indicado (filtro de la app y flag --mes).

    Si el mes no tiene registros, sale con un mensaje claro: la app lo
    traduce en un aviso en pantalla.
    """
    periodo = pd.Period(year=anio, month=mes, freq="M")
    filtrado = df[df["Fecha"].dt.to_period("M") == periodo]
    if not len(filtrado):
        sys.exit(
            f"No hay registros de lavanderia en {MESES_ES[mes]} {anio}. "
            "Elige otro mes."
        )
    return filtrado


# ---------------------------------------------------------------------------
# RESUMEN
# ---------------------------------------------------------------------------

def formatear_peso(peso):
    return f"{peso:,.1f}"


def resumen_grupo(grupo):
    """Metricas de un area (o del mes completo)."""
    if not len(grupo):
        return {
            "registros": 0, "unidades": 0, "peso_kg": 0.0, "peso": "0.0",
            "prendas": 0, "areas": 0, "responsables": 0,
        }
    unidades = int(grupo["Cantidad"].sum())
    peso_kg = float(grupo["Peso (kg)"].sum())
    entregas = int(grupo[["Fecha", "Area"]].drop_duplicates().shape[0])
    return {
        "registros": entregas,
        "unidades": unidades,
        "peso_kg": peso_kg,
        "peso": formatear_peso(peso_kg),
        "prendas": int(grupo["Prenda"].nunique()),
        "areas": int(grupo["Area"].nunique()),
        "responsables": int(grupo["Responsable"].nunique()),
    }


def _tabla_por_area(df):
    filas = []
    for area, grupo in df.groupby("Area", sort=False):
        stats = resumen_grupo(grupo)
        filas.append({
            "Área": area,
            "Entregas": stats["registros"],
            "Unidades": stats["unidades"],
            "Peso (kg)": stats["peso"],
            "Tipos de prenda": stats["prendas"],
            "Responsables": stats["responsables"],
        })
    tabla = pd.DataFrame(filas)
    return tabla.sort_values(["Unidades", "Área"], ascending=[False, True])


def _tabla_por_prenda(df, incluir_areas=True):
    filas = []
    for prenda, grupo in df.groupby("Prenda", sort=False):
        stats = resumen_grupo(grupo)
        fila = {
            "Prenda": prenda,
            "Unidades": stats["unidades"],
            "Peso (kg)": stats["peso"],
            "Entregas": stats["registros"],
        }
        if incluir_areas:
            fila["Áreas"] = stats["areas"]
        filas.append(fila)
    tabla = pd.DataFrame(filas)
    return tabla.sort_values(["Unidades", "Prenda"], ascending=[False, True])


def _tabla_por_responsable(df):
    filas = []
    for responsable, grupo in df.groupby("Responsable", sort=False):
        stats = resumen_grupo(grupo)
        filas.append({
            "Responsable": responsable,
            "Entregas": stats["registros"],
            "Unidades": stats["unidades"],
            "Peso (kg)": stats["peso"],
            "Áreas": stats["areas"],
        })
    tabla = pd.DataFrame(filas)
    return tabla.sort_values(["Unidades", "Responsable"], ascending=[False, True])


def _tabla_por_mes(df):
    """Una fila por mes cubierto, en orden cronologico."""
    filas = []
    for periodo, grupo in df.groupby(df["Fecha"].dt.to_period("M"), sort=True):
        stats = resumen_grupo(grupo)
        filas.append({
            "Mes": f"{MESES_ES[periodo.month]} {periodo.year}",
            "Entregas": stats["registros"],
            "Unidades": stats["unidades"],
            "Peso (kg)": stats["peso"],
            "Áreas": stats["areas"],
            "Tipos de prenda": stats["prendas"],
        })
    return pd.DataFrame(filas)


def tabla_detalle_registros(df_grupo):
    """Detalle de entregas: una fila por area, fecha y tipo de prenda."""
    detalle = df_grupo.sort_values(["Fecha", "Prenda", "Responsable"])
    return pd.DataFrame({
        "Fecha": detalle["Fecha"].dt.strftime("%d/%m/%Y"),
        "Hora": detalle["Fecha"].dt.strftime("%H:%M"),
        "Área": detalle["Area"],
        "Prenda": detalle["Prenda"],
        "Cantidad": detalle["Cantidad"],
        "Peso (kg)": detalle["Peso (kg)"].apply(formatear_peso),
        "Responsable": detalle["Responsable"],
    })


# ---------------------------------------------------------------------------
# CONSTRUCCION DE HOJAS
# ---------------------------------------------------------------------------

def _tarjetas_resumen(ws, fila, stats, ancho_cols=10, incluir_areas=True):
    tarjetas = [
        ("Entregas", f"{int(stats['registros']):,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("Unidades", f"{int(stats['unidades']):,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
        ("Peso total (kg)", stats["peso"], COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO),
    ]
    if incluir_areas:
        tarjetas.append(("Áreas", f"{int(stats['areas']):,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO))
    tarjetas.append(("Tipos de prenda", f"{int(stats['prendas']):,}", COLOR_TARJETA_FONDO, COLOR_TARJETA_TEXTO))
    ancho_tarjeta = max(1, ancho_cols // len(tarjetas))
    col = 1
    for etiqueta, valor, fondo, texto in tarjetas:
        escribir_tarjeta(ws, fila, col, ancho_tarjeta, etiqueta, valor, fondo, texto)
        col += ancho_tarjeta
    return fila + 3


def construir_hoja_area(wb, area, df_area, nombre_hoja):
    ws = wb.create_sheet(nombre_hoja)
    ws.sheet_properties.tabColor = "2E75B6"
    ancho_cols = 10
    stats = resumen_grupo(df_area)

    fila = escribir_titulo(ws, 1, area, ancho_cols)
    fila = escribir_enlace_inicio(ws, fila)
    fila = _tarjetas_resumen(ws, fila, stats, ancho_cols, incluir_areas=False)
    fila += 1

    fila = escribir_seccion(ws, fila, "Por tipo de prenda: qué se entregó y cuánto pesó", ancho_cols)
    fila = escribir_tabla(ws, fila, _tabla_por_prenda(df_area, incluir_areas=False))
    fila += 1

    fila = escribir_seccion(ws, fila, "Por responsable: quién registró las entregas", ancho_cols)
    fila = escribir_tabla(ws, fila, _tabla_por_responsable(df_area))
    fila += 1

    fila = escribir_seccion(
        ws, fila,
        f"Detalle de todas las entregas del {_periodo_txt(df_area)} en esta área",
        ancho_cols,
    )
    fila = escribir_tabla(
        ws, fila, tabla_detalle_registros(df_area),
        con_autofiltro=True, con_freeze=False,
    )

    ajustar_anchos_columnas(ws)
    return stats


def construir_hoja_inicio(wb, df, ruta_entrada, grupos, stats_por_grupo, mapa_hojas):
    ws = wb.create_sheet("Inicio", 0)
    ws.sheet_properties.tabColor = "1F4E78"
    ancho_cols = 10

    anio, mes = periodo_del_reporte(df)
    rango = rango_fechas(df)
    titulo = f"Reporte de Lavandería — {MESES_ES[mes]} {anio}"
    if rango:
        titulo += f" ({rango})"
    fila = escribir_titulo(ws, 1, titulo, ancho_cols)
    fila = escribir_subtitulo(
        ws, fila,
        f"Generado el {pd.Timestamp.now().strftime('%d/%m/%Y %H:%M')} a partir de: {ruta_entrada.name}",
        ancho_cols,
    )
    fila += 1

    n_areas = df["Area"].nunique()
    n_prendas = df["Prenda"].nunique()
    cobertura = f" El reporte cubre del {rango}." if rango else ""
    nota = (
        "Cómo leer este reporte: cada área del servicio tiene su propia hoja (usa los enlaces de la "
        "tabla de abajo). Cada hoja trae el detalle por tipo de prenda, por responsable y el registro "
        "de cada entrega. Las cantidades son unidades de prendas; el peso se estima con el peso "
        "unitario de cada prenda."
        f"{cobertura} Se incluyen {len(df):,} registros de detalle, {n_areas} áreas y "
        f"{n_prendas} tipos de prenda."
    )
    fila = escribir_nota(ws, fila, nota, ancho_cols, alto_filas=3)
    fila += 1

    stats_globales = resumen_grupo(df)
    fila = escribir_seccion(ws, fila, f"Resumen del {_periodo_txt(df)} completo", ancho_cols)
    fila = _tarjetas_resumen(ws, fila, stats_globales, ancho_cols)
    fila += 1

    fila = escribir_seccion(
        ws, fila, "Entrega por mes — qué se entregó en cada mes", ancho_cols
    )
    fila = escribir_tabla(ws, fila, _tabla_por_mes(df))
    fila += 1

    fila = escribir_seccion(
        ws, fila,
        "Resumen por área — haz clic en \"Ver área\" para navegar al detalle",
        ancho_cols,
    )
    tabla_area = _tabla_por_area(df)
    tabla_area["Ver área"] = "Abrir hoja →"
    tabla_area["_hoja"] = tabla_area["Área"].map(lambda a: mapa_hojas[(a, None)])
    fila_tabla_inicio = fila
    registro_columnas = {}
    fila = escribir_tabla(
        ws, fila, tabla_area,
        colorear_pct_col=None, registro_columnas=registro_columnas,
    )
    col_ver_area = list(tabla_area.columns).index("Ver área") + 1
    for i, hoja in enumerate(tabla_area["_hoja"].tolist()):
        celda = ws.cell(row=fila_tabla_inicio + 1 + i, column=col_ver_area)
        celda.hyperlink = f"#'{hoja}'!A1"
        celda.font = FUENTE_ENLACE
        celda.alignment = Alignment(horizontal="center")
    ocultar_columnas_internas(ws, registro_columnas)
    fila += 1

    fila = escribir_seccion(
        ws, fila,
        f"Resumen por tipo de prenda en todo el {_periodo_txt(df)}",
        ancho_cols,
    )
    fila = escribir_tabla(ws, fila, _tabla_por_prenda(df))
    fila += 1

    fila = escribir_seccion(
        ws, fila,
        f"Resumen por responsable en todo el {_periodo_txt(df)}",
        ancho_cols,
    )
    fila = escribir_tabla(ws, fila, _tabla_por_responsable(df))

    ajustar_anchos_columnas(ws)
    return fila


def construir_hoja_datos_completos(wb, df):
    ws = wb.create_sheet("Datos completos")
    ws.sheet_properties.tabColor = "A6A6A6"
    fila = escribir_titulo(
        ws, 1,
        f"Datos completos del {_periodo_txt(df)} (todas las entregas, para referencia)",
        11,
    )
    fila = escribir_enlace_inicio(ws, fila)
    detalle = df.sort_values(["Area", "Fecha", "Prenda"])
    escribir_tabla(
        ws, fila, tabla_detalle_registros(detalle),
        con_autofiltro=True, con_freeze=True,
    )
    ajustar_anchos_columnas(ws)


# ---------------------------------------------------------------------------
# CONSTRUCCION DEL REPORTE
# ---------------------------------------------------------------------------

def calcular_grupos(df):
    """Un grupo por area, en el orden en que aparece en el libro de origen.

    Devuelve (grupos, mapa_hojas) donde:
      grupos     = lista de (area, None, titulo, df_area)
      mapa_hojas = dict {(area, None): nombre_de_la_hoja}
    """
    areas = list(dict.fromkeys(df["Area"].tolist()))
    grupos = []
    for area in areas:
        df_area = df[df["Area"] == area]
        grupos.append((area, None, area, df_area))

    nombres_usados = {"Inicio", "Datos completos"}
    mapa_hojas = {}
    for area, _, titulo, _ in grupos:
        base = re.sub(r"[\[\]:*?/\\]", " ", titulo).strip() or "Area"
        nombre = base[:31]
        sufijo = 1
        while nombre in nombres_usados:
            sufijo += 1
            nombre = f"{base[:28]} {sufijo}"
        nombres_usados.add(nombre)
        mapa_hojas[(area, None)] = nombre

    return grupos, mapa_hojas


def calcular_resumen(df):
    """Todo lo que la app necesita mostrar sin construir el Excel."""
    anio, mes = periodo_del_reporte(df)
    grupos, mapa_hojas = calcular_grupos(df)
    stats_por_grupo = {
        (area, None): resumen_grupo(df_area)
        for area, _, _, df_area in grupos
    }
    return {
        "anio": anio,
        "mes": mes,
        # None cuando el reporte cubre un solo mes; la UI lo usa para mostrar
        # el rango completo cuando el archivo trae varios meses.
        "rango_fechas": rango_fechas(df),
        "grupos": grupos,
        "mapa_hojas": mapa_hojas,
        "global": resumen_grupo(df),
        "stats_por_grupo": stats_por_grupo,
        "por_prenda": _tabla_por_prenda(df),
        "por_responsable": _tabla_por_responsable(df),
        "por_mes": _tabla_por_mes(df),
        "sin_piso": 0,
    }


def construir_reporte(df, ruta_entrada):
    wb = Workbook()
    wb.remove(wb.active)

    grupos, mapa_hojas = calcular_grupos(df)
    stats_por_grupo = {}
    for area, _, titulo, df_area in grupos:
        stats_por_grupo[(area, None)] = construir_hoja_area(
            wb, titulo, df_area, mapa_hojas[(area, None)]
        )

    construir_hoja_inicio(wb, df, ruta_entrada, grupos, stats_por_grupo, mapa_hojas)
    construir_hoja_datos_completos(wb, df)

    orden_final = ["Inicio"] + [mapa_hojas[(a, None)] for a, _, _, _ in grupos] + ["Datos completos"]
    wb._sheets.sort(key=lambda ws: orden_final.index(ws.title))
    wb.active = 0
    return wb


# ---------------------------------------------------------------------------
# MAIN
# ---------------------------------------------------------------------------

def main():
    parser = argparse.ArgumentParser(
        description="Genera el reporte de lavanderia por area y tipo de prenda."
    )
    parser.add_argument("archivo", nargs="?", help="Ruta al libro de pesaje de ropa")
    parser.add_argument("--hoja", default=HOJA_POR_DEFECTO, help="Hoja mensual del libro")
    parser.add_argument("--salida", help="Ruta/nombre del archivo de reporte de salida")
    parser.add_argument(
        "--mes",
        help="Filtrar un solo mes (AAAA-MM), p. ej. --mes 2026-11",
    )
    args = parser.parse_args()

    ruta_entrada = encontrar_archivo_entrada(args.archivo)
    print(f"Leyendo: {ruta_entrada}")

    df = limpiar_datos(cargar_datos(ruta_entrada, args.hoja))
    if args.mes:
        try:
            anio_m, mes_m = (int(p) for p in args.mes.split("-"))
            pd.Period(year=anio_m, month=mes_m, freq="M")
        except (ValueError, TypeError):
            sys.exit(f"--mes no es valido: '{args.mes}'. Usa el formato AAAA-MM.")
        df = filtrar_mes(df, anio_m, mes_m)
        print(f"Filtro: {MESES_ES[mes_m]} {anio_m}")
    anio, mes = periodo_del_reporte(df)

    wb = construir_reporte(df, ruta_entrada)

    if args.salida:
        ruta_salida = Path(args.salida)
    else:
        nombre = f"Reporte_Lavanderia_{anio}-{mes:02d}.xlsx"
        ruta_salida = ruta_entrada.resolve().parent / CARPETA_SALIDA_POR_DEFECTO / nombre

    ruta_final = guardar(wb, ruta_salida)
    print(f"Listo. Reporte guardado en: {ruta_final}")


if __name__ == "__main__":
    main()
