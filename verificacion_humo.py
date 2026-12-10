"""
Prueba de humo automatizada del proyecto de reportes de trazabilidad.

Ejecuta, sin intervention del usuario, el flujo completo de los modulos:

    cargar_datos -> limpiar_datos -> calcular_resumen -> construir_reporte -> guardar

y verifica que los cuadros y cifras coincidan con la linea de base conocida
(aseo septiembre 2026, alimentos septiembre 2026, lavanderia agos-25 del libro
Pesaje y lavanderia del archivo CONTROL en formato plano, incluida la tabla
por mes y el filtro de mes con filtrar_mes).

Uso:
    python verificacion_humo.py

Los Excel de salida se escriben en reportes/ con prefijo _smoke_ y se borran al
terminar. No se modifican los Excel de entrada ni los reportes canonicos.
"""

import os
import sys
from pathlib import Path

os.chdir(Path(__file__).resolve().parent)

# 0. Compilacion de los 4 modulos --------------------------------------------
modulos = ["app_aseo.py", "reporte_aseo.py", "reporte_alimentos.py", "reporte_lavanderia.py"]
errores = []
for m in modulos:
    try:
        import py_compile
        py_compile.compile(m, doraise=True)
    except Exception as e:
        errores.append(f"{m}: {e}")

if errores:
    print("FALLO en compilacion:")
    for e in errores:
        print("  -", e)
    sys.exit(1)
print("OK: compilacion de los 4 modulos")

# 1. Aseo -------------------------------------------------------------------
import reporte_aseo as aseo
from pathlib import Path

aseo_src = Path("Detalle de Entrega septiembre (2).xlsx")
df_aseo = aseo.limpiar_datos(aseo.cargar_datos(aseo_src, "Detalle de Entrega"))
res_aseo = aseo.calcular_resumen(df_aseo)
g = res_aseo["global"]

checks = []
checks.append(("aseo registros", len(df_aseo), 15506))
checks.append(("aseo grupos", len(res_aseo["grupos"]), 17))
checks.append(("aseo pct", round(g["pct_cumplimiento"], 1), 18.9))
checks.append(("aseo por_area filas", len(res_aseo["por_area"]), 13))
checks.append(("aseo por_persona filas", len(res_aseo["por_persona"]), 61))
tp = res_aseo["terminales_por_operaria"]
checks.append(("aseo operarias filas", len(tp), 57))
checks.append(("aseo total terminales", int(tp["Total terminales"].sum()), 2396))
checks.append(("aseo TERMINAL", int(tp["TERMINAL"].sum()), 1434))
checks.append(("aseo TERMINAL CON PACIENTE", int(tp["TERMINAL CON PACIENTE"].sum()), 96))
checks.append(("aseo TERMINAL SIN PACIENTE", int(tp["TERMINAL SIN PACIENTE"].sum()), 866))

wb = aseo.construir_reporte(df_aseo, aseo_src)
checks.append(("aseo hojas", len(wb.sheetnames), 19))

# Inicio debe tener la seccion de terminales por operaria
ws_inicio = wb["Inicio"]
texto_inicio = " ".join(
    str(c.value) for row in ws_inicio.iter_rows() for c in row if c.value is not None
)
checks.append(("aseo Inicio trae terminales por operaria",
               "cuantas ejecuto cada operaria" in texto_inicio.lower(), True))

# 2. Alimentos --------------------------------------------------------------
import reporte_alimentos as alimentos
alim_src = Path("Detalle de Entregas septiembre 2026.xlsx")
df_alim = alimentos.limpiar_datos(alimentos.cargar_datos(alim_src, "Detalle de Entregas"))
res_alim = alimentos.calcular_resumen(df_alim)
g2 = res_alim["global"]

checks.append(("alimentos registros", len(df_alim), 5029))
checks.append(("alimentos hojas", len(alimentos.construir_reporte(df_alim, alim_src).sheetnames), 26))
checks.append(("alimentos pct", round(g2["pct_cumplimiento"], 1), 85.8))
checks.append(("alimentos tabla_por_entrega filas", len(res_alim["tabla_por_entrega"]), 6))
checks.append(("alimentos por_persona filas", len(res_alim["por_persona"]), 7))
checks.append(("alimentos por_habitacion filas", len(res_alim["por_habitacion"]), 90))

# 3. Lavanderia -------------------------------------------------------------
import reporte_lavanderia as lavanderia
lav_src = Path("Pesaje ropa 2026 (1).xlsx")
df_lav = lavanderia.limpiar_datos(lavanderia.cargar_datos(lav_src, "agos-25"))
res_lav = lavanderia.calcular_resumen(df_lav)
g3 = res_lav["global"]

checks.append(("lavanderia registros", len(df_lav), 1955))
checks.append(("lavanderia unidades", int(g3["unidades"]), 23915))
checks.append(("lavanderia peso kg", round(g3["peso_kg"], 1), 12805.3))
checks.append(("lavanderia areas", int(g3["areas"]), 18))
checks.append(("lavanderia por_prenda filas", len(res_lav["por_prenda"]), 34))
# 9 y no 10: desde la normalizacion de responsables (sin tildes ni mayusculas)
# se unen "Martha Lucia Rodriguez" y "Martha Lucia Rodriguez" en una sola.
checks.append(("lavanderia por_responsable filas", len(res_lav["por_responsable"]), 9))
# agos-25 cruza el 04/09: la tabla por mes trae agosto y septiembre.
checks.append(("lavanderia por_mes filas", len(res_lav["por_mes"]), 2))

wb_lav = lavanderia.construir_reporte(df_lav, lav_src)
checks.append(("lavanderia hojas", len(wb_lav.sheetnames), 20))

# 3b. Lavanderia CONTROL (formato plano) --------------------------------------
ctrl_src = Path("CONTROL ROPA ENTREGADA EN SERVICIOS CTIC(1-740).xlsx")
df_ctrl = lavanderia.limpiar_datos(lavanderia.cargar_datos(ctrl_src, "Sheet1"))
res_ctrl = lavanderia.calcular_resumen(df_ctrl)
g4 = res_ctrl["global"]

checks.append(("lavanderia CONTROL filas detalle", len(df_ctrl), 3403))
checks.append(("lavanderia CONTROL entregas", int(g4["registros"]), 740))
checks.append(("lavanderia CONTROL unidades", int(g4["unidades"]), 41454))
checks.append(("lavanderia CONTROL peso kg", round(g4["peso_kg"], 1), 21729.5))
checks.append(("lavanderia CONTROL areas", int(g4["areas"]), 17))
checks.append(("lavanderia CONTROL prendas", int(g4["prendas"]), 22))
checks.append(("lavanderia CONTROL responsables", int(g4["responsables"]), 9))
checks.append(("lavanderia CONTROL por_prenda filas", len(res_ctrl["por_prenda"]), 22))
checks.append(("lavanderia CONTROL por_responsable filas", len(res_ctrl["por_responsable"]), 9))
checks.append(("lavanderia CONTROL grupos", len(res_ctrl["grupos"]), 17))
checks.append(("lavanderia CONTROL rango", res_ctrl["rango_fechas"], "02/10/2026 - 03/12/2026"))
checks.append(("lavanderia CONTROL mes mayor", res_ctrl["mes"], 10))

wb_ctrl = lavanderia.construir_reporte(df_ctrl, ctrl_src)
checks.append(("lavanderia CONTROL hojas", len(wb_ctrl.sheetnames), 19))
titulo_ctrl = str(wb_ctrl["Inicio"]["A1"].value)
checks.append(("lavanderia CONTROL titulo con rango",
               "02/10/2026 - 03/12/2026" in titulo_ctrl, True))

# 3c. Tabla por mes y filtro de mes ------------------------------------------
pm = res_ctrl["por_mes"]
checks.append(("lavanderia CONTROL por_mes filas", len(pm), 3))
checks.append(("lavanderia CONTROL por_mes primer mes", pm.iloc[0]["Mes"], "Octubre 2026"))
checks.append(("lavanderia CONTROL por_mes oct entregas", int(pm.iloc[0]["Entregas"]), 384))
checks.append(("lavanderia CONTROL por_mes oct unidades", int(pm.iloc[0]["Unidades"]), 21251))
checks.append(("lavanderia CONTROL por_mes nov unidades", int(pm.iloc[1]["Unidades"]), 17882))
checks.append(("lavanderia CONTROL por_mes dic unidades", int(pm.iloc[2]["Unidades"]), 2321))

texto_ctrl_inicio = " ".join(
    str(c.value) for row in wb_ctrl["Inicio"].iter_rows() for c in row if c.value is not None
)
checks.append(("lavanderia CONTROL Inicio trae entrega por mes",
               "entrega por mes" in texto_ctrl_inicio.lower(), True))

df_nov = lavanderia.filtrar_mes(df_ctrl, 2026, 11)
res_nov = lavanderia.calcular_resumen(df_nov)
checks.append(("lavanderia nov filas detalle", len(df_nov), 1483))
checks.append(("lavanderia nov entregas", int(res_nov["global"]["registros"]), 314))
checks.append(("lavanderia nov unidades", int(res_nov["global"]["unidades"]), 17882))
checks.append(("lavanderia nov peso kg", round(res_nov["global"]["peso_kg"], 1), 9344.9))
checks.append(("lavanderia nov areas", int(res_nov["global"]["areas"]), 16))
checks.append(("lavanderia nov mes", res_nov["mes"], 11))
checks.append(("lavanderia nov sin rango", res_nov["rango_fechas"], None))
checks.append(("lavanderia nov por_mes filas", len(res_nov["por_mes"]), 1))

df_oct = lavanderia.filtrar_mes(df_ctrl, 2026, 10)
checks.append(("lavanderia filtrar_mes oct unidades", int(df_oct["Cantidad"].sum()), 21251))
df_dic = lavanderia.filtrar_mes(df_ctrl, 2026, 12)
checks.append(("lavanderia filtrar_mes dic unidades", int(df_dic["Cantidad"].sum()), 2321))

# Un mes sin registros debe salir con aviso claro, no con un error raro.
try:
    lavanderia.filtrar_mes(df_ctrl, 2027, 1)
    aviso_mes_vacio = False
except SystemExit:
    aviso_mes_vacio = True
checks.append(("lavanderia filtrar_mes vacio avisa", aviso_mes_vacio, True))

# Reporte filtrado a un solo mes: titulo exacto y hojas de las areas de noviembre.
wb_nov = lavanderia.construir_reporte(df_nov, ctrl_src)
checks.append(("lavanderia nov hojas", len(wb_nov.sheetnames), 18))
checks.append(("lavanderia nov titulo",
               str(wb_nov["Inicio"]["A1"].value), "Reporte de Lavandería — Noviembre 2026"))

# 4. Guardado de Excel (nombres _smoke_ para no pisar canónicos) -------------
reportes = Path("reportes")
reportes.mkdir(exist_ok=True)

salidas = []
salidas.append((aseo, df_aseo, aseo_src, "_smoke_aseo.xlsx"))
salidas.append((alimentos, df_alim, alim_src, "_smoke_alimentos.xlsx"))
salidas.append((lavanderia, df_lav, lav_src, "_smoke_lavanderia.xlsx"))
salidas.append((lavanderia, df_ctrl, ctrl_src, "_smoke_lavanderia_control.xlsx"))
salidas.append((lavanderia, df_nov, ctrl_src, "_smoke_lavanderia_noviembre.xlsx"))

for mod, df, src, nombre in salidas:
    wb = mod.construir_reporte(df, src)
    destino = reportes / nombre
    final = mod.guardar(wb, destino)
    print(f"OK: {nombre} guardado en {final}")

# 5. Resultado ---------------------------------------------------------------
fallos = [c for c in checks if c[1] != c[2]]
print("\n--- Resultado de la verificacion ---")
for nombre, valor, esperado in checks:
    estado = "OK" if valor == esperado else "FALLO"
    print(f"[{estado}] {nombre}: obtuvo {valor}, esperado {esperado}")

if fallos:
    print(f"\n{len(fallos)} CHECK(S) FALLARON")
    sys.exit(1)

# Limpieza de salidas de humo
for mod, df, src, nombre in salidas:
    p = reportes / nombre
    if p.exists():
        p.unlink()

print("\nTODAS LAS PRUEBAS DE HUMO PASARON. Proyecto estable.")
