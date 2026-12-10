# agents.md — Diario de tareas

> Leer primero `ai.md`. Este archivo registra el estado real del proyecto para
> que cualquier agente (Cline, Claude Code, chat web u otro) retome sin perder
> contexto. Actualizarlo al cerrar cada sesión.

## Estado rápido

- **Fecha:** 2026-12-10
- **Fase:** lavandería migrada al archivo `CONTROL ROPA ENTREGADA EN SERVICIOS
  CTIC(1-740).xlsx` (formato plano) manteniendo el libro `Pesaje ropa`; app y
  reportes con los mismos requisitos que aseo/alimentos, más la vista por mes
  (tabla `por_mes` + desplegable **Mes** con filtro y CLI `--mes`).
- **Estado general:** código compilado, `verificacion_humo.py` con **67 checks
  OK** (CONTROL + tabla/filtro por mes), prueba de UI por script **24/24 OK**
  (incluido el cambio de mes a Noviembre) y CLI filtrada verificada (18 hojas,
  título "Noviembre 2026"). Ejecutable **reconstruido** 2026-12-10
  (59.282.768 bytes, con la vista por mes incluida). Falta confirmación
  visual, prueba en otro equipo y validación del `.exe`.

## 1. Contexto y meta actual

El proyecto entrega reportes mensuales de trazabilidad de **aseo**,
**alimentos** y **lavandería** a partir de los Excel exportados por el sistema
del hospital. La app permite elegir el archivo y la hoja/mes, revisar resumen y
detalle en pantalla, y guardar un Excel navegable.

**Meta de esta fase:** que en la app se vea TODO lo que trae el Excel (las
mismas tablas, organizadas en pestañas por módulo), poder exportar el Excel
filtrado/ordenado, mostrar cuántas desinfecciones terminales ejecutó cada
operaria en Aseo, y renovar la estética de la app conservando el stack
(ttkbootstrap/tkinter).

## 2. Tareas completadas

### 2026-12-10: Vista por mes de lavandería (tabla + filtro)

- **Tabla "Por mes":** nueva `_tabla_por_mes(df)` (Mes, Entregas, Unidades,
  Peso (kg), Áreas, Tipos de prenda; orden cronológico) como clave `por_mes`
  de `calcular_resumen`. Se muestra en la hoja `Inicio` del Excel (sección
  "Entrega por mes — qué se entregó en cada mes", tras las tarjetas globales
  y antes de "Resumen por área") y en la nueva pestaña **Por mes** de la app
  (primera de la lista: Resumen por área, Por mes, Por tipo de prenda, Por
  responsable, Detalle).
- **`filtrar_mes(df, anio, mes)`:** devuelve solo las filas de ese mes o sale
  con `sys.exit` ("No hay registros de lavanderia en...") si está vacío. La
  usan el desplegable de la app y el flag nuevo de CLI `--mes AAAA-MM`.
- **Desplegable "Mes" en la app:** `"filtro_mes": True` solo en
  `SECCIONES["lavanderia"]` (aseo/alimentos no crean el widget). Se llena con
  los meses del archivo tras el primer procesamiento mediante el evento nuevo
  `meses` (emitido desde el hilo con el df completo, antes de filtrar; se
  consume en `_revisar_eventos`). Cambiar el mes relanza el procesamiento
  filtrado: resumen, pestañas, detalle y título salen de ese solo mes
  ("Noviembre 2026 — resumen del mes", sin rango) y el log anota
  "Filtro: Noviembre 2026". El combo se deshabilita mientras procesa y se
  resetea a "Todos los meses" al elegir un archivo nuevo.
- **Guardado:** `_guardar_en_hilo` recibe `mes_filtro` como argumento del
  hilo y filtra tras releer el archivo → el Excel guardado respeta el mes
  elegido y `_nombre_sugerido` queda `Reporte_Lavanderia_2026-11.xlsx`. En
  "Todos los meses" manda el archivo completo (el nombre sigue saliendo del
  mes con más registros).
- **Cifras baseline por mes (CONTROL):** oct 384 entregas / 21.251 unidades /
  11.092,5 kg / 17 áreas; nov 314 / 17.882 / 9.344,9 / 16; dic 42 / 2.321 /
  1.292,1 / 14. Filtrado a noviembre: 1.483 filas de detalle, 18 hojas
  (16 áreas de noviembre + Inicio + Datos completos), título "Reporte de
  Lavandería — Noviembre 2026".
- **Verificación:** `py_compile` OK; `verificacion_humo.py` **67/67 OK** (21
  checks nuevos: por_mes del CONTROL y de agos-25, filtrar_mes oct/nov/dic,
  mes vacío avisa, Inicio con la sección, reporte filtrado con 18 hojas y
  título exacto); prueba de UI por script **24/24 OK** (estado inicial del
  combo, llenado con los 3 meses, cambio a Noviembre con tarjetas
  314/17.882/9.344,9/16/22, pestaña Por mes con 1 fila, detalle 1.483,
  nombre sugerido, vuelta a Todos con 740/41.454/21.729,5/17/22, aseo sin
  combo); CLI `--mes 2026-11` → 18 hojas y título correcto; `reportes/` sin
  residuos.

### 2026-12-10: Lavandería con el archivo CONTROL (formato plano)

- **Nuevo insumo:** `CONTROL ROPA ENTREGADA EN SERVICIOS CTIC(1-740).xlsx`,
  tabla plana de 740 filas (02/10/2026–03/12/2026), 17 áreas, 22 prendas en
  columnas de cantidades, responsable en `NOMBRE AUXILIAR LAVANDERÍA`, **sin
  pesos**. Una sola hoja (`Sheet1`).
- **`reporte_lavanderia.py` ahora detecta el formato solo:** si la hoja trae
  `PESO DE LA PRENDA` usa el lector viejo (secciones); si el encabezado trae
  `AREA / SERVICIO` usa `_cargar_plano`; si no, error que explica los dos
  formatos. Ambos formatos producen el mismo DataFrame de 7 columnas.
- **Pesos heredados:** constante `PESOS_PRENDA` con los 20 pesos del libro
  Pesaje (clave normalizada). `TULA ACOMPAÑANTE` y `FORRO CAMA ACOMPAÑANTE2`
  no tienen peso → 0 kg con aviso único por prenda. La celda `'20@'` (fila
  381) se recupera como 20 con aviso, como en el libro viejo.
- **Responsables normalizados** en `limpiar_datos` (sin tildes ni mayúsculas,
  grafía más frecuente): las 11 grafías del CONTROL quedan en 9 grupos. Efecto
  también en `agos-25`: `por_responsable` pasa de **10 → 9** (une
  `Martha Lucía Rodríguez` / `Martha Lucia Rodriguez`); baseline actualizada en
  `verificacion_humo.py`.
- **Rango de fechas:** clave nueva `rango_fechas` en `calcular_resumen`
  (`"02/10/2026 - 03/12/2026"`, `None` si es un solo mes). El título de Inicio
  y de la app lo muestran; las secciones dicen "del periodo" cuando hay rango.
  El nombre del archivo sigue saliendo del mes con más registros
  (`Reporte_Lavanderia_2026-10.xlsx`).
- **Bug de lectura corregido:** el archivo CONTROL guarda la dimensión de la
  hoja mal (`A1:A1`) y openpyxl en modo `read_only` solo leía esa celda; se
  llama `ws.reset_dimensions()` en `_leer_hoja`.
- **`app_aseo.py`:** título de la sección muestra el rango cuando existe
  (`Octubre 2026 (02/10/2026 - 03/12/2026) — resumen del periodo`); docstring
  actualizado. `SECCIONES["lavanderia"]` sin cambios (tarjetas, columnas y
  pestañas intactas).
- **Verificación:** `py_compile` OK; `verificacion_humo.py` **46/46 OK** (12
  checks nuevos del CONTROL: 3.403 filas detalle, 740 entregas, 41.454
  unidades, 21.729,5 kg, 17 áreas, 22 prendas, 9 responsables, 19 hojas,
  rango, título); prueba de UI (ventana + `_poblar`) OK; CLI con `--salida`
  temporal OK y borrada. `reportes/` sin residuos.

### 2026-11-19: rediseño + KPI terminales + libro Pesaje

- El libro `Pesaje ropa 2026 (1).xlsx` está en la raíz; 12 hojas mensuales.
  Datos reales en `ene-26` a `agos-25`; `sept-25` a `dic-25` son plantillas
  vacías (fechas y responsables prediligenciados, sin cantidades ni entregas).
- **Bug corregido:** `ene-26` trae `NOMBRE AUXILIAR DE ROPA` en la fila del
  área (`ESTERILIZACION`) en vez de en la fila de encabezados de prendas, y el
  lector producía 765.828 "unidades" con peso 0. Ahora la fila de prendas se
  ubica por la celda `ALMOHADA` y el responsable se busca en las filas de
  alrededor; `ene-26` queda en 1.975 registros / 21.419 unidades / 10.722,7 kg,
  coherente con los otros meses. Las hojas vacías siguen avisando "no tiene
  entregas de prendas registradas" (esperado).
- Las cifras de `agos-25` no cambiaron: 1.955 filas de detalle, 23.915
  unidades, 12.805,3 kg, 18 áreas, 20 hojas (responsables: 10 entonces; hoy 9
  tras la normalización de 2026-12-10).

### Aseo: desinfecciones terminales por operaria

- Nueva `tabla_terminales_por_operaria(df)` en `reporte_aseo.py`: cuenta
  tareas `TERMINAL`, `TERMINAL CON PACIENTE` y `TERMINAL SIN PACIENTE` por
  operaria, con total. Se agrupa por nombre sin tildes ni mayúsculas (no
  divide a una misma persona por variantes de captura) y se muestra la grafía
  más frecuente del mes. Verificado con septiembre: 57 operarias, 2.396
  terminales (1.434 + 96 + 866, coincide con el KPI por área ya validado).
- La tabla se incluyó en el Excel (hoja `Inicio` y cada hoja de grupo) y en la
  app (pestaña **Terminales por operaria**).
- `_preparar_terminales` es la base común de los dos KPI de terminales.

### App: todo visible + rediseño completo

- **Se muestran en pantalla las mismas tablas del Excel**, en pestañas por
  módulo (antes solo había tarjetas + grupo + una tabla extra + detalle):
  - Aseo: Resumen, Por área, Por persona, Terminales por área, Terminales por
    operaria, Detalle.
  - Alimentos: Resumen, Por tipo de entrega, Por persona, Por habitación,
    Detalle.
  - Lavandería: Resumen por área, Por tipo de prenda, Por responsable,
    Detalle.
  - Las columnas internas `_pct_num` colorean el % y no se muestran.
- **Rediseño completo** conservando el stack: barra lateral navy con los tres
  informes (navegación por clic, estado por sección conservado), encabezado
  por módulo con línea de acento, tarjetas blancas con franja de acento por
  módulo (aseo verde, alimentos naranja, lavandería azul), Treeview con
  encabezado navy y filas alternadas, paleta definida como constantes.
- `SECCIONES` cambió: la clave `tabla_extra` pasó a la lista `tablas`
  (`titulo`, `clave`, opcional `pct_col`).
- Verificado en la app real (ventana construida y procesamiento completo en
  hilo): Aseo septiembre carga 15.506 registros, 17 grupos y las 4 tablas
  extra; Lavandería agos-25 carga 23.915 unidades y sus 2 tablas. Los totales
  no cambiaron (Aseo 18,9 %, Alimentos 85,8 % de cumplimiento).
- `python -m py_compile` de los 4 archivos: OK.

### Ejecutable

- `dist\Reportes de Trazabilidad.exe` reconstruido el 2026-12-10 con
  PyInstaller 6.22.3 (`--onefile --windowed` vía el `.spec`), 59.282.768
  bytes, con los cambios de lavandería (CONTROL + vista por mes con filtro)
  y la UI incluidos. Se cerraron las instancias que estaban abiertas antes
  de empaquetar. Persiste el aviso del import oculto opcional `jinja2`.

## 3. Tareas en progreso / pendientes

1. **Verificación visual pendiente.** El rediseño compila y el flujo completo
   corre (probado por script con el archivo CONTROL, incluido el desplegable
   Mes), pero no hay evidencia visual confirmada (ni de la app ni de las
   pestañas) ni prueba en un segundo equipo.
2. **Responsables ambiguos del CONTROL:** `Martha y`, `Martha Rodríguez 3` y
   `Martha` quedaron como personas distintas tras la normalización. Convendría
   corregir la captura en el formulario de origen.
3. **Lavandería nov-25 / dic-25 del libro Pesaje.** Llegarán vacías hasta que
   el área diligencie entregas; el flujo del libro sigue activo por si se
   necesita.
4. **Deudas técnicas anotadas** (sin tocar en esta sesión): contadores
   `float` en tarjetas de alimentos, rama `except OSError` con variable no
   ligada en `reporte_aseo.guardar`, respaldo a `Documentos` en inglés.

## 4. Próximos pasos

1. Abrir la app (o el `.exe`) y probar la sección Lavandería con el archivo
   CONTROL: título con rango, tarjetas 740 / 41.454 / 21.729,5 / 17 / 22,
   pestaña **Por mes** con las 3 filas, desplegable **Mes** (cambiar a
   Noviembre → tarjetas 314 / 17.882 / 9.344,9 / 16 / 22 y título sin rango)
   y detalle con las 3.000 filas de pantalla.
2. Guardar desde la app un reporte de prueba con un mes filtrado (nombre
   `_smoke_*` o `_prueba_*`, sin pisar canónicos) y confirmar las 18 hojas
   con el título "Reporte de Lavandería — Noviembre 2026"; en "Todos los
   meses", las 19 hojas con el título que incluye el rango.
3. Probar el `.exe` en el segundo equipo Windows y anotar errores exactos y
   versión de Windows.
4. Si el área cambia pesos de prendas o agrega prendas nuevas al CONTROL,
   actualizar `PESOS_PRENDA` en `reporte_lavanderia.py`.

## 5. Criterio de terminado de esta fase

- `python -m py_compile` sin errores (cumplido).
- Flujo completo verificado en la app real (cumplido por script).
- Verificación visual del rediseño y prueba del `.exe` en otro equipo
  (pendiente).
- Lavandería validada con todos los meses diligenciados hasta hoy
  (pendiente por falta de datos en las hojas de septiembre–diciembre).

## 6. Riesgos y notas de contexto

- **Nombres de operaria:** el KPI por operaria agrupa sin tildes ni mayúsculas
  ("Martha Lucia Rodriguez" ≡ "martha lucía  rodríguez"); puede fusionar
  personas homónimas distintas. Si el área confirma que hay homónimos reales,
  hay que revisar el criterio con negocio antes de publicar cifras. Aplica
  también a los responsables de lavandería desde 2026-12-10.
- **`PESOS_PRENDA` es estático:** los pesos del reporte de lavandería (formato
  plano) salen de esa constante, no del archivo. Si el área cambia un peso o
  agrega una prenda, actualizarla; mientras tanto, lo no listado sale en 0 kg
  con aviso.
- **Hojas con plantilla vacía:** `sept-25` a `dic-25` producen un mensaje de
  error comprensible ("no tiene entregas de prendas registradas"). Es
  intencional; no es un fallo del lector.
- **Reglas de negocio codificadas:** si entra un piso, servicio o tipo de
  comida nuevo, caerá en `"Otros"` y se emitirá un aviso. Revisar el aviso y
  agregar la regla en `REGLAS_SERVICIO_POR_PISO` o `REGLAS_ENTREGA`.
- **Sin Git ni tests:** validar siempre con insumos reales y no pisar
  reportes canónicos (`Reporte_Aseo_2026-09.xlsx`, etc.); usar `_smoke_*`.
- **Datos sensibles:** no subir los Excel a servicios externos.
- **Reportes canónicos:** intactos; solo se generaron pruebas en memoria.
- **Ejecutable:** si se cambia código, reconstruir el `.exe`.
- **Libro Pesaje con rango cruzado:** `agos-25` tiene fechas hasta el
  04/09/2026, así que su título ahora muestra el rango
  `(01/08/2026 - 04/09/2026)`; el nombre del archivo sigue siendo
  `Reporte_Lavanderia_2026-08.xlsx` (mes con más registros).

## 7. Registro de sesiones

| Fecha | Agente | Resumen | Estado |
|---|---|---|---|
| 2026-10-01 | — | Integración final de la UI, generación de reportes agosto/septiembre y build del ejecutable. | Completado |
| 2026-11-03 | opencode | Relevamiento del workspace, creación de `ai.md` y `agents.md`, detección de deuda técnica. | Completado |
| 2026-11-03 | — | Verificación sintética de Lavandería, compilación y reconstrucción del `.exe` con el tercer módulo. | En progreso |
| 2026-11-03 | — | KPI de operarios terminales por servicio/área/clase en pantalla y Excel; validado con septiembre y ejecutable reconstruido. | Completado |
| 2026-11-04 | — | Cierre de la jornada: estado preciso del KPI de Aseo documentado. | Completado |
| 2026-11-19 | opencode | Lavandería con libro real (fix layout `ene-26`); KPI terminales por operaria en Aseo; app rediseñada con barra lateral y todas las tablas visibles; ejecutable reconstruido. Falta verificación visual y prueba en otro equipo. | En progreso |
| 2026-12-10 | opencode | Lavandería migrada al archivo CONTROL (formato plano) con detección automática de formato, pesos heredados (`PESOS_PRENDA`), responsables normalizados y rango de fechas en títulos; 46 checks de humo OK; UI y CLI probadas; `.exe` reconstruido. Falta verificación visual y prueba en otro equipo. | En progreso |
| 2026-12-10 | opencode | Vista por mes de lavandería: tabla `por_mes` en Excel y pestaña nueva, desplegable **Mes** con filtro en la app (evento `meses`, `filtrar_mes` en proceso y guardado) y flag CLI `--mes AAAA-MM`; 67 checks de humo OK, UI 24/24 OK, CLI filtrada OK; `.exe` reconstruido. Falta verificación visual y prueba en otro equipo. | En progreso |
