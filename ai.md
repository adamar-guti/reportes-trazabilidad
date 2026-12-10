# ai.md — Contexto y reglas para agentes de IA

> Fuente de verdad técnica del proyecto. Léelo completo antes de proponer o
> escribir código. El estado del día y las tareas viven en `agents.md`; al
> terminar una sesión, actualiza `agents.md`.

Fecha de este relevamiento: **2026-11-03**.

## 1. Qué es este proyecto

Aplicación de escritorio para Windows que procesa los Excel mensuales
exportados por el sistema de trazabilidad del hospital y genera reportes Excel
navegables (resumen + una hoja por piso/servicio + detalle completo).

Hay tres flujos de negocio, independientes entre sí:

| Flujo | Excel de entrada | Hoja esperada | Salida |
|---|---|---|---|
| Aseo | `Detalle de Entrega <mes>.xlsx` | `Detalle de Entrega` | `Reporte_Aseo_<AAAA-MM>.xlsx` |
| Alimentos | `Detalle de Entregas <mes>.xlsx` | `Detalle de Entregas` | `Reporte_Alimentos_<AAAA-MM>.xlsx` |
| Lavandería | `Pesaje ropa 2026 (1).xlsx` (formato por secciones) o `CONTROL ROPA ENTREGADA EN SERVICIOS CTIC(1-740).xlsx` (formato plano; se detecta solo) | hoja mensual (`agos-25`, ...) o `Sheet1` | `Reporte_Lavanderia_<AAAA-MM>.xlsx` |

El reporte de aseo mide tareas de limpieza por piso/servicio: registros,
tiempo total, tiempo promedio y % de cumplimiento. El de alimentos mide
entregas de comida por piso/tipo: entregas, cumple, no cumple, % de
cumplimiento, novedades y % de novedad. El de lavandería mide prendas
entregadas por área: entregas, unidades, peso estimado y tipos de prenda, con
detalle por prenda, responsable y día.

Los reportes se usan para revisión operativa mensual; los números y los nombres
de hojas son un contrato con las personas que los reciben. No cambiarlos sin
autorización explícita.

## 2. Stack real (verificado en este equipo)

| Componente | Versión / detalle |
|---|---|
| Sistema operativo | Windows (la app usa `os.startfile`; no es multiplataforma) |
| Python | 3.14.7 |
| pandas | 3.0.5 |
| openpyxl | 3.1.5 |
| ttkbootstrap | 2.2.3 |
| PyInstaller | 6.22.3 |
| Empaquetado | `--onefile --windowed` |
| Ejecutable actual | `dist/Reportes de Trazabilidad.exe` (59.280.315 bytes; build 2026-12-10, incluye lavandería formato plano) |

No hay gestor de dependencias declarado (`requirements.txt` / `pyproject.toml`),
ni tests automatizados, ni linter/formatter configurado, ni repositorio Git
inicializado. Cualquier propuesta de agregarlos debe ser incremental y no debe
romper la ejecución actual.

## 3. Estructura real de carpetas

```text
C:\Sabana corregida\
├─ app_aseo.py                      # Interfaz de escritorio (ttkbootstrap)
├─ reporte_aseo.py                  # Lógica, estilos y armado del reporte de aseo
├─ reporte_alimentos.py             # Lógica y armado del reporte de alimentos
├─ reporte_lavanderia.py            # Lógica y armado del reporte de lavandería
├─ Generar_Reporte.bat              # Entrada rápida por consola para aseo
├─ Pesaje ropa 2026 (1).xlsx       # Insumo real de lavanderia (ene-26 a dic-25);
│                                   # sept-25 a dic-25 llegan como plantillas vacias
├─ CONTROL ROPA ENTREGADA EN SERVICIOS CTIC(1-740).xlsx
│                                   # Insumo real de lavanderia en formato plano
│                                   # (740 filas, oct-dic 2026, sin pesos)
├─ Detalle de Entrega agosto.xlsx   # Insumo real de aseo (agosto 2026)
├─ Detalle de Entrega septiembre (2).xlsx
│                                   # Insumo real de aseo (septiembre 2026)
├─ Detalle de Entregas septiembre 2026.xlsx
│                                   # Insumo real de alimentos (septiembre 2026)
├─ Captura de pantalla ...png       # Evidencia visual de la app
├─ reportes\                        # Salidas generadas y locks temporales de Excel
│  ├─ Reporte_Aseo_2026-08.xlsx
│  ├─ Reporte_Aseo_2026-09.xlsx
│  ├─ Reporte_Alimentos_2026-09.xlsx
│  └─ ~$*.xlsx                      # Archivos temporales de Excel; no son reportes
└─ dist\
   └─ Reportes de Trazabilidad.exe  # Build entregable
```

No existen carpetas `src/`, `tests/` ni `docs/`. Los scripts viven en la raíz
del proyecto. No crear subcarpetas nuevas sin una razón concreta y sin
actualizar este documento.

El insumo real de lavandería (`Pesaje ropa 2026 (1).xlsx`) sí está en el
workspace desde 2026-11-19. Contiene 12 hojas mensuales con los datos del año
(ene-26 a `agos-25`; `sept-25` a `dic-25` llegaron como plantillas vacías sin
entregas registradas). Tiene dos variantes de formato: la mayoría de las hojas
llevan `NOMBRE AUXILIAR DE ROPA` en la misma fila de encabezados de prendas
(la fila que empieza en `ALMOHADA`); `ene-26` lo trae en la fila del área
(`ESTERILIZACION`). El lector detecta ambas: la fila de prendas se ubica por
la celda `ALMOHADA` y el responsable se busca en las filas cercanas. No copiarlo
ni versionarlo: contiene datos operativos y nombres del personal.

## 4. Arquitectura

### 4.1 Pipeline de datos

Los tres módulos comparten el mismo flujo conceptual:

```text
Excel de origen
  -> cargar_datos(ruta, hoja)        # valida hoja y columnas requeridas
  -> limpiar_datos(df)               # normaliza, tipa y deriva columnas
  -> calcular_resumen(df)            # datos para la app (sin construir Excel)
  -> construir_reporte(df, ruta)     # Workbook de openpyxl con todas las hojas
  -> guardar(wb, ruta_salida)        # manejo de permisos y colisiones
```

`calcular_resumen` y `construir_reporte` comparten `calcular_grupos` y
`resumen_grupo`, de modo que la pantalla y el Excel muestran las mismas cifras.

### 4.2 Interfaz

`app_aseo.py` es solo presentación. La ventana usa una **barra lateral** de
navegación (Aseo / Alimentos / Lavandería) con el área de trabajo a la derecha;
cada sección se construye una sola vez y `tkraise()` muestra la activa.

- `SECCIONES` es el registro de flujos. Para agregar un reporte se agrega una
  entrada con: módulo, textos, botón, prefijo de archivo, tarjetas, columnas,
  etiqueta de grupo y la lista `tablas`: las tablas adicionales (las mismas del
  Excel) que se mostrarán en pestañas propias. Cada entrada de `tablas` declara
  `titulo`, `clave` (clave del `resumen` que trae el DataFrame) y, opcional,
  `pct_col` para colorear filas según `_pct_num`. Columnas internas con
  prefijo `_` no se muestran. Con `"filtro_mes": True` (solo lavandería) la
  sección crea además el desplegable **Mes**: filtra resumen, pestañas,
  detalle y el Excel guardado con `filtrar_mes`.
- `SeccionInforme` encapsula un flujo completo (archivo, hoja, progreso,
  resumen, detalle, guardado). Cada sección tiene su propio estado.
- El procesamiento pesado corre en un hilo secundario. La comunicación al hilo
  de UI se hace exclusivamente por `queue.Queue` + `after(100, ...)`. Tipos de
  evento: `progreso`, `meses` (meses presentes en el archivo, para llenar el
  desplegable de lavandería; se emite desde el hilo y se consume en la UI),
  `fin` y `guardado`.
- `MAX_FILAS_DETALLE = 3000` limita solo lo que se muestra en pantalla; el Excel
  guardado lleva todos los registros.
- Los estilos de Excel y las funciones de escritura compartidas viven en
  `reporte_aseo.py`; `reporte_alimentos.py` y `reporte_lavanderia.py` los
  importan. No duplicar estilos.
- La identidad visual (paleta NAVY/FONDO/TARJETA/LINEA/TEXTO/MUTE y `ACENTO`
  por módulo) está definida como constantes al inicio de `app_aseo.py`; los
  estilos del `Treeview` se registran una vez en `_configurar_estilos()`.
  No introducir colores sueltos.

### 4.3 Contrato de los módulos de reporte

Mantener estables estas funciones y constantes, porque la UI y los scripts CLI
dependen de ellas:

- `HOJA_POR_DEFECTO`, `COLUMNAS_REQUERIDAS`, `MESES_ES`
- `UMBRAL_VERDE`, `UMBRAL_AMARILLO` (aseo) y `UMBRAL_AMARILLO`/`UMBRAL_VERDE`
  reutilizados en alimentos
- `cargar_datos`, `limpiar_datos`, `calcular_resumen`, `construir_reporte`,
  `guardar`
- `tabla_detalle_registros`, `resumen_grupo`, `formatear_pct` (aseo/alimentos)
- `formatear_pct_noveldad` (alimentos; el nombre con el typo `noveldad` es
  intencional y ya se usa desde la UI: no renombrar sin migrar todo)
- Lavandería: `formatear_peso`; su `global` usa `registros`, `unidades`,
  `peso_kg`, `peso`, `prendas`, `areas` y `responsables`; además entrega
  `por_prenda` para la tabla extra de la UI. Constantes nuevas desde
  2026-12-10: `PESOS_PRENDA` (pesos unitarios del formato plano),
  `COLUMNAS_REQUERIDAS_PLANO` y `rango_fechas(df)`. Desde la vista por mes:
  `filtrar_mes(df, anio, mes)` (devuelve solo ese mes; `sys.exit` con aviso si
  está vacío; la usan el desplegable de la app y el flag `--mes AAAA-MM` de
  CLI) y la tabla `_tabla_por_mes(df)` (Mes, Entregas, Unidades, Peso (kg),
  Áreas, Tipos de prenda; orden cronológico).

Las estructuras de `resumen` también son contrato: `anio`, `mes`, `grupos`,
`mapa_hojas`, `global`, `stats_por_grupo`, `sin_piso` y, en alimentos,
`por_entrega`, `tabla_por_entrega`, `por_persona` y `por_habitacion`; en
lavandería, `por_prenda`, `por_responsable`, `por_mes` y `rango_fechas` (`None`
cuando el reporte cubre un solo mes; la UI lo usa para mostrar el rango); en
Aseo, `terminales_por_area`, `terminales_por_operaria`, `por_area`, `por_persona` y
`aviso_terminales`. Las tablas de la app llevan `_pct_num` como columna interna
para colorear el % de cumplimiento; la UI no la muestra.

### 4.4 Reglas de negocio que no se deben romper

- Aseo: los pisos 3 y 5 se dividen por servicio; el piso 4 es un único servicio
  (`Centro Investigacion`). Las reglas están en `REGLAS_SERVICIO_POR_PISO`,
  `SERVICIO_UNICO_POR_PISO` y `ORDEN_SERVICIOS_POR_PISO`.
- Alimentos: se agrupa por tipo de entrega con `REGLAS_ENTREGA` y
  `ORDEN_ENTREGAS`; las variantes se normalizan sin tildes y en mayúsculas.
- Lavandería: cada hoja mensual tiene secciones por área; la columna B contiene
  el área en la fila de cabecera de sección y la fecha en las filas de detalle.
  Las filas `TOTAL` y la tabla resumen final (empieza en `ÁREA`) no son
  detalle: se ignoran. El peso se calcula como cantidad × peso unitario de la
  fila `PESO DE LA PRENDA`.
- Lavandería: el libro trae dos variantes de cabecera. La fila de prendas se
  ubica por la celda `ALMOHADA` (no por `NOMBRE AUXILIAR DE ROPA`, que en
  `ene-26` viene en la fila del área, `ESTERILIZACION`); el responsable se
  busca en las filas alrededor de los encabezados. Las celdas de cantidad no
  numéricas se recuperan con el primer número encontrado y se emite un aviso.
- Lavandería (formato plano del archivo CONTROL, desde 2026-12-10):
  `cargar_datos` detecta el formato solo (`PESO DE LA PRENDA` → secciones;
  `AREA / SERVICIO` en el encabezado → plano). En el formato plano las prendas
  son las columnas entre `AREA / SERVICIO` y `NOMBRE AUXILIAR LAVANDERÍA`; el
  peso unitario sale de la constante `PESOS_PRENDA` (el archivo no lo trae) y
  lo no listado se contabiliza con 0 kg avisando una vez por prenda. El
  archivo puede cubrir varios meses: `periodo_del_reporte` sigue eligiendo el
  mes con más registros para el nombre del archivo, y `rango_fechas` informa
  el rango completo para el título. Ojo: el archivo tiene la dimensión de la
  hoja corrupta (`A1:A1`); `_leer_hoja` llama `reset_dimensions()` antes de
  leer, sin eso solo se lee la celda A1.
- Lavandería (filtro de mes, desde 2026-12-10): el desplegable **Mes** de la
  app se llena con los meses presentes en el archivo (evento `meses`, emitido
  desde el hilo de proceso con el df completo, antes de filtrar). Al elegir un
  mes, `_procesar` aplica `filtrar_mes` antes de `calcular_resumen`, así
  resumen, pestañas, detalle y título salen de ese solo mes (sin rango). Al
  guardar, `_guardar_en_hilo` recibe `mes_filtro` como argumento y filtra
  igual: el Excel guardado respeta la selección y `_nombre_sugerido` queda en
  el mes elegido (`Reporte_Lavanderia_2026-11.xlsx`). En "Todos los meses"
  manda el archivo completo y el nombre sigue saliendo del mes con más
  registros. La hoja `Inicio` del Excel siempre trae la sección "Entrega por
  mes" con la tabla `_tabla_por_mes`.
- Lavandería: los responsables se agrupan sin tildes ni mayúsculas en
  `limpiar_datos` (misma regla que las operarias de aseo) y se muestra la
  grafía más frecuente del grupo. Vale para ambos formatos: en `agos-25` unió
  dos grafías de una misma persona (10 → 9 responsables).
- Cualquier valor que no encaje en las reglas cae en `"Otros"` y debe emitir un
  aviso por consola. No silenciar ese aviso: es la señal para agregar la regla
  faltante. (No aplica a lavandería: allí no hay catálogo de áreas ni tipos de
  prenda; se usan los nombres tal como vienen en el libro.)
- Aseo: duraciones mayores a `UMBRAL_HORAS_ATIPICO = 8` horas se excluyen de
  tiempo total/promedio, pero siguen contando como registros. No cambiar ese
  criterio sin validarlo con negocio.
- Aseo: los KPI de operarios en terminales agrupan por servicio (`Ubicacion`),
  `Area` y clase. `TERMINAL`, `TERMINAL CON PACIENTE` y
  `TERMINAL SIN PACIENTE` son categorías distintas. La suma cuenta las
  cantidades declaradas por tarea (no personas únicas); el promedio usa solo
  tareas con cantidad registrada y las faltantes se reportan aparte.
  `Cumplimiento` se conserva como valor del sistema y no se usa para inferir si
  el tiempo de una terminal fue correcto.
- Aseo: `tabla_terminales_por_operaria` cuenta cuántas tareas terminales
  ejecutó cada operaria, con las tres clases por separado y un total. La
  operaria se agrupa sin tildes ni mayúsculas/minúsculas (una misma persona no
  se divide por variantes de captura) y se muestra la grafía más frecuente.
  La tabla aparece en el Excel (hojas de grupo e Inicio) y en la app.
- Colores de cumplimiento: verde `>= 60 %`, amarillo `>= 35 %`, rojo por
  debajo. Novedades en alimentos: pocas es bueno (`UMBRALES_NOVEDAD = (10, 30)`).
- Nombres de hojas: `Inicio` primero, hojas de grupo en el orden de negocio,
  `Datos completos` al final. El nombre de hoja se recorta a 31 caracteres y se
  desambigua con sufijo numérico.

## 5. Reglas de Oro (no negociables)

1. **No modificar los Excel de entrada.** Son evidencia del mes. Para pruebas,
   trabajar sobre copias temporales.
2. **No cambiar contratos de salida** (nombres de archivo, nombres de hojas,
   columnas, umbrales, métricas) sin autorización explícita del dueño del
   proyecto.
3. **Toda cifra mostrada debe salir de los mismos cálculos que el Excel.**
   Pantalla y archivo no pueden divergir; reutilizar `calcular_resumen` y
   `resumen_grupo`.
4. **La UI nunca se toca desde un hilo secundario.** Solo el hilo principal
   actualiza widgets; los hilos de trabajo publican eventos en la cola.
5. **No agregar dependencias en silencio.** Si una dependencia es inevitable,
   actualizar también el comando de PyInstaller y documentarla.
6. **Mantener el idioma y el formato.** Textos de usuario, docstrings, mensajes
   de error, comentarios y nombres de dominio van en español; los reportes
   conservan su estética y estructura.
7. **Errores comprensibles, nunca silenciosos.** Un fallo de datos debe decir
   qué archivo, qué hoja o qué columna falta y cómo corregirlo.
8. **Cambios pequeños y verificables.** No reescribir módulos completos ni
   "modernizar" sin tests que respalden el cambio.
9. **Datos sensibles.** Los Excel contienen nombres de responsables, pisos,
   habitaciones y novedades. No subirlos a servicios externos ni incluirlos en
   prompts, logs o capturas públicas.
10. **Las reglas de negocio son datos, no código disperso.** Si aparece una
    variante nueva de piso, servicio o tipo de entrega, agregarla a la tabla de
    reglas correspondiente; no meter condicionales sueltos en el pipeline.
11. **Windows es el destino.** No introducir APIs nuevas que rompan la
    ejecución en Windows ni asumir rutas POSIX.
12. **Actualizar `agents.md` al cerrar la sesión** con lo hecho, lo pendiente y
    los hallazgos, para que el siguiente agente no repita trabajo.

## 6. Estilo de código

- Python idiomático, sin frameworks adicionales a los ya usados.
- **Tipado:** el código actual no usa type hints. No anotar todo de golpe. Si se
  agregan anotaciones, hacerlo solo en funciones nuevas y sin cambiar las
  firmas existentes. Usar tipos nativos modernos (`list[str]`, `dict[str, int]`)
  cuando se decida anotar.
- **Nombres:** `snake_case` para funciones/variables, `UPPER_SNAKE_CASE` para
  constantes, `PascalCase` para clases, prefijo `_` para helpers privados.
  Nombres de dominio en español (`ruta`, `hoja`, `piso`, `grupo`, `stats`,
  `detalle`). Evitar abreviaturas opacas.
- **Docstrings:** en español; explicar qué hace la función y, cuando importa,
  por qué existe. Las funciones de escritura de Excel y las reglas de negocio
  deben quedar documentadas.
- **Comentarios:** en español, orientados al "por qué" (decisiones, casos
  raros, límites). No comentar lo obvio. No borrar comentarios que explican
  problemas reales ya resueltos.
- **Funciones:** preferir funciones pequeñas, con una responsabilidad, y
  reutilizar los helpers existentes (`escribir_tabla`, `resumen_grupo`,
  `ajustar_anchos_columnas`, etc.).
- **pandas:** operar vectorizado; evitar `iterrows()` salvo en la escritura de
  Excel, donde ya es el patrón establecido. Hacer `df.copy()` antes de mutar.
  Normalizar texto con `str.strip()`, `replace({"nan": ""})` y utilidades de
  comparación sin tildes.
- **openpyxl:** centralizar estilos y helpers en `reporte_aseo.py`. No repetir
  colores ni fuentes en cada módulo.
- **CLI:** `argparse` solo en los `main()` de los módulos; los helpers no deben
  imprimir ni salir por su cuenta salvo los errores de datos esperados.

## 7. Manejo de errores

- **Errores esperados de datos** (archivo inexistente, hoja incorrecta,
  columnas faltantes): `sys.exit` con un mensaje accionable en español. La UI
  captura `SystemExit` y lo muestra al usuario.
- **Errores inesperados en hilos de trabajo:** capturar `Exception`, enviar por
  la cola un evento `("fin" | "guardado", None, salida, f"{tipo}: {mensaje}")`
  y restaurar el estado de la UI (`_bloquear(False)`, barra en 0, mensaje).
- **Nunca** usar `except:` desnudo. El único `except ...: pass` aceptable es el
  `queue.Empty` del bombeo de eventos.
- **Guardado de Excel:** `guardar` maneja `PermissionError` de dos formas:
  guarda una copia con hora en el nombre y, si tampoco puede, cae a la carpeta
  de documentos. La UI debe usar la ruta realmente devuelta, no la solicitada.
- **No perder el trabajo del usuario:** si falla el guardado, no sobrescribir,
  informar la ruta alternativa y dejar el resumen en pantalla intacto.
- **Validación temprana:** validar archivo y hoja antes de lanzar el hilo;
  `cargar_datos` valida las columnas requeridas.

## 8. UI y componentes

- Tema `flatly`, fuente `Segoe UI`; tamaños y colores definidos como constantes
  al inicio de `app_aseo.py`. No introducir colores sueltos.
- Cada flujo nuevo se declara en `SECCIONES` (texto, tarjetas, columnas y la
  lista `tablas`; con `filtro_mes` agrega el desplegable Mes). No crear
  pestañas "a mano" por fuera de ese registro.
- Los botones dependen de `_bloquear` y de `resumen_actual`; no habilitar
  "Guardar Excel" sin un resumen válido.
- El bombeo de eventos debe reprogramarse siempre con
  `after(100, self._revisar_eventos)`; olvidarlo deja la app colgada en
  "Procesando...".
- Los logs de la UI son para diagnóstico y avisos; no volcar datos personales
  innecesarios.
- La rueda del ratón tiene manejo propio por widget (`_rueda_interna`); no
  simplificarlo sin probar las áreas con scroll (resumen, resumen extra,
  detalle y log; según el flujo puede no haber resumen extra).

## 9. Flujo de trabajo recomendado para un agente

1. Leer `ai.md` y `agents.md` completos.
2. Identificar el flujo afectado (aseo, alimentos o UI compartida) y localizar
   las funciones/constantes involucradas.
3. Reproducir el comportamiento actual con los Excel reales antes de cambiar
   nada. Guardar los números observados.
4. Hacer el cambio mínimo. Mantener nombres, contratos y estilo.
5. Verificar sintaxis y ejecutar una prueba de humo sobre una copia o con
   `--salida` a un archivo temporal.
6. Revisar que los totales sigan cuadrando (`len(df)`, grupos, % de
   cumplimiento) y que no queden archivos `~$` ni salidas de prueba en
   `reportes/`.
7. Actualizar `agents.md` con: qué se hizo, qué se verificó, qué quedó
   pendiente y qué riesgos se detectaron.

## 10. Verificación mínima

No hay suite de tests. La verificación actual es manual y debe hacerse con los
insumos reales:

```powershell
python -m py_compile app_aseo.py reporte_aseo.py reporte_alimentos.py reporte_lavanderia.py

# Prueba de humo automatizada (sin pisar los reportes canónicos):
python verificacion_humo.py

# Reporte de lavandería filtrado a un solo mes (CLI):
python reporte_lavanderia.py "CONTROL ROPA ENTREGADA EN SERVICIOS CTIC(1-740).xlsx" --hoja Sheet1 --mes 2026-11 --salida "reportes\_prueba_mes.xlsx"

# Prueba de la interfaz:
python app_aseo.py
```

Baseline conocido de septiembre 2026 (usar como referencia de regresión):

| Reporte | Registros | Hojas | Métricas globales |
|---|---:|---:|---|
| Aseo septiembre 2026 | 15.506 | 19 | 3778h 51m total; 14m 38s promedio; 18,9 % cumplimiento; 10 sin piso |
| Aseo agosto 2026 | 14.643 | 19 | 3214h 25m total; 13m 11s promedio; 16,6 % cumplimiento; 2 sin piso |
| Alimentos septiembre 2026 | 5.029 | 26 | 4.314 cumple; 715 no cumple; 85,8 % cumplimiento; 132 novedades; 2,6 % novedad |
| Lavandería agosto 2026 (agos-25) | 1.955 | 20 | 23.915 unidades; 12.805,3 kg; 18 áreas; 9 responsables (10 antes de la normalización) |
| Lavandería CONTROL oct–dic 2026 | 3.403 | 19 | 740 entregas; 41.454 unidades; 21.729,5 kg; 17 áreas; 22 prendas; 9 responsables; rango 02/10/2026–03/12/2026; por_mes: oct 384/21.251/11.092,5, nov 314/17.882/9.344,9, dic 42/2.321/1.292,1 (entregas/unidades/kg) |
| Lavandería CONTROL filtrado a noviembre | 1.483 | 18 | 314 entregas; 17.882 unidades; 9.344,9 kg; 16 áreas; 22 prendas; sin rango; título "Reporte de Lavandería — Noviembre 2026" |

Si un cambio altera estos números, debe ser intencional y estar justificado en
`agents.md`.

## 11. Deuda técnica y límites conocidos

- Sin tests automatizados, sin `requirements.txt`, sin Git y sin linter.
- `reporte_alimentos.resumen_grupo` devuelve contadores como `float` por el
  `pd.Series` mixto; en el Excel de septiembre las tarjetas salen como
  `5,029.0` en lugar de `5,029`. Corregir el formateo sin cambiar las métricas.
- En `reporte_aseo.guardar`, la rama `except OSError` imprime una variable
  `error` que no está ligada en ese bloque; corregir a `except OSError as error`
  al tocar esa función.
- El respaldo de guardado usa `Path.home() / "Documentos"`, que puede crear una
  carpeta distinta de `Documents` en Windows en inglés. Validar antes de
  confiar en esa ruta.
- `construir_reporte` reordena con `wb._sheets` (API privada de openpyxl). Si se
  actualiza openpyxl, probar el orden de hojas; alternativa: fijar versión.
- La detección automática de archivo en CLI es ambigua cuando conviven varios
  Excel en la raíz (hoy hay tres). Para pruebas y operación, pasar la ruta
  explícita. No cambiar el criterio sin validar con el usuario.
- La app es Windows-only y el `.exe` es un onefile grande; cualquier dependencia
  nueva aumenta el tamaño y el tiempo de arranque.
- `pct_noveldad` (typo) es parte del contrato actual entre módulo y UI.
- Los `~$*.xlsx` en `reportes/` son locks de Excel; no son salidas y no deben
  borrarse con Excel abierto.
- `PESOS_PRENDA` (lavandería) es una tabla estática de datos de negocio: si el
  área cambia pesos o agrega prendas al archivo CONTROL, hay que actualizarla;
  el resto del flujo no depende de archivos externos adicionales.

## 12. Handoff entre agentes

Al cambiar de agente:

1. Pasar `ai.md` y `agents.md` como contexto obligatorio.
2. Revisar en `agents.md` la fecha, el estado y los próximos pasos.
3. No asumir que el workspace está limpio: verificar archivos nuevos, reportes
   generados y locks antes de empezar.
4. Al terminar, dejar `agents.md` actualizado con evidencia concreta (comandos,
   rutas, cifras y pendientes).
