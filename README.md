# Reportes de Trazabilidad

Aplicación de escritorio para generar los **reportes mensuales de trazabilidad** de los servicios de **aseo**, **alimentos** y **lavandería** del hospital: resúmenes, tablas por área/persona/tipo de prenda, detalle registro por registro y un Excel navegable listo para entregar.

![Python](https://img.shields.io/badge/Python-3.10%2B-3776AB?logo=python&logoColor=white)
![Windows](https://img.shields.io/badge/Windows-10%2F11-0078D6?logo=windows&logoColor=white)
![tkinter](https://img.shields.io/badge/UI-tkinter%20%2B%20ttkbootstrap-16324F)

## Qué incluye

- **Tres reportes en una sola app**, con barra lateral para cambiar de módulo:
  - **Aseo** — limpieza por piso y servicio, % de cumplimiento y KPI de desinfecciones terminales por operaria.
  - **Alimentos** — entregas de comida por piso y tipo (cumple / no cumple, novedades).
  - **Lavandería** — prendas entregadas por área y tipo, con peso estimado; funciona con el libro mensual *Pesaje ropa* y con el archivo plano *CONTROL ROPA* (detección automática de formato).
- **Vista por mes** en lavandería: tabla "Por mes" y desplegable que filtra resumen, pestañas, detalle y el Excel guardado.
- **Todo lo que se ve en pantalla se exporta al Excel**: hoja `Inicio` con tarjetas y enlaces de navegación, una hoja por área con sus tablas, y `Datos completos` con autofiltro.
- **Ejecutable empaquetado** (`.exe` sin necesidad de Python en el PC destino).

## Requisitos

- Windows 10/11 (64 bits).
- Python 3.10 o superior (probado con 3.14) y las dependencias:

```powershell
pip install ttkbootstrap pandas openpyxl
```

## Uso

### App de escritorio

```powershell
python app_aseo.py
```

1. Elegir el módulo en la barra lateral (Aseo / Alimentos / Lavandería).
2. **Buscar...** el Excel del mes y elegir la hoja (en lavandería, también el **Mes** si el archivo trae varios).
3. **Generar reporte** → resumen y tablas en pantalla.
4. **Guardar Excel...** → archivo navegable donde se prefiera.

### Consola (CLI)

```powershell
# Aseo y alimentos
python reporte_aseo.py "Detalle de Entrega septiembre (2).xlsx"
python reporte_alimentos.py "Detalle de Entregas septiembre 2026.xlsx"

# Lavandería: libro mensual o archivo CONTROL (formato plano)
python reporte_lavanderia.py "Pesaje ropa 2026 (1).xlsx" --hoja "agos-25"
python reporte_lavanderia.py "CONTROL ROPA ENTREGADA....xlsx" --hoja "Sheet1"
python reporte_lavanderia.py "CONTROL ROPA ENTREGADA....xlsx" --hoja "Sheet1" --mes 2026-11
```

Los reportes se guardan en `reportes/` con nombre `Reporte_<Modulo>_AAAA-MM.xlsx` (o la ruta indicada con `--salida`).

### Verificación de humo

```powershell
python verificacion_humo.py
```

Compila los módulos y valida los totales de referencia con los Excel reales (las salidas se escriben con prefijo `_smoke_` y se borran solas).

## Estructura

| Archivo | Qué es |
|---|---|
| `app_aseo.py` | App de escritorio (tkinter + ttkbootstrap): barra lateral, pestañas, guardado. |
| `reporte_aseo.py` | Lógica y Excel del reporte de aseo. |
| `reporte_alimentos.py` | Lógica y Excel del reporte de alimentos. |
| `reporte_lavanderia.py` | Lógica y Excel del reporte de lavandería (dos formatos de entrada). |
| `verificacion_humo.py` | Prueba automatizada de humo (baseline de cifras). |
| `Reportes de Trazabilidad.spec` | Configuración de PyInstaller para el `.exe`. |
| `ai.md` | Documentación técnica: contratos, reglas de negocio, baseline. |
| `agents.md` | Diario de tareas y estado del proyecto. |

## Construir el ejecutable

```powershell
pyinstaller --noconfirm "Reportes de Trazabilidad.spec"
```

El resultado queda en `dist\Reportes de Trazabilidad.exe`.

## Datos

Los Excel de entrada y los reportes generados contienen **datos sensibles del hospital** y **no se incluyen en este repositorio** (protegidos por `.gitignore`). Este repo contiene solo código y documentación.
