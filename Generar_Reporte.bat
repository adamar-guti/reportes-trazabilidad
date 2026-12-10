@echo off
setlocal
cd /d "%~dp0"

if "%~1"=="" (
    python "reporte_aseo.py"
) else (
    python "reporte_aseo.py" "%~1"
)

echo.
pause
