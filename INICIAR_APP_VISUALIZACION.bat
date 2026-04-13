@echo off
cd /d "%~dp0"

echo.
echo Iniciando Sistema de Inventario - Visualizacion v1.1...
echo.

if exist "dist\SistemaInventario_Visualizacion_v1.1.exe" (
    start "" "dist\SistemaInventario_Visualizacion_v1.1.exe"
) else (
    .venv\Scripts\python.exe "app_visualizacion\main.py"
)

exit
