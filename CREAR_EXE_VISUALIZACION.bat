@echo off
cd /d "%~dp0"

echo.
echo ============================================================
echo   Construccion SistemaInventario Visualizacion v1.1
echo ============================================================
echo.

.venv\Scripts\python.exe build_exe_visualizacion.py

echo.
pause

