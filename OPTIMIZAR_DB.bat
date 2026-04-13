@echo off
echo.
echo Optimizando Base de Datos...
echo.

cd .venv\src
python optimizar_db.py

echo.
if %ERRORLEVEL% EQU 0 (
    echo Optimizacion completada exitosamente
    echo Las consultas ahora seran mucho mas rapidas
) else (
    echo Hubo un error durante la optimizacion
)

echo.
pause


