@echo off
echo.
echo Configurando Base de Datos...
echo.

cd .venv\src
python setup_database.py

echo.
if %ERRORLEVEL% EQU 0 (
    echo Configuracion completada exitosamente
) else (
    echo Hubo un error durante la configuracion
)

echo.
pause

