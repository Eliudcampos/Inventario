@echo off
title Construccion SistemaInventario.exe v2.0
echo.
echo ============================================================
echo   Construccion SistemaInventario.exe  v2.0
echo ============================================================
echo.

cd /d "%~dp0"

REM Crear carpeta temporal fuera de OneDrive
mkdir C:\Temp\InventarioBuild 2>nul

echo Ejecutando PyInstaller...
echo.

.venv\Scripts\pyinstaller.exe SistemaInventario.spec ^
    --clean ^
    --noconfirm ^
    --distpath="C:\Temp\InventarioBuild\dist" ^
    --workpath="C:\Temp\InventarioBuild\build"

IF %ERRORLEVEL% EQU 0 (
    echo.
    echo Copiando exe al proyecto...
    mkdir dist 2>nul
    copy /Y "C:\Temp\InventarioBuild\dist\SistemaInventario.exe" "dist\SistemaInventario.exe"
    echo.
    echo ============================================================
    echo   BUILD EXITOSO
    echo   Archivo: %~dp0dist\SistemaInventario.exe
    echo ============================================================
) ELSE (
    echo.
    echo ============================================================
    echo   BUILD FALLIDO (codigo %ERRORLEVEL%)
    echo   Revise los mensajes anteriores
    echo ============================================================
)

echo.
pause

