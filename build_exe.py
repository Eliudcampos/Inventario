"""
build_exe.py - Script para construir SistemaInventario.exe
Ejecutar desde la carpeta raíz del proyecto:
    python build_exe.py
"""
import subprocess
import sys
import os
import time
import shutil

# Forzar UTF-8 en la salida de la consola
import io, sys as _sys
_sys.stdout = io.TextIOWrapper(_sys.stdout.buffer, encoding='utf-8', errors='replace')
_sys.stderr = io.TextIOWrapper(_sys.stderr.buffer, encoding='utf-8', errors='replace')

VERSION     = "3.2"

BASE        = os.path.dirname(os.path.abspath(__file__))
SPEC        = os.path.join(BASE, "SistemaInventario.spec")
LOG         = os.path.join(BASE, "build_log.txt")
PYINSTALLER = os.path.join(BASE, ".venv", "Scripts", "pyinstaller.exe")

# Usar C:\Temp para build y dist (fuera de OneDrive, más rápido y sin bloqueos)
BUILD_DIR = r"C:\Temp\InventarioBuild\build"
DIST_DIR  = r"C:\Temp\InventarioBuild\dist"
FINAL_EXE = os.path.join(DIST_DIR, f"SistemaInventario_v{VERSION}.exe")
# El exe de destino lleva el número de versión; los anteriores no se tocan
DEST_EXE  = os.path.join(BASE, "dist", f"SistemaInventario_v{VERSION}.exe")

os.makedirs(r"C:\Temp\InventarioBuild", exist_ok=True)
os.makedirs(os.path.join(BASE, "dist"), exist_ok=True)

print("=" * 60)
print(f"  Construcción de SistemaInventario.exe  v{VERSION}")
print("=" * 60)
print(f"  Proyecto : {BASE}")
print(f"  Build tmp: {BUILD_DIR}")
print(f"  Dist tmp : {DIST_DIR}")
print()

cmd = [
    PYINSTALLER,
    SPEC,
    "--clean",
    "--noconfirm",
    f"--distpath={DIST_DIR}",
    f"--workpath={BUILD_DIR}",
]
print(f"Ejecutando PyInstaller...\n")

start = time.time()
result = subprocess.run(cmd, capture_output=True, text=True, cwd=BASE)
elapsed = time.time() - start

# Guardar log completo
with open(LOG, "w", encoding="utf-8") as f:
    f.write(result.stdout)
    f.write(result.stderr)

# Mostrar últimas 30 líneas
lines = (result.stdout + result.stderr).splitlines()
for line in lines[-30:]:
    print(line)

print("\n" + "=" * 60)

if result.returncode == 0 and os.path.exists(FINAL_EXE):
    # Copiar exe final a dist/ del proyecto con nombre versionado (no sobreescribe anteriores)
    shutil.copy2(FINAL_EXE, DEST_EXE)
    size_mb = os.path.getsize(DEST_EXE) / (1024 * 1024)
    print(f"✓ BUILD EXITOSO en {elapsed:.0f}s")
    print(f"  EXE v{VERSION} copiado a : {DEST_EXE}")
    print(f"  Tamaño               : {size_mb:.1f} MB")
    print()
    print("  Puede distribuir el archivo .exe directamente.")
    print("  No requiere Python instalado en el equipo destino.")
    print()
    # Listar todos los ejecutables disponibles en dist/
    exes = sorted(f for f in os.listdir(os.path.join(BASE, "dist")) if f.endswith(".exe"))
    print("  Ejecutables disponibles en dist/:")
    for ex in exes:
        print(f"    - {ex}")
else:
    print(f"✗ BUILD FALLIDO (código de salida: {result.returncode})")
    print(f"  Ver log completo en: {LOG}")

print("=" * 60)

