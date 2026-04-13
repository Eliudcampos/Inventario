"""
build_exe_visualizacion.py - Construye la versión de solo visualización
Ejecutar desde la carpeta raíz del proyecto:
    python build_exe_visualizacion.py

Fuente principal:
    app_visualizacion/
"""
import subprocess
import sys
import os
import time
import shutil
import io

sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8', errors='replace')
sys.stderr = io.TextIOWrapper(sys.stderr.buffer, encoding='utf-8', errors='replace')

VERSION = "1.1"

BASE = os.path.dirname(os.path.abspath(__file__))
SPEC = os.path.join(BASE, "SistemaInventarioVisualizacion.spec")
LOG = os.path.join(BASE, "build_log_visualizacion.txt")
PYINSTALLER = os.path.join(BASE, ".venv", "Scripts", "pyinstaller.exe")

BUILD_DIR = r"C:\Temp\InventarioBuildVisual\build"
DIST_DIR = r"C:\Temp\InventarioBuildVisual\dist"
EXE_NAME = f"SistemaInventario_Visualizacion_v{VERSION}.exe"
FINAL_EXE = os.path.join(DIST_DIR, EXE_NAME)
DEST_EXE = os.path.join(BASE, "dist", EXE_NAME)

os.makedirs(r"C:\Temp\InventarioBuildVisual", exist_ok=True)
os.makedirs(os.path.join(BASE, "dist"), exist_ok=True)

print("=" * 60)
print(f"  Construcción de SistemaInventario Visualización v{VERSION}")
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
print("Ejecutando PyInstaller...\n")

start = time.time()
result = subprocess.run(cmd, capture_output=True, text=True, cwd=BASE)
elapsed = time.time() - start

with open(LOG, "w", encoding="utf-8") as f:
    f.write(result.stdout)
    f.write(result.stderr)

for line in (result.stdout + result.stderr).splitlines()[-30:]:
    print(line)

print("\n" + "=" * 60)

if result.returncode == 0 and os.path.exists(FINAL_EXE):
    shutil.copy2(FINAL_EXE, DEST_EXE)
    size_mb = os.path.getsize(DEST_EXE) / (1024 * 1024)
    print(f"✓ BUILD EXITOSO en {elapsed:.0f}s")
    print(f"  EXE visual copiado a : {DEST_EXE}")
    print(f"  Tamaño               : {size_mb:.1f} MB")
else:
    print(f"✗ BUILD FALLIDO (código de salida: {result.returncode})")
    print(f"  Ver log completo en: {LOG}")

print("=" * 60)

