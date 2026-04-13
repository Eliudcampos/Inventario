# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

a = Analysis(
    ['.venv/src/app/main.py'],
    pathex=['.venv/src/app'],
    binaries=[],
    datas=[
        ('.venv/src/app/cubo.ico', '.'),
        ('.venv/src/app/back.py',  '.'),
        ('.venv/src/app/front.py', '.'),
        ('.venv/src/app/utils.py', '.'),
    ],
    hiddenimports=[
        # psycopg2
        'psycopg2',
        'psycopg2._psycopg',
        'psycopg2.extensions',
        'psycopg2.extras',
        # openpyxl
        'openpyxl',
        'openpyxl.cell._writer',
        'openpyxl.styles',
        'openpyxl.styles.fills',
        'openpyxl.styles.fonts',
        'openpyxl.styles.alignment',
        'openpyxl.reader.excel',
        'openpyxl.writer.excel',
        'openpyxl.utils',
        # tkinter
        'tkinter',
        'tkinter.ttk',
        'tkinter.messagebox',
        'tkinter.filedialog',
        'tkinter.scrolledtext',
        # PIL (ícono en barra de tareas)
        'PIL',
        'PIL.Image',
        'PIL.ImageTk',
        # otros
        'threading',
        'logging',
        'datetime',
        're',
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='SistemaInventario_v3.2',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon='.venv/src/app/cubo.ico',
)
