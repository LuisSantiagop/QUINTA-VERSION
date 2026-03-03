# -*- mode: python ; coding: utf-8 -*-

block_cipher = None

import os

def get_existing_data_files():
    """
    Solo incluye archivos que realmente existen
    """
    data_files = []
    
    # Lista de archivos que queremos incluir
    potential_files = [
        'Etiqueta AUDI interna.xls',
        'Etiqueta AUDI interna.xlsx', 
        'Etiqueta AUDI interna.db',
        'Etiqueta AUDI interna.sqlite',
        'logo.png'
    ]
    
    for file_name in potential_files:
        if os.path.exists(file_name):
            print(f"✅ Incluyendo archivo: {file_name}")
            data_files.append((file_name, '.'))
        else:
            print(f"⚠️ Archivo no encontrado: {file_name}")
    
    return data_files

a = Analysis(
    ['PROGRA_ABRIR_NICE_DUPLICADO_.py'],
    pathex=[],
    binaries=[],
    datas=get_existing_data_files(),
    hiddenimports=[
        'tkinter',
        'tkinter.ttk', 
        'PIL',
        'PIL.Image',
        'PIL.ImageTk',
        'pyautogui',
        'time',
        'win32gui',
        'win32con',
        'sys',
        'os',
        'csv',
        'datetime',
        'pandas',
        're',
        'threading',
        'sqlite3',
        'fuzzywuzzy',
        'fuzzywuzzy.process',
        'shutil',
        'openpyxl',
        'openpyxl.styles',
        'openpyxl.styles.fonts',
        'openpyxl.styles.fills',
        # Módulos de pandas
        'pandas._libs.tslibs.timedeltas',
        'pandas._libs.tslibs.nattype',
        'pandas._libs.tslibs.np_datetime',
        'pandas._libs.six',
        'pandas.io.formats.excel',
        # Módulos para fuzzywuzzy
        'rapidfuzz',
        'rapidfuzz.fuzz',
        'rapidfuzz.process',
        'rapidfuzz.utils',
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
    name='LabelGuard_PILLAR_D_DERECHA_PRESENTACION_5_',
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
    icon='logo.ico' if os.path.exists('logo.ico') else None,
)