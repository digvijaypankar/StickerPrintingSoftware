# -*- mode: python ; coding: utf-8 -*-
import sys
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

# Collect all required asset files for CustomTkinter, ReportLab, and Barcode
datas = []
datas += collect_data_files('customtkinter')
datas += collect_data_files('reportlab')
datas += collect_data_files('barcode')

# Include sample data and database setup script
if os.path.exists('sample_dispatch_data.xlsx'):
    datas.append(('sample_dispatch_data.xlsx', '.'))
if os.path.exists('create_database_objects.sql'):
    datas.append(('create_database_objects.sql', '.'))

hiddenimports = [
    'pyodbc',
    'customtkinter',
    'openpyxl',
    'barcode',
    'barcode.writer',
    'PIL',
    'PIL.Image',
    'PIL.ImageTk',
    'PIL.ImageWin',
    'win32print',
    'win32ui',
    'win32con',
    'win32api',
]

a = Analysis(
    ['main.py'],
    pathex=['.'],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=['matplotlib', 'scipy', 'IPython', 'notebook'],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

# Standalone single-file executable
exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.zipfiles,
    a.datas,
    [],
    name='WarehouseStickerPrinter',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,  # Set to False for production GUI (no command prompt window)
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
