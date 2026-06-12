# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller spec for Excel Consolidator backend.

Usage (from project root):
    cd python_backend
    pyinstaller server.spec

Output: python_backend/dist/server/   (folder with server binary + all deps)
This folder is then picked up by electron-builder's extraResources.
"""

import sys
import os
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

# Collect all data files needed by dependencies
datas = []
datas += collect_data_files('flask')
datas += collect_data_files('jinja2')
datas += collect_data_files('openpyxl')
datas += collect_data_files('pandas')
datas += collect_data_files('xlrd')

# Include the templates folder
datas += [('templates', 'templates')]

# Hidden imports that PyInstaller misses
hiddenimports = [
    'flask',
    'flask.templating',
    'jinja2',
    'werkzeug',
    'werkzeug.routing',
    'werkzeug.serving',
    'pandas',
    'openpyxl',
    'openpyxl.styles',
    'openpyxl.utils',
    'openpyxl.writer.excel',
    'xlrd',
    'xlrd.sheet',
    'pyxlsb',
    'odf',
    'odf.opendocument',
    'pkg_resources',
]
hiddenimports += collect_submodules('openpyxl')
hiddenimports += collect_submodules('pandas')

a = Analysis(
    ['app.py'],
    pathex=['.'],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    runtime_hooks=[],
    excludes=['tkinter', 'matplotlib', 'scipy', 'PIL', 'IPython', 'jupyter'],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

pyz = PYZ(a.pure, a.zipped_data, cipher=block_cipher)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name='server',
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,          # No console window on Windows
    disable_windowed_traceback=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name='server',           # Output folder name: dist/server/
)
