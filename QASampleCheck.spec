# -*- mode: python ; coding: utf-8 -*-
import sys
from pathlib import Path
from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None

# Collect data files from libraries that need them at runtime
customtkinter_datas = collect_data_files("customtkinter")
tkcalendar_datas   = collect_data_files("tkcalendar")
babel_datas        = collect_data_files("babel")

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=[],
    datas=[
        # Application assets
        ("assets", "assets"),
        # Application scripts
        ("scanner.py", "."),
        # Library data
        *customtkinter_datas,
        *tkcalendar_datas,
        *babel_datas,
    ],
    hiddenimports=[
        "customtkinter",
        "PIL",
        "PIL._imagingtk",
        "PIL.Image",
        "PIL.ImageDraw",
        "PIL.ImageTk",
        "tkcalendar",
        "babel",
        "babel.numbers",
        "keyboard",
        *collect_submodules("customtkinter"),
        *collect_submodules("tkcalendar"),
    ],
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["matplotlib", "numpy", "scipy", "pandas", "IPython", "jupyter"],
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
    name="QASampleCheck",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,          # No console window (windowed app)
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon="assets/icons/app.ico",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.zipfiles,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="QASampleCheck",
)
