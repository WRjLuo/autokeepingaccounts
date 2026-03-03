# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files
from PyInstaller.utils.hooks import collect_dynamic_libs
from PyInstaller.utils.hooks import collect_submodules


project_dir = Path.cwd().resolve()
config_dir = project_dir / "config"
output_dir = project_dir / "output"

datas = []
if config_dir.exists():
    datas.append((str(config_dir), "config"))
if output_dir.exists():
    datas.append((str(output_dir), "output"))
datas += collect_data_files("pandas")
datas += collect_data_files("openpyxl")
datas += collect_data_files("numpy")

binaries = []
binaries += collect_dynamic_libs("numpy")
binaries += collect_dynamic_libs("pandas")

hiddenimports = []
hiddenimports += collect_submodules("numpy")
hiddenimports += collect_submodules("pandas")
hiddenimports += collect_submodules("openpyxl")


a = Analysis(
    ["app.py"],
    pathex=[str(project_dir)],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    [],
    exclude_binaries=True,
    name="bill_extraction_app",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="bill_extraction_app",
)
