# -*- mode: python ; coding: utf-8 -*-

from PyInstaller.utils.hooks import collect_data_files, collect_submodules, copy_metadata


datas = [
    ("app.py", "."),
    ("rda_processor.py", "."),
    ("templates/les_fishier_models.zip", "templates"),
]
datas += collect_data_files("streamlit")
datas += copy_metadata("streamlit")
datas += copy_metadata("pywebview")
datas += copy_metadata("altair")
datas += copy_metadata("pandas")
datas += copy_metadata("numpy")
datas += copy_metadata("pyarrow")
datas += copy_metadata("openpyxl")
datas += copy_metadata("xlsxwriter")

hiddenimports = collect_submodules("streamlit")
hiddenimports += collect_submodules("webview")
hiddenimports += [
    "openpyxl",
    "xlsxwriter",
    "tkinter",
    "tkinter.filedialog",
]


a = Analysis(
    ["launcher.py"],
    pathex=[],
    binaries=[],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[],
    noarchive=False,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="Application Transfers RDA",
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
)
