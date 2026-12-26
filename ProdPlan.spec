# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller build recipe for the Windows desktop application."""

from PyInstaller.utils.hooks import collect_all, collect_submodules

datas = [
    ("icon.ico", "."),
    ("ProdPlanGenerator.png", "."),
    ("FardanLogoEN.png", "."),
    ("IRAN.ttf", "."),
    ("BrittanySignature.ttf", "."),
    # Bundled read-only defaults; live settings are stored under %LOCALAPPDATA%.
    ("config.json", "."),
]
binaries = []
hiddenimports = [
    "pyodbc",
    "pythoncom",
    "pywintypes",
    "win32timezone",
    "win32com",
    "win32com.client",
]

# xlwings and keyring load parts of their functionality dynamically.
for package in ("xlwings", "keyring"):
    package_datas, package_binaries, package_hiddenimports = collect_all(package)
    datas += package_datas
    binaries += package_binaries
    hiddenimports += package_hiddenimports

hiddenimports += collect_submodules("xlwings")
hiddenimports += collect_submodules("keyring")

a = Analysis(
    ["ProdPlanGenerator.py"],
    pathex=[],
    binaries=binaries,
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
    [],
    exclude_binaries=True,
    name="ProdPlan",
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
    icon=["icon.ico"],
    version="file_version_info.txt",
)

coll = COLLECT(
    exe,
    a.binaries,
    a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="ProdPlan",
)
