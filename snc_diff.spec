# -*- mode: python ; coding: utf-8 -*-
"""PyInstaller 打包配置：生成独立的 SNC-Diff.exe。"""

from PyInstaller.utils.hooks import collect_all, collect_submodules

datas = [
    ("assets/icon.ico", "assets"),
    ("assets/icon.png", "assets"),
    ("assets/snc-logo.png", "assets"),
    ("src/snc_diff/resources/snc-logo.png", "snc_diff/resources"),
    ("src/snc_diff/resources/icon.ico", "snc_diff/resources"),
    ("src/snc_diff/resources/icon.png", "snc_diff/resources"),
]
binaries = []
hiddenimports = [
    "win32com",
    "win32com.client",
    "pythoncom",
    "pywintypes",
    "win32timezone",
    "openpyxl",
    "docx",
    "pptx",
    "pypdf",
    "pdfminer",
    "pdfminer.high_level",
    "pdfplumber",
    "xlrd",
    "pyxlsb",
    "striprtf",
    "olefile",
    "lxml",
]
hiddenimports += collect_submodules("snc_diff")

for pkg in ("PySide6", "pdfminer", "pdfplumber"):
    try:
        pkg_datas, pkg_binaries, pkg_hidden = collect_all(pkg)
        datas += pkg_datas
        binaries += pkg_binaries
        hiddenimports += pkg_hidden
    except Exception:
        pass

a = Analysis(
    ["src/snc_diff/__main__.py"],
    pathex=["src"],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tkinter", "matplotlib", "numpy.tests"],
    noarchive=False,
    optimize=0,
)
pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="SNC-Diff",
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
    icon="assets/icon.ico",
)
