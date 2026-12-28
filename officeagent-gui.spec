# -*- mode: python ; coding: utf-8 -*-
#
# PyInstaller build recipe for the desktop app.
#
#   python build_exe.py
#
# Produces dist/office-agent-gui (dist\office-agent-gui.exe on Windows):
# a single windowed file with Python, Tkinter, the agent packages, the
# docx/xlsx dependencies and the window icon bundled.

from PyInstaller.utils.hooks import collect_all, collect_data_files


# python-docx builds its template path as docx/parts/../templates/..., so
# the docx/parts directory must exist in the frozen bundle too.
datas = (
    collect_data_files("docx", include_py_files=True)
    + collect_data_files("openpyxl")
    + [("assets", "assets")]
    # The example a new user can run without finding a file first.
    + [("examples/sales-pack", "examples/sales-pack")]
    # Recipe, prompt and price table data files ship with the executable.
    + [
        ("recipes", "recipes"),
        ("prompts", "prompts"),
        ("agent/model_prices.json", "agent"),
    ]
)
binaries = []
hiddenimports = []

for package in ("rapidocr", "onnxruntime"):
    try:
        package_datas, package_binaries, package_hidden = collect_all(package)
    except Exception:
        continue
    datas += package_datas
    binaries += package_binaries
    hiddenimports += package_hidden

a = Analysis(
    ["gui.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["pytest"],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="office-agent-gui",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon="assets/office-agent.ico",
    # Written by assets/make_version_info.py during the build, so Explorer
    # shows a product name and a version in the file properties.
    version="assets/version_info_gui.txt",
)
