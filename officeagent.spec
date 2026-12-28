# -*- mode: python ; coding: utf-8 -*-
#
# PyInstaller build recipe for the office automation agent.
#
#   python build_exe.py
#
# Produces dist/office-agent (dist\office-agent.exe on Windows): a single
# file bundling Python, the agent packages and the docx/xlsx dependencies.

from PyInstaller.utils.hooks import collect_all, collect_data_files


# python-docx needs its templates. Its code builds the path as
# docx/parts/../templates/..., so the docx/parts directory must exist in
# the frozen bundle too, even though its modules live in the archive.
# openpyxl ships a little data as well.
datas = (
    collect_data_files("docx", include_py_files=True)
    + collect_data_files("openpyxl")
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
    ["run.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=["tkinter", "pytest"],
    noarchive=False,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="office-agent",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=False,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    # Written by assets/make_version_info.py during the build.
    version="assets/version_info_cli.txt",
)
