# -*- mode: python ; coding: utf-8 -*-

from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules

block_cipher = None
cpp_calc_maker = Path(SPECPATH).resolve() / "build" / "cpp-calc-maker" / "bin" / "CalcMaker.exe"
if not cpp_calc_maker.is_file():
    raise FileNotFoundError(
        f"C++ CalcMaker was not built: {cpp_calc_maker}. "
        "Run scripts/build-cpp-calcmaker.ps1 before packaging the application."
    )

hiddenimports = [
    "openpyxl",
    "openpyxl.cell._writer",
    "openpyxl.chart",
    "openpyxl.chartsheet",
    "openpyxl.comments",
    "openpyxl.descriptors",
    "openpyxl.drawing",
    "openpyxl.formatting",
    "openpyxl.formula",
    "openpyxl.packaging",
    "openpyxl.pivot",
    "openpyxl.reader.excel",
    "openpyxl.styles",
    "openpyxl.utils",
    "openpyxl.workbook",
    "openpyxl.worksheet",
    "openpyxl.writer.excel",
    "openpyxl.xml.functions",
    "docx",
    "brands",
    "brands.registry",
    "brands.stulz",
    "brands.stulz_cable_qty_runtime",
    "brands.stulz_compressor_runtime",
    "brands.stulz_full_content_runtime",
    "brands.stulz_legend_runtime",
    "brands.stulz_position_selection_runtime",
    "brands.stulz_runtime",
    "brands.stulz_ui_runtime",
    "brands.riello",
    "brands.dc_eltek",
    "brands.hvac",
    "core.final_offer_word_maker",
    "core.lvk_updater_launcher",
    "core.cpp_calc_maker",
    "gui.main_window",
    "gui.pages.stulz_calc_mapping_runtime",
    "gui.pages.stulz_currency_runtime",
    "gui.pages.stulz_full_content_runtime",
    "gui.pages.stulz_offer_options_runtime",
    "gui.pages.stulz_page",
    "gui.pages.stulz_page_runtime",
    "gui.pages.stulz_position_selection_runtime",
    "gui.pages.riello_page",
    "gui.pages.riello_workspace",
    "gui.pages.dc_eltek_page",
    "gui.pages.battery_page",
    "gui.pages.hvac_page",
    "gui.pages.genset_page",
    "PySide6.QtCore",
    "PySide6.QtGui",
    "PySide6.QtWidgets",
]

# Brand modules are selected dynamically through brands.registry. PyInstaller
# cannot discover those imports from the string module names, so include the
# complete brand package. The STULZ feature stack also installs GUI runtime
# layers dynamically; collect all page modules for the same reason. This keeps
# new runtime files from being present in GitHub but missing from the EXE.
hiddenimports += collect_submodules("brands")
hiddenimports += collect_submodules("gui.pages")
hiddenimports += collect_submodules("openpyxl")

datas = []
datas += collect_data_files("openpyxl")
datas += [
    ("assets", "assets"),
    ("templates", "templates"),
    ("prices", "prices"),
    *((str(path), "config") for path in (Path(SPECPATH) / "config").iterdir()
      if path.is_file() and path.name != "stulz_missing_options.json"),
    ("config.example.json", "."),
    ("requirements.txt", "."),
    ("app.update.json", "."),
    # Hotfix packages shadow these modules at import time, but still load the
    # original source files as data to preserve the existing page/parser logic.
    ("core/excel_calc_parser.py", "core"),
    ("gui/pages/hvac_page.py", "gui/pages"),
]

app_a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=[(str(cpp_calc_maker), ".")],
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "PySide6.QtWebEngineWidgets",
        "PySide6.QtWebEngineCore",
        "PySide6.QtQml",
        "PySide6.QtQuick",
        "PySide6.Qt3DCore",
        "PySide6.Qt3DRender",
        "PySide6.Qt3DInput",
        "PySide6.Qt3DLogic",
        "PySide6.Qt3DExtras",
        "tkinter",
        "matplotlib",
        "pandas.tests",
    ],
    win_no_prefer_redirects=False,
    win_private_assemblies=False,
    cipher=block_cipher,
    noarchive=False,
)

app_pyz = PYZ(app_a.pure, app_a.zipped_data, cipher=block_cipher)

app_exe = EXE(
    app_pyz,
    app_a.scripts,
    [],
    exclude_binaries=True,
    name="SAM-Offer-Generator",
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
    app_exe,
    app_a.binaries,
    app_a.zipfiles,
    app_a.datas,
    strip=False,
    upx=True,
    upx_exclude=[],
    name="SAM-Offer-Generator",
)
