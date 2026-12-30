# -*- mode: python ; coding: utf-8 -*-
"""
PyInstaller specification file for WebdynSunPM DefFileGenerator.

Builds standalone Windows 64-bit executables:
1. DefFileGenerator-GUI.exe: Windowed desktop GUI application (customtkinter/Tkinter)
2. deffilegen.exe: High-performance console CLI binary

Usage via PyInstaller:
    pyinstaller DefFileGenerator.spec

Or use the automated orchestration script:
    python build_exe.py --target all
"""

import os
import sys
from PyInstaller.utils.hooks import collect_all

block_cipher = None

# Ensure the repository root is properly resolved
REPO_ROOT = os.path.abspath(SPECPATH)
if REPO_ROOT not in sys.path:
    sys.path.insert(0, REPO_ROOT)

# Determine the build target from environment variable (default: "all")
build_target = os.environ.get("BUILD_TARGET", "all").lower().strip()

# Collect dynamic assets, fonts, themes, and hidden imports for critical dependencies
packages_to_collect = [
    "customtkinter",
    "openpyxl",
    "pdfplumber",
    "pypdfium2",
    "defusedxml",
    "xlrd",
    "lxml",
    "pydantic",
    "httpx",
    "anyio",
    "certifi",
]

collected_datas = []
knowledge_json = os.path.join(REPO_ROOT, "DefFileGenerator", "dataset_knowledge.json")
if os.path.isfile(knowledge_json):
    collected_datas.append((knowledge_json, "DefFileGenerator"))

ir_schema_json = os.path.join(REPO_ROOT, "DefFileGenerator", "core", "ir_schema_v3.json")
if os.path.isfile(ir_schema_json):
    collected_datas.append((ir_schema_json, os.path.join("DefFileGenerator", "core")))

web_static_dir = os.path.join(REPO_ROOT, "web", "static")
if os.path.isdir(web_static_dir):
    collected_datas.append((web_static_dir, os.path.join("web", "static")))

for _data_pkg in ("sunspec", "vendors"):
    _data_dir = os.path.join(REPO_ROOT, "DefFileGenerator", _data_pkg, "data")
    if os.path.isdir(_data_dir):
        collected_datas.append((_data_dir, os.path.join("DefFileGenerator", _data_pkg, "data")))

collected_binaries = []
collected_hiddenimports = [
    "DefFileGenerator",
    "DefFileGenerator.__main__",
    "DefFileGenerator._version",
    "DefFileGenerator.batch_parser",
    "DefFileGenerator.catalog_service",
    "DefFileGenerator.cli",
    "DefFileGenerator.cli.commands_catalog",
    "DefFileGenerator.cli.commands_convert",
    "DefFileGenerator.cli.commands_lab",
    "DefFileGenerator.cli.commands_quality",
    "DefFileGenerator.cli.metadata",
    "DefFileGenerator.cli.parser",
    "DefFileGenerator.core",
    "DefFileGenerator.core.backends",
    "DefFileGenerator.core.backends.base",
    "DefFileGenerator.core.backends.commissioning_bundle",
    "DefFileGenerator.core.backends.home_assistant",
    "DefFileGenerator.core.backends.ir_json",
    "DefFileGenerator.core.backends.mbpoll",
    "DefFileGenerator.core.backends.sunspec_json",
    "DefFileGenerator.core.backends.telegraf",
    "DefFileGenerator.core.backends.webdyn_classic",
    "DefFileGenerator.core.backends.webdyn_sunpm",
    "DefFileGenerator.core.compiler",
    "DefFileGenerator.core.csv_writer",
    "DefFileGenerator.core.ir",
    "DefFileGenerator.core.ir_adapters",
    "DefFileGenerator.core.ir_ingest",
    "DefFileGenerator.core.ir_models",
    "DefFileGenerator.core.ir_parse",
    "DefFileGenerator.core.ir_schema",
    "DefFileGenerator.core.ir_types",
    "DefFileGenerator.core.ir_webdyn",
    "DefFileGenerator.core.models",
    "DefFileGenerator.core.protocol_intel",
    "DefFileGenerator.core.sanitization",
    "DefFileGenerator.core.types_and_addresses",
    "DefFileGenerator.core.validator",
    "DefFileGenerator.core.paired_domain",
    "DefFileGenerator.core.paired_render",
    "DefFileGenerator.core.paired_source",
    "DefFileGenerator.def_gen",
    "DefFileGenerator.discovery",
    "DefFileGenerator.discovery.cache",
    "DefFileGenerator.discovery.definition_exporter",
    "DefFileGenerator.discovery.document_extractor",
    "DefFileGenerator.discovery.document_fetcher",
    "DefFileGenerator.discovery.evidence_reporter",
    "DefFileGenerator.discovery.identity_resolver",
    "DefFileGenerator.discovery.metadata_detector",
    "DefFileGenerator.discovery.models",
    "DefFileGenerator.discovery.orchestrator",
    "DefFileGenerator.discovery.register_normalizer",
    "DefFileGenerator.discovery.semantic_validator",
    "DefFileGenerator.discovery.source_discovery",
    "DefFileGenerator.duplicate_detector",
    "DefFileGenerator.error_codes",
    "DefFileGenerator.excel_modbus_extractor",
    "DefFileGenerator.extractor",
    "DefFileGenerator.extractors",
    "DefFileGenerator.extractors.columns",
    "DefFileGenerator.extractors.docx",
    "DefFileGenerator.extractors.excel",
    "DefFileGenerator.extractors.html",
    "DefFileGenerator.extractors.mapper",
    "DefFileGenerator.extractors.markdown",
    "DefFileGenerator.extractors.ocr",
    "DefFileGenerator.extractors.pdf",
    "DefFileGenerator.extractors.security",
    "DefFileGenerator.extractors.structured",
    "DefFileGenerator.extractors.yaml_sunspec",
    "DefFileGenerator.gui",
    "DefFileGenerator.gui_parts",
    "DefFileGenerator.gui_parts.catalog_browser_tab",
    "DefFileGenerator.gui_parts.convert_preview",
    "DefFileGenerator.gui_parts.convert_tab",
    "DefFileGenerator.gui_parts.convert_ui",
    "DefFileGenerator.gui_parts.convert_worker",
    "DefFileGenerator.gui_parts.metadata",
    "DefFileGenerator.gui_parts.scorecard_panel",
    "DefFileGenerator.gui_parts.templates_logs_tabs",
    "DefFileGenerator.gui_parts.validator_tab",
    "DefFileGenerator.gui_parts.wiring_preview_dialog",
    "DefFileGenerator.io_utils",
    "DefFileGenerator.knowledge_miner",
    "DefFileGenerator.main",
    "DefFileGenerator.pdf_parser",
    "DefFileGenerator.production_governor",
    "DefFileGenerator.project_layout",
    "DefFileGenerator.range_consolidator",
    "DefFileGenerator.report_generator",
    "DefFileGenerator.semantics",
    "DefFileGenerator.semantics.auditor",
    "DefFileGenerator.semantics.metrology",
    "DefFileGenerator.semantics.packs",
    "DefFileGenerator.semantics.packs.bess_bms",
    "DefFileGenerator.semantics.packs.commands_status",
    "DefFileGenerator.semantics.packs.drives_io",
    "DefFileGenerator.semantics.packs.evse",
    "DefFileGenerator.semantics.packs.hvac_thermal",
    "DefFileGenerator.semantics.packs.meters_pq",
    "DefFileGenerator.semantics.packs.pv_inverter",
    "DefFileGenerator.semantics.packs.weather_sensors",
    "DefFileGenerator.semantics.rules",
    "DefFileGenerator.semantics.tags",
    "DefFileGenerator.semantics.trainer",
    "DefFileGenerator.sunspec",
    "DefFileGenerator.sunspec.constants",
    "DefFileGenerator.sunspec.evaluator",
    "DefFileGenerator.sunspec.generator",
    "DefFileGenerator.sunspec.models_registry",
    "DefFileGenerator.sunspec.pics_parser",
    "DefFileGenerator.vendors",
    "DefFileGenerator.vendors._base",
    "DefFileGenerator.vendors.abb",
    "DefFileGenerator.vendors.carlogavazzi",
    "DefFileGenerator.vendors.classic",
    "DefFileGenerator.vendors.delta_maps",
    "DefFileGenerator.vendors.drives_pumps_maps",
    "DefFileGenerator.vendors.hvac_sensors_maps",
    "DefFileGenerator.vendors.io_evse_ups_maps",
    "DefFileGenerator.vendors.solar_bess_maps",
    "DefFileGenerator.vendors.dyness",
    "DefFileGenerator.vendors.foxess",
    "DefFileGenerator.vendors.fronius",
    "DefFileGenerator.vendors.fronius_maps",
    "DefFileGenerator.vendors.global_expansion_maps",
    "DefFileGenerator.vendors.goodwe",
    "DefFileGenerator.vendors.growatt",
    "DefFileGenerator.vendors.huawei",
    "DefFileGenerator.vendors.kaco",
    "DefFileGenerator.vendors.lufft",
    "DefFileGenerator.vendors.meters_pq_maps",
    "DefFileGenerator.vendors.mars",
    "DefFileGenerator.vendors.schneider",
    "DefFileGenerator.vendors.sma",
    "DefFileGenerator.vendors.socomec",
    "DefFileGenerator.vendors.solaredge",
    "DefFileGenerator.vendors.solis",
    "DefFileGenerator.vendors.sungrow",
    "DefFileGenerator.vendors.sunspec_pics",
    "DefFileGenerator.vendors.victron",
    "DefFileGenerator.vendors.x7",
    "DefFileGenerator.version_manager",
    "DefFileGenerator.versioning",
    "DefFileGenerator.virtual_lab",
    "DefFileGenerator.virtual_lab.fault_injection",
    "DefFileGenerator.virtual_lab.live_prober",
    "DefFileGenerator.virtual_lab.modbus_sim",
    "DefFileGenerator.virtual_lab.definition_pollers",
    "DefFileGenerator.virtual_lab.live_constants",
    "DefFileGenerator.virtual_lab.live_engine",
    "DefFileGenerator.virtual_lab.live_errors",
    "DefFileGenerator.virtual_lab.live_results",
    "DefFileGenerator.virtual_lab.live_verify",
    "DefFileGenerator.virtual_lab.loopback_verify",
    "DefFileGenerator.virtual_lab.modbus_crc",
    "DefFileGenerator.virtual_lab.modbus_transport",
    "DefFileGenerator.virtual_lab.register_codec",
    "DefFileGenerator.virtual_lab.sim_client",
    "DefFileGenerator.virtual_lab.sim_self_test",
    "DefFileGenerator.virtual_lab.sim_server",
    "DefFileGenerator.webdynsun_ini",
    "DefFileGenerator.wiring_illustrations",
    "tkinter",
    "tkinter.ttk",
    "tkinter.filedialog",
    "tkinter.messagebox",
    "darkdetect",
]

CLI_WEB_HIDDENIMPORTS = [
    "web",
    "web.app",
    "web.middleware",
    "web.routers",
    "web.routers.catalog",
    "web.routers.convert",
    "web.routers.inspector",
    "web.routers.lab",
    "web.routers.system",
    "web.routers.validation",
    "web.schemas",
    "web.services",
    "web.services.documents",
    "web.services.hooks",
    "web.services.lab",
    "web.services.library_cache",
    "web.sunspec",
    "web.versions_discovery",
    "web.wiring_bundle",
]

for package_name in packages_to_collect:
    try:
        pkg_datas, pkg_binaries, pkg_hiddenimports = collect_all(package_name)
        collected_datas.extend(pkg_datas)
        collected_binaries.extend(pkg_binaries)
        collected_hiddenimports.extend(pkg_hiddenimports)
    except Exception as exc:  # pragma: no cover
        print(f"[SPEC WARNING] collect_all failed for {package_name}: {exc}")

# Deduplicate collected assets
datas_dedup = list({(src, dst): (src, dst) for src, dst in collected_datas}.values())
binaries_dedup = list({(src, dst): (src, dst) for src, dst in collected_binaries}.values())
hiddenimports_dedup = sorted(set(collected_hiddenimports))

# Common exclusions to keep binary size lean and optimized.
# unittest stays bundled: gui_parts and discovery import unittest.mock at runtime.
common_excludes = [
    "matplotlib",
    "scipy",
    "notebook",
    "IPython",
    "pandas",
    "pytest",
    "sqlite3",
]

# ==============================================================================
# 1. DefFileGenerator-GUI Target (Windows Desktop Graphical Application)
# ==============================================================================
if build_target in ("all", "gui"):
    a_gui = Analysis(
        [os.path.join(REPO_ROOT, "DefFileGenerator", "gui.py")],
        pathex=[REPO_ROOT],
        binaries=binaries_dedup,
        datas=datas_dedup,
        hiddenimports=hiddenimports_dedup,
        hookspath=[],
        hooksconfig={},
        runtime_hooks=[],
        excludes=common_excludes,
        win_no_prefer_redirects=False,
        win_private_assemblies=False,
        cipher=block_cipher,
        noarchive=False,
    )
    pyz_gui = PYZ(a_gui.pure, a_gui.zipped_data, cipher=block_cipher)
    exe_gui = EXE(
        pyz_gui,
        a_gui.scripts,
        a_gui.binaries,
        a_gui.zipfiles,
        a_gui.datas,
        [],
        name="DefFileGenerator-GUI",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=False,  # Windowed GUI application (no console popup)
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
    )

# ==============================================================================
# 2. deffilegen Target (Command-Line Interface Binary)
# ==============================================================================
if build_target in ("all", "cli"):
    cli_datas = list(datas_dedup)
    docs_images_dir = os.path.join(REPO_ROOT, "docs", "images")
    if os.path.isdir(docs_images_dir):
        for fname in sorted(os.listdir(docs_images_dir)):
            fpath = os.path.join(docs_images_dir, fname)
            if os.path.isfile(fpath) and fname.lower().endswith(".png"):
                cli_datas.append((fpath, os.path.join("docs", "images")))
    cli_binaries = list(binaries_dedup)
    cli_hiddenimports = list(hiddenimports_dedup) + CLI_WEB_HIDDENIMPORTS
    for web_pkg in ("fastapi", "starlette", "uvicorn", "python_multipart", "multipart"):
        try:
            w_datas, w_binaries, w_hidden = collect_all(web_pkg)
            cli_datas.extend(w_datas)
            cli_binaries.extend(w_binaries)
            cli_hiddenimports.extend(w_hidden)
        except Exception as exc:  # pragma: no cover
            print(f"[SPEC INFO] Optional web package '{web_pkg}' not collected: {exc}")
    cli_datas = list({(src, dst): (src, dst) for src, dst in cli_datas}.values())
    cli_binaries = list({(src, dst): (src, dst) for src, dst in cli_binaries}.values())
    cli_hiddenimports = sorted(set(cli_hiddenimports))

    a_cli = Analysis(
        [os.path.join(REPO_ROOT, "DefFileGenerator", "main.py")],
        pathex=[REPO_ROOT],
        binaries=cli_binaries,
        datas=cli_datas,
        hiddenimports=cli_hiddenimports,
        hookspath=[],
        hooksconfig={},
        runtime_hooks=[],
        excludes=common_excludes,
        win_no_prefer_redirects=False,
        win_private_assemblies=False,
        cipher=block_cipher,
        noarchive=False,
    )
    pyz_cli = PYZ(a_cli.pure, a_cli.zipped_data, cipher=block_cipher)
    exe_cli = EXE(
        pyz_cli,
        a_cli.scripts,
        a_cli.binaries,
        a_cli.zipfiles,
        a_cli.datas,
        [],
        name="deffilegen",
        debug=False,
        bootloader_ignore_signals=False,
        strip=False,
        upx=True,
        upx_exclude=[],
        runtime_tmpdir=None,
        console=True,  # Console application
        disable_windowed_traceback=False,
        argv_emulation=False,
        target_arch=None,
        codesign_identity=None,
        entitlements_file=None,
    )
