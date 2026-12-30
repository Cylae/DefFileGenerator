# Changelog

All notable changes to this project are documented in this file.
The format follows [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and the project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

<p align="center">
  <a href="README.md"><b>README</b></a> •
  <a href="docs/quickstart.md"><b>Quick Start</b></a> •
  <a href="docs/development.md"><b>Developer Guide</b></a> •
  <a href="docs/architecture.md"><b>Architecture</b></a>
</p>

## [Unreleased]

- Keep legacy imports for the Modbus IR and virtual lab while validating register types and function codes during ingestion.
- Route documentation checks through the catalog workflow and limit executable builds to relevant changes. See [CI workflows](docs/ci-workflows.md).
- Include `unittest` in the frozen executable so GUI and discovery imports work at startup.
- Install the `pdf` and `imaging` extras for PDF extraction and wiring diagrams.
- Validate the bundled [range rules](docs/development.md#range-classification) before consolidation. Duplicate JSON keys, empty match conditions, invalid regular expressions, inconsistent prefix tables and unsafe folder names now stop loading.

- **Phase 3: Web Studio v2 & Desktop GUI Parity (`11abe996`, `feat/v1.0.0`)**:
  - **Web Studio v2 Modular Routers & Interactive Workbenches (`web/routers/{convert,catalog,validation,inspector,lab,system}.py`, `web/services/`, `web/frontend/01..08_*.js`)**: Split FastAPI endpoints into 6 domain routers and added 8 bundled frontend modules (`219,563` bytes, `288` DOM IDs) featuring an inline spreadsheet register editor, Classic INI packing visualizer, Catalog Quality Observatory (LRU cached), Side-by-Side Diff Workbench, Batch & Virtual Modbus Lab tab, EN/FR i18n, WCAG 2.1 AA semantics, and Playwright E2E coverage (`tests/test_web_playwright_e2e.py`).
  - **Desktop GUI `DefinitionCompiler` Parity (`DefFileGenerator/gui_parts/`)**: Decomposed `convert_tab.py` into `convert_ui.py`, `convert_worker.py`, and `convert_preview.py`, and added `scorecard_panel.py` (`QualityScorecard`), `catalog_browser_tab.py` (`Catalog Browser`), and `wiring_preview_dialog.py` (`Wiring Preview`).
  - **Verified Gate Evidence (`11abe996`)**: `verify_all.py --full` `12/12` PASS (`4,924` passed, `0` failed, `7` skipped, `84.76%` coverage, `288` DOM IDs, `8` frontend modules `219,563` bytes, Mypy `158` files / `31` Web+GUI files `0` issues), `tests/test_web_playwright_e2e.py` `1/1` PASS, `tests/test_gui.py` `28/28` PASS, `governance-audit=0`, `docs-audit=0`, Round 2->3 Challenger VETO-1/VETO-2/`delay_s` fixes verified, and Challenger sign-off (`CHG-2026-12-25-PHASE3-WEB-STUDIO-GUI-PARITY`).
- **Phase 2: Virtual Modbus Lab, Fault Injection & Safe Live Commissioning Prober (`a0cede6e`, `feat/v1.0.0`)**:
  - **Generalized Virtual Modbus TCP Simulator & Fault Injection (`DefFileGenerator/virtual_lab/modbus_sim.py`, `fault_injection.py`)**: Extended `VirtualModbusServer` across `FC01`–`FC04` and the full WebdynSunPM type suite (`BITS` with cross-word `bit_offset`, `U8`/`I8`, `U16`..`F64`, `_W`/`_B`/`_WB`, `STRING`/`STR<N>`/`RAW`, `IP`/`IPV6`/`MAC`), added 11 deterministic `FaultMode`s in `fault_injection.py`, and verified `888/888` (`864` `production/` + `24` `catalog/`) closed-loop TCP CSV+INI round-trips in `tests/virtual_lab/test_full_catalog_loopback.py`.
  - **Read-Only Live Prober & Commissioning CLI (`DefFileGenerator/virtual_lab/live_prober.py`, `DefFileGenerator/cli/commands_lab.py`)**: Added `LiveProber` with read-only-by-default enforcement (`allow_writes=False`, `E_LIVE_READ_ONLY_VIOLATION`), target identity pinning, `N`/`N+1` + `ABCD`/`CDAB`/`BADC`/`DCBA` fingerprinting, live SunSpec discovery (`40000`/`40001`/`50000`), optional `.[rtu]` extra (`pyserial>=3.5`, `E_RTU_DEPENDENCY_MISSING`), and CLI subcommands `deffilegen verify-live` and `deffilegen probe --sunspec`.
  - **Verified Gate Evidence (`a0cede6e`)**: `verify_all.py --full` `12/12` PASS (`4,898` passed, `0` failed, `7` skipped, `84.48%` coverage, Ruff `664` files, Mypy `144` source files, Bandit `0` High/Medium, `uv lock --check` `63` packages, `864/864` Production 5 Pillars, Wheel `def_file_generator-0.5.0-py3-none-any.whl` PASS), `test_full_catalog_loopback.py` `888/888`, `virtual_lab.modbus_sim --self-test` PASS (`3` units, `346` signals), `catalog verify` `864/864`, `governance-audit=0`, `docs-audit=0`, and Challenger sign-off (`CHG-2026-12-25-PHASE2-VIRTUAL-LAB-LIVE-PROBER`).
- **Phase 1: Canonical Modbus IR v3, Multi-Target Backends, Universal Extractors & Explainable Semantics (`28dc16eb`, `feat/v1.0.0`, [ADR-0005](docs/adr/0005-canonical-modbus-ir-and-multi-target-compiler.md))**:
  - **Canonical IR v3 & Multi-Target Compiler (`DefFileGenerator/core/ir.py`, `core/ir_schema_v3.json`, `core/backends/`)**: Introduced the 3-layer IR (`SourceFact` -> `IRRegister` / `IRModel` -> `BackendRegistry`) with 8 deterministic export backends (`webdyn_sunpm`, `webdyn_classic`, `sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json`), bidirectional lossless `CanonicalEquipmentModel` adapters, CRLF preservation, `windows-1252` round-trip support, `--force`/source overwrite guards, and `sort_registers` + `deduplicate_policy="drop"` provenance alignment.
  - **Universal Document Extraction & OCR Gate (`DefFileGenerator/extractors/`)**: Added first-class extractors for Markdown (`.md`, `markdown.py`), HTML (`.html`, `html.py`), Word (`.docx`, `docx.py`), YAML & SunSpec JSON (`yaml_sunspec.py`), and pluggable OCR (`ocr.py`, optional `.[ocr]` extra `pytesseract>=0.3.10`, and explicit `E_PDF_SCANNED_OCR_REQUIRED` diagnostics on scanned raster PDFs).
  - **Explainable Semantics & Metrological Validation (`DefFileGenerator/semantics/`)**: Split semantic rules into 8 domain packs under `DefFileGenerator/semantics/packs/` (`pv_inverter`, `bess_bms`, `meters_pq`, `weather_sensors`, `evse`, `hvac_thermal`, `drives_io`, `commands_status`), added `TagAttribution` confidence/evidence attribution, and enforced physical unit/type/FC metrology validation (`metrology.py`).
  - **Verified Gate Evidence (`28dc16eb`)**: `verify_all.py --full` `12/12` PASS (`4,853` passed, `0` failed, `10` skipped, `84.14%` coverage, Ruff `659` files, Mypy `141` source files, Bandit `0` High/Medium, `uv lock --check` `62` packages, `864/864` Production 5 Pillars, Wheel PASS), `catalog verify` `864/864`, `regenerate-ini --check` `864/864 up_to_date`, `virtual_lab.modbus_sim --self-test` PASS (`3` units, `346` signals), `governance-audit=0`, `docs-audit=0`, and Gate 2 Reviewer + Challenger sign-off (`CHG-2026-12-25-PHASE1-IR-EXTRACTORS-SEMANTICS`).
- **Phase 0 GUI Fallback Fix & Control-Plane Sync (`feat/v1.0.0`, `5532d11f`)**:
  - Fixed `DefFileGenerator/gui.py` and `DefFileGenerator/gui_parts/{metadata,convert_tab,validator_tab,templates_logs_tabs}.py` so `HAS_CUSTOMTKINTER` fallback patching propagates consistently across all UI tabs via `is_customtkinter_enabled()` and instance-pinned `_use_ctk` (resolving `TestDefFileGenAppFallbackTkinter::test_fallback_on_conversion_success`; `tests/test_gui.py` `20/20`, Gate 1 `12/12` PASS, Challenger `90d0cf27` sign-off).
  - Reconciled `.autonomy/state.json`, `.autonomy/challenge_ledger.json`, `PROGRESS.md`, `docs/architecture.md`, and `docs/fr/architecture.md` with the `0bdd0aa0` V2/M1–M6 baseline and [ADR-0003](docs/adr/0003-stack-and-toolchain-decision.md) / [ADR-0004](docs/adr/0004-v2-modular-clean-architecture.md).
- **Full-Repository Audit, Hardening & Architecture Overhaul (Milestones M1–M6)**:
  - **Security & Path Confinement**: Closed OOXML custom-path zip-bomb/DTD bypasses (`DefFileGenerator/extractors/security.py`), hardened `web/versions_discovery.py` `_confine_path` (removed `%TEMP%`, protected `catalog/` and `logs/`, blocked Windows drive-relative paths), and tightened ASGI CSP/CORS & upload field bounds (`web/middleware.py`).
  - **Core Engine & Protocol Intelligence**: Fixed `check_address_overlap` ghost-interval drops under `deduplicate_policy="drop"`, `STRING0` validation, `0x0f` coil normalization, Modicon leading-zero coil parsing, `register_sort_key` exact FC resolution, `mWh`/`mVA`/`mvarh` canonicalization, and `raw * k` / `raw / k` scaling expressions.
  - **Extractors, Semantics & Compiler**: Hardened borderless PDF token recovery, Excel formula/sheet FC propagation, namespaced XML stripping, French/German Holding FC detection, `DefinitionCompiler` same-FS atomic staging + fail-closed publishing + zero-row scorecard guards, `webdynsun_ini.py` `varType=9` width handling + `--optimize`/`--max-gap`/`--max-read-regs`, and `virtual_lab/modbus_sim.py` `>250`-register loopback chunking.
  - **CLI, Web Studio, Discovery, SunSpec & Tooling**: Unified CLI/Web offset ordering, fixed `compile --diagnostics`/`--no-canonical-tags`, hardened frontend profile switcher/abort/DOM state, removed hardcoded FoxESS/Mars counts in `report_generator.py`, bounded SunSpec PICS metadata scans, bumped `setuptools>=84.2.1` + `DefFileGenerator` / `gui_parts` strict `mypy`, retired orphan `scripts/generate_from_wdn_share.py`, fixed 9 zero-assertion tests, and added `tests/test_overhaul_v3_adversarial_regressions.py`.
- **Coherent Waves 1–10 Catalog Rebuild & Provenance Architecture (`864 / 164`)**:
  - Classified all `sources/MANIFEST.json` entries with `document_role` (`primary_spec`, `sunspec_pics`, `datasheet_reference`, `telemetry`), backfilled `VERSIONS.json` source links across 46+ ranges, and generated **257 per-manufacturer `README_DOC.md` guides** (`93` in `sources/<Vendor>/` + `164` in `production/<Vendor>/`) with bidirectional source ↔ CSV/INI traceability and exact register counts.
  - Audited and archived official primary manufacturer manuals (Kamstrup MULTICAL, KEBA P30, ABB ACS580, Mitsubishi FR-E800, SolaX G4, ICPDAS M-7000, Hager ECR, Sigenergy SigenStor, go-eController, Stiebel Eltron ISG, NIBE, Systemair, E+E EE210, AlphaESS, SMA, Socomec, DENT, ORNO, Phoenix Contact, Danfoss, Chint, Waveshare, Teltonika, Moxa, Ingeteam, Fronius, Lufft, Victron, Delta), expanding `production/` from `655` to **`864` certified CSV/INI pairs (`1,728` files, `205,521` CSV data rows) across `164` manufacturers** backed by **`426` SHA-256 archived documents across `93` vendors**.
  - Added new vendor engines (`hvac_sensors_maps.py`, `solar_bess_maps.py`, `meters_pq_maps.py`, `drives_pumps_maps.py`, `io_evse_ups_maps.py`, `fronius_maps.py`, `delta_maps.py`, `sunspec_pics.py`, `lufft.py`, `victron.py`), deterministic full-pack builder `scripts/rebuild_definitions.py` (`888` CSV / `881` INI / `111` lossless `classic-split64/` variants), **`864 / 864` unique per-model wiring PNGs**, synchronized HD CAD plates, and overhauled `README.md` / `README.fr.md` and `docs/*.md` for readability.
- Executed a full double-pass regeneration matrix across all 18 vendor engines (`tests/test_massive_regeneration_matrix.py`), all 655 `production/` INI regenerations, 24 `catalog/` (`Gill` + `IMT`) pairs, and all 394 `sources/MANIFEST.json` SHA-256 archives; enriched `Shelly/Pro_3EM` (23 -> 69 registers) and certified 7 new official definitions (`Eastron/SDM230_Modbus`, `Eastron/SDM72D_M`, `Shelly/Pro_EM_50`, `Lovato/DMG_Series`, `Lambrecht/uSonic_Modbus`, `Moxa/ioLogik_E1242`, `Teltonika/RUTX11`), expanding `production/` to **`655` definitions (`1,310` CSV/INI files, `185,893` CSV data rows, `152` manufacturers)** backed by **`394` SHA-256 archived documents across `77` manufacturers**.
- Added unique per-equipment/reference wiring illustrations (`655 / 655` unique PNGs stamped with CSV SHA-256 prefix via `scripts/dev_actions.py refresh-wiring`) and on-demand single-PNG rendering in Web Studio (`web/wiring_bundle.py`), refreshed bilingual documentation & quick navigation (`README.md`, `README.fr.md`, `docs/index.md`, `docs/wiring-guide*.md`, `production/README.md`), and synchronized HD commissioning atlas plates & issue templates to `655 / 152`.
- Added canonical `DefFileGenerator/catalog_service.py` shared by CLI (`deffilegen catalog {search,verify,regenerate-ini}`) and Web Studio REST API (`GET /api/catalog/search`, `GET /api/catalog/verify`), providing unified provenance-linked catalog search, 5-Pillar + Classic INI byte-parity verification, and deterministic `.ini` regeneration (`tests/test_catalog_service.py`, 100% strict `mypy`, registered across `DefFileGenerator.spec` and `REQUIRED_WHEEL_FILES`).
- Archived 2 additional official manufacturer manuals in Wave 4 (`Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf`, `Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf` -> `387` SHA-256 archived documents across `72` manufacturers) and generated certified WebdynSunPM/Classic definitions for `Siemens/SENTRON_PAC4200` (67 registers, Table A-1 & Table A-14) and `Lufft/WS501_UMB` (54 registers, Section 19.7.3.3 FC 0x04), bringing `production/` to **`648` definitions (`1,296` CSV/INI files, `185,750` CSV data rows, `148` manufacturers; `648 / 648` 5-Pillar PASS, `648 / 648` INI byte-parity, `1,292 / 1,292` pre-existing golden baseline parity)**.
- Enabled 100% strict `mypy` (`disallow_untyped_defs`, `no_implicit_reexport`, `warn_return_any`) across all remaining runtime modules (`DefFileGenerator/extractor.py`, `DefFileGenerator/excel_modbus_extractor.py`).
- Completed the Astral toolchain audit (`uv 0.13.1` **GO**, `Ruff 0.16.7` **GO**, `ty 1.4.0` **NO-GO** due to `customtkinter`/`# type: ignore` script-fallback/decorator false positives; retained `mypy 2.3.1`), fixed the 9 real type-narrowing findings in `def_gen.py`, `extractor.py`, `excel_modbus_extractor.py`, `pdf_parser.py`, and `web/app.py`, added bounded Windows `PermissionError` retry in `DefFileGenerator/io_utils.py:_atomic_replace`, and added `T_FLOAT` / `T_STR<N>` type normalization in `DefFileGenerator/def_gen.py`.
- Archived 6 official manufacturer manuals under `sources/` (`385` documents across `72` manufacturers) and generated 9 certified WebdynSunPM/Classic definitions (`Vaisala/WXT530`, `Finder/7M24`, `Finder/7M38`, `Eastron/SDM120_Modbus`, `Circutor/CVM_C10`, `Circutor/CEM_C31`, `Janitza/UMG96-PA`, `Janitza/UMG96RM`, `Janitza/UMG104`), expanding the catalog to **`646` definitions (`1,292` files, `185,629` CSV data rows, `148` manufacturers; `646 / 646` PASS)**.
- Institutionalized the permanent **Builder <-> Challenger** adversarial governance system: added [`.autonomy/CHALLENGE_PROTOCOL.md`](.autonomy/CHALLENGE_PROTOCOL.md) (3-round evidence/attack/sign-off loop, 6-axis Challenge Rubric, `owner_agent != challenger_agent` veto, 3-retry escalation to `architect` + ADR), [`.autonomy/challenge_ledger.json`](.autonomy/challenge_ledger.json), upgraded all 8 `.autonomy/agents/*.md` specs + `roles.md` pairing matrix, enforced in-memory `AGENT_REGISTRY` / `LEGACY_AGENT_ALIASES` / `DEFAULT_CHALLENGER` and `owner_agent != challenger_agent` inside `.autonomy/gatekeeper_main.py` (`--check governance` + cold `Governance audit`), and added `scripts/dev_actions.py governance-audit` plus same-file `#anchor` TOC validation in `docs-audit`.
- Synchronized packaging & CI SSOT across `DefFileGenerator.spec` (`CLI_WEB_HIDDENIMPORTS`), `scripts/dev_actions.py`, `verify_all.py`, and `.github/workflows/ci.yml` (`REQUIRED_WHEEL_FILES`), ratcheted `--cov-fail-under=75`, wired `docs-audit` and `governance-audit` into `ci.yml`, expanded `catalog-integrity.yml` triggers, tightened `build-exe.yml` doc skip filters, and aligned `README.md`, `README.fr.md`, and `docs/*.md` (including `docs/catalog-audit.md` 637/1,274/185,353/146 parity and `docs/security.md` EN/FR controls).
- Streamlined architecture and workspace hygiene: extracted shared `DefFileGenerator/vendors/_base.py` (`BaseVendorDefinitionsEngine`, `BaseCategoryVendorEngine`, `BaseProductionVendorEngine`, `BaseSearchVendorEngine`, `ModbusRegisterDef` with atomic `staged_text_output` writes) across all 11 vendor engines (~1,190 duplicated lines eliminated), modularized `web/app.py` into `web/schemas.py` and `web/middleware.py` with backward-compatible re-exports, registered `_base` in `DefFileGenerator.spec`, and removed ~5.8 GiB of stale local worktrees, merged branches, and disposable caches.
- Integrated Studio SunSpec target validation (`web/sunspec.py`), serialized snapshot history (`DefFileGenerator/version_manager.py`), optional desktop dependency isolation (`--extra gui`), extraction bank preservation & ledger identity guards (`def_gen.py`, `extractor.py`, `webdynsun_ini.py`, `io_utils.py`, `main.py`, `sunspec/generator.py`), `32 bit FP` / `ASCII (N bytes)` type normalization, `Format`-vs-`Type` column disambiguation, and read-only FC02/FC04 `CMD_*` guard (`knowledge_miner.py`).
- Archived 13 manufacturer specifications into `sources/` (`379` documents across `69` manufacturers) and added 10 certified production definitions across 9 new manufacturers (`637` CSV/INI pairs / `146` manufacturers): `AdvancedEnergy/AE1000NX_SunSpec`, `PDL/Elite440`, `PQPlus/UMD96`, `Pixii/PowerShaper`, `Sinapsi/TCP_Modbus_Server`, `Tbox/Acero_SCADA`, `Vectron/RPS450TL`, `YaskawaSolectria/XGI_1000`, `Zigor/STR20_50`, and `Zigor/STR120_250`.
- Added in-package loopback `DefFileGenerator/virtual_lab/modbus_sim.py` (Inverter, Meter `address_offset=-1`, BESS 260-cell/80-temp FC04 profiles, CSV/INI closed-loop pollers, `--self-test`), deterministic hostile-manual generator (`scripts/generate_hostile_manuals.py`) with fuzz suite (`tests/fuzz/test_hostile_manuals_fuzz.py`), gatekeeper `--full` / `--check` modes, agent role specs, and [ADR-0002](docs/adr/0002-virtual-modbus-lab-and-fuzz-corpus.md).
- Fixed `web/app.py` formatting regression on `main`, unified library path containment across inspect/wiring/companion-ini/bundle helpers, switched vendor CSV writers (`classic`, `goodwe`, `sma`, `x7`) to atomic `staged_text_output`, and removed 3 duplicate legacy tags from `FoxESS/G_MAX`.
- Keep nonzero sub-micro coefficients such as 1e-07 when six decimal places would erase the measurement. Reject zero gain divisors. Studio reports unsupported rows in the preview issues.

- Added a loopback Modbus lab, real Studio upload and browser checks, a synthetic document corpus and a locked verification environment.
- Added JSON diagnostics, bounded batch conversion and explicit paired Classic counter exports. See [catalog compatibility](docs/catalog-audit.md).
- Added [English and French guides](docs/index.md) covering document intake, gateway output and verification.


### Added
- **Wave 1 Engineering Upgrades (`ACT-01`..`ACT-04` — Web Studio, Desktop GUI & Strict Typing)**:
  - **Interactive Wiring Diagram Viewer (`ACT-01`)**: Added `/api/wiring/plates`, `/api/wiring/image/{kind}/{image_name}` (strict PNG allowlist + path containment), and `/api/library/{filename}/wiring`, surfaced in the Web Studio Library Inspector **Wiring Diagram** sub-tab with matching HD CAD plates and native `<dialog closedby="any">` fullscreen zoom lightbox.
  - **WebdynSun Classic (`.ini`) Inspector & Paired Deployment ZIP (`ACT-02`)**: Added `/api/library/{filename}/companion-ini` (verifies `.ini`, parses `Modbus_RequestsTables` / `Modbus_VariablesTables`, flags omitted `U64`/`I64`/`F64` registers) and `/api/library/{filename}/bundle` for 1-click paired deployment ZIP download (`.csv` + `.ini` + `sources/*.md` + per-range wiring PNG), verified by `DefFileGenerator/tests/test_web_wiring_and_bundle.py` and expanded `interface_frontend_contracts.js` checks.
  - **Non-Blocking Desktop GUI Workers (`ACT-03`)**: Offloaded interactive Excel workbook sheet inspection and strict CSV validation in `DefFileGenerator/gui.py` to daemon background threads with monotonic generation tokens, bounded main-thread `_ui_queue` dispatch (eliminating cross-thread Tcl calls across all background workers), and close-safe guards.
  - **Incremental Strict Mypy Enforcement (`ACT-04`)**: Locked 16 core module patterns (`def_gen`, `main`, `io_utils`, `webdynsun_ini`, `production_governor`, `project_layout`, `batch_parser`, `duplicate_detector`, `range_consolidator`, `versioning`, `discovery.*`, `sunspec.*`) under strict `[[tool.mypy.overrides]]` in `pyproject.toml`.
- **Full CI/CD Automation Suite, Developer Action Runner & Engineering Roadmap**:
  - Added 6 new GitHub Actions workflows (`catalog-integrity.yml`, `security-and-codeql.yml`, `catalog-maintenance.yml`, `performance-and-stress.yml`, `pr-assistant.yml`, `release-prepare.yml`), `.github/dependabot.yml`, `.github/PULL_REQUEST_TEMPLATE.md`, and structured YAML Issue Forms under `.github/ISSUE_TEMPLATE/`.
  - Added unified local & CI CLI runner `scripts/dev_actions.py` (12 developer commands: `quick`, `full`, `catalog`, `docs-audit`, `security`, `stress`, `refresh-catalog`, `refresh-wiring`, `scaffold-range`, `bump-version`, `release-check`, `list`), documented in `docs/GITHUB_ACTIONS_AND_DEV_WORKFLOWS.md` and `docs/ROADMAP_NEXT_ACTIONS.md`, with regression tests in `DefFileGenerator/tests/test_dev_actions_and_workflows.py`.
- **Official-Source-Verified Production Range Extensions (6 New Ranges, 3 New Manufacturers — `1,244` Certified Pairs / `137` Manufacturers)**:
  - `Smappee/Infinity` (`MET_Smappee_Infinity_Generic.csv`/`.ini`, `FC 03`, Low-Word-First `F32_W`/`I32_W`, local workbook archived).
  - `Fronius/SmartMeter_TS` (`MET_Fronius_SmartMeter_TS_Generic.csv`/`.ini`, SunSpec Model `1` + Float AC-Meter `21x`, local workbook archived).
  - `Eastron/SDM630_Modbus_V2` (`MET_Eastron_SDM630_Modbus_V2_Generic.csv`/`.ini`, `FC 04`, IEEE 754 Big-Endian `F32`, 0-based PDU).
  - `Shelly/Pro_3EM` (`MET_Shelly_Pro_3EM_Generic.csv`/`.ini`, `FC 04`, CDAB word-swapped `F32_W`/`U32_W`).
  - `KEBA/KeContact_P30` (`OTH_KEBA_KeContact_P30_Generic.csv`/`.ini`, Modbus TCP `:502`, Unit ID `255`, DIP `DSW1.3=ON`).
  - `Sigenergy/SigenStor_Plant_ESS` (`BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv`/`.ini`, Modbus TCP `:502`, Plant Slave ID `247`, `FC 04` `30000+` & `FC 03` `40000+`).
  - Generator script: `scripts/generate_verified_extensions.py`.
- **Complete 137-Manufacturer Source Provenance Catalog (`docs/MANUFACTURERS_SOURCES_CATALOG.md`)**:
  - Generated by `scripts/generate_manufacturers_sources_catalog.py`, mapping 100% of all 137 manufacturers (`1,244` ranges) across `LOCAL_ARCHIVED`, `LOCAL_RANGE_EVIDENCE`, and `OFFICIAL_REFERENCE` tiers, alongside `112` SHA-256 verified documents in `sources/MANIFEST.json`.
- **Expanded Hardware Wiring Atlas (21 HD Plates + 1,244 Per-Range Topology Diagrams)**:
  - Added 6 reproducible HD 2800×1640 CAD wiring plates (Sheets 15–20) via `scripts/generate_wiring_atlas_plates.py` covering Utility/C&I BESS (`Dyness`, `MarsEnergy`, `X7`, `FoxESS`, `Sigenergy`), SMA & Sungrow plants, SolarEdge/Growatt/KACO/CyberPower inverters, Kipp & Zonen `DustIQ` weather bus, EVSE/Smart Meters/I/O/CT safety, and the WebdynSunPM commissioning master matrix.
  - Upgraded `scripts/generate_wiring_illustrations.py` with protocol-aware topologies (**Modbus TCP `:502`**, **RS-485 2-wire**, **Weather Sensor RS-485 + DC PSU**), verified vendor commissioning hints, zero-overlap layout, and exact 1-to-1 bijection across all `1,244` production definitions.

### Changed
- **Full Catalog Regeneration & Exact-Decimal WebdynSun `.ini` Upgrade**:
  - Regenerated all 3,784 WebdynSun `.ini` companions across all 8 catalog roots using exact-Decimal conversion (upgrading 152 `.ini` companions) and synchronized `VERSIONS.json`, `CATALOG.json`, `SOURCES.md`, and catalog `README.md` indexes.
- **Repository Architecture Hygiene & Portability**:
  - Removed obsolete root fixture leftovers (`stress_test_data/`, `torture_test/`, `sample_technical_report.md`), guarded SMB share probes behind `ENABLE_NETWORK_SHARE_TESTS=1`, scrubbed all hardcoded personal workstation paths and absolute local `file://` URIs, and synchronized all Markdown documentation and the technical booklet to v0.5.0 / Python `>=3.11`.

## [0.5.0] - 2026-11-29

### Added
- **Performance, Zero-Warning Startup & Web Studio Caching**:
  - Eliminated the `DefFileGenerator.batch_parser` <-> `DefFileGenerator.main` eager circular import so `python -m DefFileGenerator.main --version` executes cleanly under `-W error::RuntimeWarning`.
  - Replaced unpruned `.rglob(...)` directory walks with `DefFileGenerator.io_utils.iter_definition_csvs` and `find_definition_file` across `report_generator.py`, `version_manager.py`, `knowledge_miner.py`, `web/app.py`, `scripts/validate_production.py`, and production test suites (automatically pruning `sources/` trees).
  - Optimized `production_governor.verify_file_pillars()` with single-pass CSV decoding, cached `Generator` reuse, and fast-path Modbus type/register-count lookups in `def_gen.py` (reducing `scripts/validate_production.py` across 1,194 certified files from ~9.95s to ~5.0–5.9s while eliminating duplicate overlap log spam).
  - Implemented thread-safe, mtime-validated in-memory catalog and health-count caching in `web/app.py` (`~6–8.5x` faster warm `/api/library` responses, strict `os.path.exists` pre-checks, and unified `_resolve_library_file` containment validation).
- **Packaging, Security & Expanded Unit Coverage**:
  - Updated `DefFileGenerator.spec` to bundle all 51 runtime modules under `DefFileGenerator/` (including `sunspec.*`, `discovery.*`, `version_manager`, `duplicate_detector`, `webdynsun_ini`, `x7_generator`), plus `lxml`, `pydantic`, and `web/static` assets, guarded by AST verification in `test_build_exe.py`.
  - Upgraded `pillow==13.0.0`, `certifi==2026.11.20`, and `setuptools==84.2.1` and raised minimum Python floor to `>=3.11` (CI matrix 3.11–3.13), resolving all 45 Dependabot security alerts.
  - Added comprehensive offline unit test suites (`test_opt_core.py`, `test_web_catalog_cache.py`, `test_discovery_unit.py`, `test_sunspec_pics_unit.py`, `test_pdf_parser_unit.py`), expanding total coverage across `discovery/`, `sunspec/pics_parser.py`, and `pdf_parser.py` to 95–99% (4,806 collected tests).
- **SMA STP-X Semantic Retraining & French Telemetry Harmonization (FIND-029)**:
  - Unicode `NFKD` combining accent stripping in `clean_variable_key` to seamlessly correlate accented French Modbus documents (`réseau`, `température`, `réactive`) with unaccented vocabulary keys.
  - Native French Modbus register semantic inference in `infer_sunpm_tag`:
    - Phase-to-phase voltages: `l1 et l2`, `l2 contre l3`, `l3 contre l1` correctly mapped to `U_AC_L1L2`, `U_AC_L2L3`, `U_AC_L3L1` (preventing misclassification as phase-to-neutral `U_AC_1`).
    - Grid currents: `courant du reseau`, `phase l1_0` / `l1_1` mapped to `I_AC` and `I_AC_1`.
    - Per-phase active power: `puissance l1`, `puissance l2`, `puissance l3` mapped to `P_AC_1`, `P_AC_2`, `P_AC_3`.
    - Internal cabinet temperature: `temperature interieure` / `temperature intérieure` mapped to `TEMP_INT`.
    - DC intermediate circuit voltage: `tension du circuit intermediaire` mapped to `U_DC`.
  - Upgraded both `production/INV_SMA_STP_X.csv` and `Definitions/INV_SMA_STP_X.csv` to 37 canonical, unique SunPM tags with 0 duplicates, strict sequential indices, and strict UTF-8 without BOM.
  - Merged 19 SMA STP-X mappings into `DefFileGenerator/dataset_knowledge.json`, achieving 36,282 total mappings across 5,044 definitions and 1,283,020 registers.
  - Added dedicated test suite `DefFileGenerator/tests/test_sma_stpx_learning.py` (4 tests, 66 subtests, all passing).
- **Five-Pillar Production Registry Audit Suite (`scripts/validate_production.py`)**:
  - Full automated validation of all 1,118 production definition files in `production/` against 5 non-negotiable pillars:
    1. Header integrity: Exact 11-column header `Index;Info1;...;Info10`.
    2. Index sequence: Strict 1-based sequential integers `1..N`.
    3. Register validity: Modbus addresses strictly within 0..65535, valid Webdyn types and actions.
    4. Tag uniqueness: No duplicate variable tags per definition.
    5. Encoding hygiene: Strict UTF-8 without prohibited BOM markers.
  - Achieved 100% compliance: **1,118 / 1,118 files valid**.
- **100+ Equipment Industrial Multi-Vendor Test Battery (`DefFileGenerator/tests/test_100_equipements_battery.py`)**:
  - Comprehensive battery of 107 test cases covering 101 distinct industrial equipment models across 50 world manufacturers and all 6 functional categories (Batteries, Loggers, IO Modules, Sensors, Meters, Inverters).
  - Multi-vendor live document extractions across heterogeneous vendor media: Mars BESS Excel, Mars EMS LC Excel, Solargate Industrial PDF, FoxESS PDF, and Stress Controller XML (>5,000 registers).
  - Validates total volume (>18,000 registers) and manufacturer diversity (>=35 manufacturers) in 0.20s with standalone Markdown report generation (`docs/audit/BATTERY_100_EQUIPMENTS_REPORT.md`).
- **ABB PVS 800 Central Inverter Definition Hardening & Verification (`Definitions/ABB/PVS800/WebdynSunPM/` — formerly flat `Definitions/INV_ABB_PVS800-57B.csv`)**:
  - Full audit and training on all 4 PVS 800 variants and official ABB Modbus adapter specifications (`PVS800_Work.xlsx`, `PVS800-57B - Manuel firmware(table modbus).pdf`, `PVS800_central_inverters_RevN_EN_lowres_Modbus avec adaptateur.pdf`, and engineer notes).
  - Converted legacy CP1252 encoding to UTF-8 (subsequently standardized to strict UTF-8 without BOM under Apollo Pillar 1, resolving fatal `0xB0` degree symbol decode crash on strict UTF-8 readers).
  - Enforced word-swapped endianness on all 1,003 32-bit registers (872 `U32` -> `U32_W` and 131 `I32` -> `I32_W`) per ABB Modbus adapter architecture.
  - Enforced Function Code 3 (Read Holding Registers) across all parameter rows per official ABB FSCA-01 and FENA adapter specifications (FC 04 is unsupported on ABB drives and causes Illegal Function exceptions).
  - Mapped canonical SunPM tags (`U_DC`, `I_AC`, `FREQ`, `U_AC_L1L2`, `S_AC`, `P_AC`, `Q_AC`, `PF`, `P_RATED`, `E_TOT`, `E_DAY`, `TEMP_AMB`, `TEMP_INT`, `R_ISO`, `FAULT_CODE`, `cmdPwrPct`, `WMaxLimPct_RmpTms`).
  - Verified Mode 3 parameter-mapped addressing formula (`256 * Group + 2 * Index - 1`).
  - Dedicated regression test suite created (`DefFileGenerator/tests/test_abb_pvs800.py`) passing with 100% compliance.
- **Answer Drives Solargate Solar Inverter Definition (`Definitions/INV_AnswerDrives_Solargate.csv`)**:
  - Full end-to-end extraction from 179-page factory manual `ADSolargateManENHWSW 02-11-09 (1).pdf` (Appendix BB).
  - 288 validated Modbus registers covering holding registers (telemetry: DC bus voltage, AC line currents, voltages, power factor, frequency, active/reactive powers, energy counters) and supervisory coils (trip status, run/stop states, auxiliary protections).
  - 100% compliant with WebdynSunPM schema (0 errors, 0 warnings).
  - Comprehensive dedicated automated regression test suite (`DefFileGenerator/tests/test_answer_drives_solargate.py`).
- **Omni-Corpus Multi-Format Training Engine Across Every Single Equipment (`DefFileGenerator/dataset_knowledge.json`)**:
  - Ingested **5,041 equipment definitions** across all 5 technical formats: **3,223** CSV definitions, **177** multi-sheet Excel workbooks, **1,312** Webdyn INI profile configuration tables (`Modbus_VariablesTables`), **4** XML register maps, and **325** PDF technical Modbus protocol manuals.
  - Mined **1,282,373 Modbus registers** and indexed **36,035 unique variable-to-canonical-tag mappings** across **242 SunPM canonical tags** representing all 252 energy equipment manufacturers.
  - Model serialized cleanly to `DefFileGenerator/dataset_knowledge.json` (1.97 MB) with sub-50ms lazy loading.
- **Multi-Format CLI Training Subcommand (`DefFileGenerator/main.py` & `knowledge_miner.py`)**:
  - Extended `deffilegen train` CLI with `--include-all`, `--include-excel`, `--include-ini`, `--include-xml` to mine from heterogenous equipment documentation directly.
- **Expanded SunPM Canonical Tags & Normalization (`DefFileGenerator/knowledge_miner.py`)**:
  - Added canonical command tags (`CMD_Q_RAMP_TIME_S`, `CMD_Q_REVERT_TIME_S`, `CMD_PF_RAMP_TIME_S`, `CMD_PF_REVERT_TIME_S`, `CMD_BATTERY`), battery tags (`U_CELL_MAX`, `U_CELL_MIN`, `TEMP_MAX`, `TEMP_MIN`), and alarms (`ALARM_1`..`ALARM_16`).
  - Added legacy normalizations for `PAC`, `serialNumber`, `WattHours`, `P_PV`, `V_BAT`, `I_BAT`, `V_CELL_MAX`, `V_CELL_MIN`, and `total_discharge_energy`.
- **Semantic Disambiguation Guardrails (`DefFileGenerator/knowledge_miner.py`)**:
  - Hardened negative lookaheads preventing remote commands from intercepting percentage vs. absolute setpoints, phase-to-neutral voltages (`U_AC_1`) from intercepting phase-to-phase voltages (`U_AC_L1L2`), and telemetry tags (`P_AC`, `Q_AC`) from matching command/setpoint variables.

### Fixed
- **Knowledge Miner Regex Boundary Overlap (`DefFileGenerator/knowledge_miner.py`)**:
  - Added word boundary `\b` after `[c3]` in AC Phase C regex `\b(?:phase\s*[c3]|line\s*[c3]|l3\b|ic\b|iac3\b)` to prevent general `Line current` from being misclassified as Phase C (`I_AC_3`) instead of overall AC current (`I_AC`).
- **ABB PVS800 CP1252 Non-ASCII Decoding (`Definitions/ABB/PVS800/WebdynSunPM/`)**:
  - Re-encoded legacy Windows CP1252 CSV files containing degree symbols (`0xB0` in `°C`) into atomic UTF-8 (standardized to UTF-8 without BOM under Pillar 1) to prevent fatal decoding crashes in strict UTF-8 readers.
- **Openpyxl Inflated Worksheet Traversal (`DefFileGenerator/extractor.py`)**:
  - Clamped column traversal to `min(max_c, 100)` when `max_r * max_c > MAX_EXCEL_SHEET_CELLS` to prevent `ExtractionError` on sparse sheets with full-row formatting (e.g. Sungrow BESS protocol workbooks).
- **Missing Register Name Resilience (`DefFileGenerator/def_gen.py`)**:
  - Safely handled rows with missing or None `Name` without crashing on case conversions, defaulting to `Register_{address}` when address is provided.

## [0.4.0] - 2026-11-04

### Added

- **Dyness DH-Series Commercial & Industrial BESS Generator (`DefFileGenerator/dyness_generator.py` & `generate_dyness_definitions.py`)**:
  - Full end-to-end parsing of Dyness DH-Series Modbus communication protocols (V1.0 through V2.2) and automated WebdynSunPM CSV definition generation.
  - Dedicated support for `DH200Y` (Liquid-Cooled 232 kWh platform with 260 individual cell voltages at 0.001 V, 80 cell temperatures with -40.0 °C physical offset, PCS Position #4, and chiller cooling loop).
  - Dedicated support for `DH200F` (Air-Cooled 215 kWh high-voltage platform with 240 cell voltages, 60 cell temperatures, PCS Position #5, DCDC modules, and AC HVAC unit).
  - Dedicated support for `DH100F` (Air-Cooled 100 kWh C&I platform with 240 cell voltages, 60 cell temperatures, and unified telemetry).
  - Universal `DH_Series_Generic` superset definition linking all modular battery blocks, fire protection, and ambient temperature/humidity sensors.
  - Added 4 definitions to `Definitions/` (bringing library to 129 models), `Dyness_DH_Series_Definitions/`, `generated_definitions/`, and `tagged_definitions/`.
- **FoxESS P3 & H3 Pro Commercial Inverter Suite (`generate_foxess_definitions.py`)**:
  - Generates 30 production-grade definitions in `FoxESS_P3_H3_Pro_Definitions/` covering P3 Pro, H3 Pro, Common Inverter, Meter, Battery, and All-In-One (1,233 registers).
- **Metadata Auto-Inference Expansion (`DefFileGenerator/main.py`)**:
  - Registered `Dyness`, `Mars`, and `FoxESS` into `KNOWN_MANUFACTURERS`.
  - Automatic category classification for BESS platforms (`dh200y`, `dh200f`, `dh100f`, `dyness`, `bms`, `bess`) mapping to `Battery`.
- **Deep Metrological & Schema Audit Suite (`scratch/deep_audit_all_definitions.py`)**:
  - Audits 2,360 definition files across 5 repository libraries (765,377 registers) verifying 100.0% schema validity, zero tag duplicates, and sequential 1-based indexing.
- **Python Public API Exports in `DefFileGenerator/__init__.py`**:
  - Exposed `DynessDefinitionGenerator`, `DynessProtocolParser`, and `generate_dyness_definitions` in root package `__all__`.
- **Environment Auto-Discovery for VS Code Run & Debug**:
  - Built-in `.venv/Lib/site-packages` auto-discovery in `dyness_generator.py`, `generate_dyness_definitions.py`, `mars_generator.py`, and `generate_mars_definitions.py`, preventing `ModuleNotFoundError` when run via system Python.
- **Test Battery Expansion**:
  - Expanded test coverage to 1,113 automated tests across unit, integration, adversarial security, web concurrency, and performance suites (1,108 passing, 0 failures, 5 offline skipped).

### Security

- **CSV Formula Injection (DDE) Neutralization**:
  - Systematic application of `Generator.sanitize_csv_field()` across all definition generator outputs (`dyness_generator.py`, `mars_generator.py`, `def_gen.py`), quoting formulas starting with `=`, `+`, `-`, `@`, `|`, `%` without corrupting legitimate signed numbers (`-40.0`, `+25.0`).
- **Comprehensive Boundary & Bomb Defenses**:
  - Rejection of malformed Unicode, XML DTDs (XXE), ZipSlip path traversal, and excessive Excel archive/worksheet decompression expansion.
- **Bandit AST Security Audit**:
  - 25,347 lines of code scanned with zero High and zero Medium vulnerabilities.

### Fixed

- **Modbus Register Spans & Addressing**:
  - Validate complete Modbus register spans and explicit word/byte swap aliases (`_w`, `_b`, `_wb`).
  - Preserve zero addresses/factors and reciprocal scaling precision; support small-address headerless Excel tables and separate RAW byte lengths.
  - Corrected address parsing in `_write_dh100f` to safely split underscore-separated string addresses.
- **Staged Definitions & Failure Reporting**:
  - Validate staged definitions before file or stream publication, preserve source aliases and previous destinations, and report generation failures reliably.
- **Web & Multipart Processing**:
  - Bound multipart requests before parsing, offload web processing, and align previews/counts/downloads with serialized output.
- **GUI & CLI Stability**:
  - Fix GUI JSON exports, overwrite prompts, quiet flags, and stale browser results.
  - Standardized Windows/Webdyn CRLF (`\r\n`) line terminators across all generator CSV outputs.

### Performance

- **High-Throughput Generator Execution**:
  - Benchmarked throughput: Dyness generation at 4,632 registers/s, Mars generation at 28,272 registers/s.
  - Zero CRT file descriptor leaks and memory heap growth bounded below 30 KB across 185,000+ generated registers.

## [0.3.0] - 2026-11-02

### Added

- **`deffilegen batch` High-Throughput CLI Subcommand**: Converts entire directories of mixed manufacturer documents (`.pdf`, `.xlsx`, `.xlsm`, `.csv`, `.xml`) with metadata auto-inference, recursive scanning (`--recursive` / `-r`), multi-threaded parallel worker execution (`--jobs` / `-j`), SunPM tagging (`--tag`), strict schema validation (`--strict`), overwrite protection (`--force`), and aggregated Markdown reporting (`--report`).
- **Pydantic v2 Response Models in `web/app.py`**: Fully typed request/response contracts (`HealthResponse`, `ValidationIssueItem`, `ConvertResponse`, `ValidateResponse`, `TagResponse`, `AuditResponse`, `LibraryItem`) generating comprehensive, interactive OpenAPI / Swagger documentation (`/docs` and `/redoc`).
- **Web Studio UX & Accessibility Enhancements**: Integrated non-blocking toast notifications (`showToast`), one-click clipboard copy buttons for definition CSVs, live table search filters for preview tables, full W3C ARIA tab pattern implementation (`role="tablist"`, `role="tab"`, `role="tabpanel"`), and keyboard arrow navigation.
- **Filename Metadata Auto-Inference Engine**: Token-based entity detection in `DefFileGenerator/main.py` resolving 60+ manufacturers and equipment categories (`Inverter`, `Meter`, `Sensor`, `Battery`, `Communication`, `Io`) with zero substring collisions (e.g. `pyranometer` vs `meter`).
- **Industrial Web Studio v0.3.0 (`web/static/`)**: Modernized 4-tab interface:
  - Tab 1: **Convert Datasheet** (drag-and-drop ingestion, live preview, export)
  - Tab 2: **SunPM Tagger** (canonical semantic tag enrichment, category override)
  - Tab 3: **Validator & Auditor** (Modbus address overlap detection, auto-repair)
  - Tab 4: **Equipment Library** (real-time searchable catalog of 125 pre-validated definitions with one-click downloads)
- **FastAPI Endpoints in `web/app.py`**:
  - `POST /api/tag`: Multi-part tag enrichment endpoint.
  - `POST /api/audit`: Comprehensive schema validation and auto-repair endpoint.
  - `GET /api/library`: Catalog metadata provider for all 125 industrial definitions.
  - `GET /api/library/{filename}`: Path-traversal-guarded download endpoint.
- **Wave 31 CLI & Reports Regression Suite (`test_coverage_wave31_cli_and_reports.py`)**: Dedicated test coverage bringing `main.py` coverage to 91% and `report_generator.py` to 98%.
- **Extended Web Test Suite (`test_web_extended.py`)**: 22 tests verifying all new endpoints, error states, and traversal guards.
- **Overall Project Test Coverage Reached 90%** across 1,090 automated tests (1,089 passed, 1 skipped).
- **Frontend Contract Test Suite (`DefFileGenerator/tests/interface_frontend_contracts.js`)**: Node.js contract test suite asserting DOM interaction and response processing across all 4 Web Studio tabs.

### Performance

- **Fast Test Suite Collection & SMB Stalls Elimination (81.3% speedup).** Probing unresolvable intranet UNC paths (`\\WDN-FILES.WEBDYN.COM\Support\Equipementiers`) in pytest modules caused 30–45s SMB timeout freezes per test file on Windows. Reordered probe to prioritize local drive mirrors (`<local_mirror>/Equipementiers`) and safe cached fallbacks, reducing pytest test collection latency from 13.39s (+90s SMB stalls) to **2.50s**.
- **CSV Field Sanitization Fast-Path (3.09x speedup).** Added an early ASCII alphanumeric short-circuit check (`s.isascii() and s.isprintable() and s[0].isalnum()`) in `Generator.sanitize_csv_field` avoiding character-by-character generator comprehensions, surrogate scans, and string replacements for >95% of standard Modbus table cells while preserving 100% defense against CSV formula injection (DDE attacks).
- **Cached & Short-Circuited Address Normalization (4.48x speedup).** Implemented `@functools.lru_cache(maxsize=4096)` backed helper `_normalize_address_cached` and an immediate decimal integer fast-path in `Generator.normalize_address_val`, making repetitive address parsing during mapping and validation instant $O(1)$.
- **Direct Dictionary & Set Type Lookups (1.50x speedup).** Added `_EXACT_REG_COUNTS`, `_COMMON_VALID_NUMERIC`, `_VALID_SPECIAL_TYPES`, `_CANONICAL_TYPE_SET`, and `_SHORTHAND_TYPE_MAP` to replace sequential linear tuple scans and regular expressions with $O(1)$ hash table lookups during type validation and register count calculation.
- **End-to-End Definition Generation Speedup.** Reduced processing time for 5,000-register CSV definition generation from 0.356s to 0.235s (**34% faster**) and address offset stress processing from 0.348s to 0.212s (**39% faster**) in `run_gigantic_battery.py`.

### Added

- **Apollo-Standard Autonomous Constitution & Ledgers.** Integrated `AGENTS.md` (with strict network share write protection for `\\WDN-FILES.WEBDYN.COM`), `CLAUDE.md`, `MASTER_CODEX_MISSION.md`, cross-platform bootstrap scripts (`scripts/bootstrap.ps1`, `scripts/bootstrap.sh`), and durable audit ledgers in `docs/audit/` (`PLAN.md`, `REVIEW_MATRIX.md`, `FINDINGS.md`, `VALIDATION.md`, `PERFORMANCE.md`, `HANDOFF.md`).
- **Comprehensive Project-Wide Documentation Overhaul.** Enriched `README.md`, `QUICKSTART.md`, `docs/ARCHITECTURE.md`, `DEVELOPER_GUIDE.md`, `docs/quickstart.md`, and `docs/AUDIT_REPORT.md` documenting SunPM canonical tagging (`P_AC`, `Q_AC`, `E_TOT`...), technical report generation (`report_generator.py`), industrial BESS suites (`mars_generator.py`), modern `uv` commands, and the Apollo validation framework.
- **Official Webdyn SunPM Tag Knowledge Engine & Specification (`docs/WEBDYN_TAGS_REFERENCE.md`).** Full semantic understanding and integration of `SunPM_DEfFile_Tags_v1.xlsx` across the repository. Implemented `infer_sunpm_tag`, `normalize_tag_to_sunpm`, `enrich_definition_rows`, and `enrich_definition_file` in `DefFileGenerator/knowledge_miner.py`. Supports canonical 3-phase per-phase telemetry (`U_AC_[1..3]`, `I_AC_[1..3]`, `P_AC_[1..3]`, `Q_AC_[1..3]`), MPPT and PV strings (`U_DC_MPPT_x`, `I_DC_MPPT_x`, `I_DC_STRING_x`), remote inverter commands (`CMD_ON`, `CMD_OFF`, `CMD_P_AC_SET_PERCENT`, `CMD_P_AC_SET_ABS`, `CMD_P_ENA`, `CMD_RAMP_TIME_S`, `CMD_PF`), weather sensors (`POA`, `GHI`, `TEMP_AMB`, `TEMP_CELL`), and BESS storage (`SOC`, `SOH`, `TEMP`).
- **CLI Definition Tagging Command (`deffilegen tag`).** Added dedicated CLI subcommand to automatically infer, populate, or normalize official SunPM tags on any existing or newly generated Webdyn definition CSV file.
- **SunPM Tag Knowledge Unit Test Suite (`DefFileGenerator/tests/test_sunpm_tags.py`).** Added 10 automated tests covering tag normalization, phase inference, MPPT detection, command prioritization, CSV enrichment roundtrips, and backward compatibility.
- **Industrial Definitions Library (`Definitions/`).** Standardized, audited, and cataloged 125 industrial definition CSV files covering 18,131 Modbus registers across 61 manufacturers. Every file follows the canonical 3-letter prefix convention (`INV_` for 66 inverters, `MET_` for 31 meters, `SEN_` for 21 sensors, `COM_` for 2 communication loggers, `OTH_` for 5 IO/displays) and includes a comprehensive markdown catalog `Definitions/README.md`.
- **Definitions Library Automated Test Suite (`DefFileGenerator/tests/test_definitions_library.py`).** Added 4 automated integration tests validating 100% of the 125 definition files against Webdyn schema constraints, prefix conformity, and catalog synchronization.
- **Repository Structural Reorganization.** Cleaned repository root by relocating technical audit reports (`AUDIT_REPORT.md`, `RAPPORT_AUDIT_DOCUMENTS_TECHNIQUES_WEBDYN.md`) into `docs/` and generated Mars controller CSV artifacts into `generated_definitions/`.
- **Wave 10 Hardening Regression Suite (`DefFileGenerator/tests/test_wave10_hardening.py`).** Added permanent automated tests covering surplus CSV column handling, ragged rows, GUI CLI flags, and builder environment discovery.
- **Standalone Windows Executables (.exe).** Added reproducible PyInstaller specification (`DefFileGenerator.spec`), build orchestration script (`build_exe.py`), and one-click Windows launcher (`build_exe.bat`) compiling `DefFileGenerator-GUI.exe` (windowed desktop UI) and `deffilegen.exe` (portable CLI).
- **Automated GitHub Actions Build & Release Workflow (`.github/workflows/build-exe.yml`).** Automatically compiles and smoke-tests Windows binaries on `windows-latest` runners on push to `main` (published as downloadable workflow artifacts) and on release tags `v*` (published as GitHub Release assets with zip bundles and SHA-256 checksums).
- **Build System Unit Tests (`DefFileGenerator/tests/test_build_exe.py`).** Added automated test coverage validating spec targets, package collections, CLI argument parsing, SHA-256 checksum generation, and workflow syntax.
- **Developer Onboarding Manual (`DEVELOPER_GUIDE.md`).** Detailed technical documentation describing system architecture, data pipeline, WebdynSunPM domain rules, security invariants, developer extension recipes, and validation tooling.
- **Clarity & Efficiency Benchmark Suite (`DefFileGenerator/tests/test_clarity_and_efficiency.py`).** 9 automated tests verifying domain constants, pre-compiled regex tables, frozen keyword sets, documentation coverage, and sub-millisecond type normalization performance.
- **Domain Constants in `DefFileGenerator/def_gen.py`.** Added named constants for Modbus function codes (`MODBUS_COIL`, `MODBUS_DISCRETE`, `MODBUS_HOLDING`, `MODBUS_INPUT`), address boundaries (`MIN_MODBUS_ADDRESS`, `MAX_MODBUS_ADDRESS`), and standard actions (`ACTION_WRITE_ONLY`, `ACTION_READ_ONLY`).

- **Mars Renewable / Mars Local Controller V7.0 Definition Suite (`generate_mars_definitions.py`).** Generates production-ready WebdynSunPM definitions strictly conforming to the `INV_HUAWEI_V4.csv` benchmark:
  - `MarsLocalController_V7.0_webdyn.csv` (Slave 1: BESS Concentrator with 11,704 registers, 0 errors, 0 overlaps).
  - `MarsLocalController_V7.0_EMS_Slave247.csv` (Slave 247: LC Overview & EMS Write commands with 12 registers).
  - `MarsLocalController_V7.0_RackCell_SlaveN.csv` (Slave N+1: Rack & 1,000 Cells with 5,030 registers).
  - `MarsLocalController_V7.0_AllInOne.csv` (Unified system map with 16,746 registers).
- **R&D Bible Battery Test Suite (`DefFileGenerator/tests/test_mars_and_r_and_d_battery.py`).** Automated tests verifying 100% pass rate (134/134 files) across all production R&D definition files in `<local_mirror>/DEF_PM_R&D`.

### Fixed

- **Frontend-Backend API Dual-Resilience Architecture.** Harmonized `/api/tag`, `/api/audit`, and `/api/library` response contracts between `web/app.py` and `web/static/app.js`. The backend supplies primary and alias fields (`tags_updated`/`updated_count`, `register_count`/`total_registers`, `is_valid`/`valid`, `fixed_csv_content`/`csv_content`), while the frontend employs defensive nullish coalescing (`??`) and fallback mapping.
- **Single-Source Version Centralization (`DefFileGenerator/_version.py`).** Eliminated version drift across CLI, GUI, and Web endpoints by centralizing version `0.3.0` into a single module, guarded by `tests/test_version_consistency.py`.
- **Test Isolation & Repository Working-Tree Cleanliness.** Hardened `test_mars_requested_definitions.py` to generate into isolated temporary directories and corrected `output_dir` in `test_coverage_wave31_cli_and_reports.py`, preventing tests from dirtying git status.
- **Subword & Byte Addressing Support (`U8`/`I8`).** Extended address parser and interval collision detector to handle `_0` and `_1` byte addresses without false positive overlap errors.
- **Legacy Definition Encoding Fallback.** Added automatic graceful fallback to Windows-1252 / CP1252 in lenient validation mode for historical manufacturer files containing special characters.
- **Mars Local Controller Vendor Typo Resolution.** Corrected vendor documentation typo where `Branch 2~n DC Current` was misaddressed at 71 instead of 72, avoiding 32-bit float collision.
- **Beginner Installation and Documentation Layout.** Expanded the README with an exhaustive, start-to-finish Windows executable and source installation guide for complete beginners, first-run walkthroughs, GUI/CLI/Web guides, updating, uninstalling, troubleshooting, and safety notes. Migrated all documentation, UI strings, and batch scripts entirely to English with consistent visual navigation and modern layout.
- **Documentation and Repository Hygiene.** Synchronized the README, quick starts, architecture, security, input-format, developer guide, and visual booklet with the current CLI, Web API limits, supported formats, RAW/action semantics, PDF extraction boundaries, packaging, and validation behavior. Removed dead test scaffolding identified by static analysis while retaining tested compatibility entry points and fixtures.
- **Definition Template Validity.** Fixed `generate --template --template-mode definition` so its first row is the required Webdyn metadata header instead of an incompatible `#Index` schema row; definition templates now use UTF-8 with BOM and pass strict validation.
- **Cross-Manufacturer PDF Completeness.** Added last-resort recognition for fragmented and reversed PDF headings without overriding normal exact/partial mappings. This recovered 7,513 previously omitted registers across 35 real manufacturer documents with no per-document regression in the 399-document corpus.
- **False Tag Detection.** Prevented the short token `tag` from partially matching headers such as `Voltage range`, which produced duplicate tags and invalid SofarSolar definitions.
- **Official WebdynSunPM Type Support.** Added the documented `RAW` register-sequence type with positive, even byte-length validation and restored documented constant action code `10`.
- **Production Wheel Contents.** Excluded `DefFileGenerator.tests` and stress utilities from the runtime wheel while preserving the explicitly declared web frontend assets. The CI artifact inspection now rejects wheels that omit required web files or bundle the test package.
- **Direct Script Execution for Desktop GUI (`DefFileGenerator/gui.py`).** Added parent directory to `sys.path[0]` before package imports, resolving `ModuleNotFoundError: No module named 'DefFileGenerator'` when executing `python DefFileGenerator/gui.py` directly from uninstalled environments. Added headless `--help` and `--version` CLI flags to desktop GUI launcher.
- **Surplus CSV Column Exception Hardening (`DefFileGenerator/extractor.py`).** Resolved `AttributeError: 'list' object has no attribute 'strip'` when extracting CSV files containing empty leading cells and trailing overflow columns (where `csv.DictReader` assigns a list under key `None`). Filtered `None` overflow keys from yielded dictionaries.
- **PyInstaller Virtual Environment Auto-Delegation (`build_exe.py`).** Enhanced `check_pyinstaller` to detect and automatically delegate execution to a local `.venv` containing PyInstaller when executed from an unactivated terminal or base Python interpreter.

### Removed

- **Orphan Legacy Prototype Script (`gen_mars_defs.py`).** Safely removed 611-line unreferenced root script superseded by `DefFileGenerator/mars_generator.py` and `generate_mars_definitions.py`.
- **Unused Ad-Hoc Test Artifact (`DefFileGenerator/test_input.csv`).** Removed unreferenced loose CSV file from the core package root directory.
- **Tracked Test Output Artifacts.** Untracked generated test outputs (`stress_test_data/output.csv`, `stress_test_data/output_offset.csv`, `torture_test/output.csv`, `torture_test/output_str.csv`) from version control and updated `.gitignore` with `torture_test/output*.csv` so test batteries execute without dirtying the working directory.

### Changed

- **Core Import Refactoring & Strict Typing (`DefFileGenerator/extractor.py`).** Eliminated dynamic runtime fallback imports (`Generator: Any = None`, `peek_generator: Any = None`, duplicate `_peek_generator_impl`) in favor of direct, statically-typed imports from `DefFileGenerator.def_gen`. Removed redundant `if Generator is not None:` guards in `normalize_type` and `map_and_clean`.
- **Pre-Compiled Regular Expressions.** Converted all 28 type synonym patterns in `normalize_type` to a module-level pre-compiled tuple (`TYPE_SYNONYMS_COMPILED`), eliminating per-invocation regex re-compilation. Pre-compiled address range delimiters, grouping commas, hex address matches, and slug regexes.
- **Constant Time Lookups in Extractor.** Converted table header keywords, PDF metadata markers, communication parameter keywords, and address guards to module-level `frozenset` constants.
- **Python 3.10+ Type Annotations.** Modernized all type annotations to use modern union syntax (`T | None`, `X | Y`) across all modules.
- **Documentation & In-Line Comments.** Added comprehensive Google-style docstrings and educational in-line comments in English across all classes, methods, and functions.

## [0.2.1]

Rebuilt against the current `main`. Functionally audited, hardened, and verified across both Core engine and Web service components.

### Security

- **Web API Path Traversal Defense.** Hardened `/api/convert` and `/api/validate` endpoints in `web/app.py` using `os.path.basename` to prevent directory traversal sequence attacks (e.g., `../../etc/passwd`).
- **Core Error Isolation in Web Service.** Wrapped core extraction, generator, and validation calls in explicit `try...except` blocks to safely trap core exceptions and return structured HTTP 400 JSON responses without exposing internal stack traces.
- **CSV Line-Break Injection Defense.** Enhanced `sanitize_csv_field` in `def_gen.py` to convert embedded carriage returns (`\r\n`, `\r`, `\n`) into single spaces, preventing multiline table cell descriptions from splitting and corrupting WebdynSunPM definition row syntax.
- **Web Frontend XSS Hardening.** Escaped single quotes (`'`) to `&#39;` in `web/static/app.js` `escapeHtml` to prevent script execution vectors via dynamically injected attributes.
- **Formula-injection sanitiser hardened.** `sanitize_csv_field` previously
  inspected only the raw first byte. Spreadsheet clients strip leading
  whitespace before deciding whether a cell is a formula and normalise
  full-width punctuation to ASCII, so payloads prefixed with a tab, CR, LF,
  vertical tab, form feed or NBSP — and full-width `＝ ＋ － ＠` — were written
  unescaped. The DDE pipe (`|`) was not treated as a trigger at all. Escaping
  is now decided on the first *significant* character. The numeric bypass
  additionally requires `math.isfinite()` and a strict decimal pattern, so
  `-inf`, `+nan` and `-1_000` are escaped while `-10.5`, `+25` and `1.5e3`
  remain verbatim. This closes a path from untrusted vendor documentation to
  code execution on an engineer's workstation.

### Fixed

- **Windows Openpyxl File Descriptor Locks.** Eliminated Windows `PermissionError: [WinError 32]` during temporary file cleanup by switching `Extractor.extract_from_excel` from `load_workbook(..., read_only=True)` to in-memory `io.BytesIO` parsing.
- **Multi-Encoding & Real-World CSV Ingestion.** Added multi-stage fallback decoding (`utf-16` BOM, `utf-8`, `cp1252`, `errors="replace"`) and automatic detection of WebdynSunPM metadata headers (`modbus;...`) in `Extractor.extract_from_csv`.
- **Web Filename Fallbacks.** Added fallback defaults (`"manufacturer"`, `"model"`) when sanitized parameters are empty or whitespace-only.

- **Non-reproducible output.** Column detection iterated a `set` of header
  names. Because string hashing is randomised per interpreter, targets sharing
  a pattern (`offset` matches both Address and Offset) could bind to different
  source columns between runs — the same input produced different definition
  files, and rows were silently dropped on some seeds. Header order is now
  preserved.
- **Action code `10` was discarded.** `Constant` variables (firmware 5.2.02+)
  were rewritten to `1`, changing device behaviour. The code is now preserved,
  with the fallback for genuinely unknown codes unchanged.
- **Non-atomic writes.** A failure mid-stream truncated an existing definition
  file. Output is now staged via `tempfile.mkstemp` on the same filesystem and
  moved into place with `os.replace`; no temporary file survives a failure.

### Added

- Post-generation validation for `run`, with `--no-validate` to opt out.
- `--force` guard: an existing output file is no longer silently overwritten.
- `--lenient` for `validate`, downgrading address overlaps to warnings.
- `-q/--quiet` and `--version`; `-v`/`-q` are accepted before *or* after the
  sub-command.
- Actionable diagnostics: unsupported extensions list the supported formats,
  missing flags are named with a worked example, and empty extractions suggest
  `--sheet`, `--pages` or `--mapping`.
- Expanded web unit test coverage in `DefFileGenerator/tests/test_web.py` to 11 tests covering path traversal sanitization, corrupt register uploads, definition validation checks, and temporary file lifecycle on Windows.
- Real-world manufacturer validation battery (`DefFileGenerator/tests/run_equipementiers_battery.py`) validating extraction and definition generation across 9,862 real registers from equipment manufacturer files (.xlsx, .csv, .xml).
- Dedicated 30-manufacturer benchmark suite (`DefFileGenerator/tests/test_30_equipementiers.py`) achieving 30/30 (100%) success across 10 industry manufacturers: Huawei, ABB, Fox ESS, GoodWe, Growatt, Hukseflux, Janitza, Kaco, Lettel, and Siebert.
- **Native Windows 11 Desktop Application (`DefFileGenerator/gui.py`).**
  - High-DPI per-monitor awareness via Windows 11 API `SetProcessDpiAwareness(2)`.
  - Responsive multi-threaded worker architecture (`threading.Thread`) keeping the GUI reactive without freezing.
  - Dark/Light mode theme integration matching Windows 11 system preferences.
  - 4 functional tabs: *Conversion & Generation* (with live register table preview), *Definition Validator* (line-by-line syntax & overlap inspection), *Equipment Templates* (pre-configured Inverters, Meters, Pyranometers, Batteries, Weather Stations), and *Console & Logs*.
  - Entry points: `deffilegen-gui`, `deffilegen gui`, `deffilegen --gui`, and double-click `launch_gui.bat`.
- **Smart Header Detection for PDF Tables.** Added semantic keyword density scanning across the first 4 rows of PDF tables in `Extractor.extract_from_pdf` to bypass merged title rows.
- **Structured Validation Diagnostics.** Added `validate_csv_detailed` returning `ValidationReport` and `ValidationIssue` objects for rich diagnostics across CLI, Web API, and Desktop GUI.
- **Smart Excel Header Detection in `Extractor.extract_from_excel`**: dynamically scans the first 15 rows of each worksheet to identify actual Modbus table headers, eliminating silent column misalignment caused by title, metadata, or section banners.
- **International Column Synonyms in `Extractor.COLUMN_MAPPING`**: added SunSpec and multilingual variants (`point`, `point name`, `designation`, `nom`, `grandeur`, `quantity`, `adresse`, `start reg (dec)`, `registre`, `res.`, `resolution`, `accès`, `acces`, `lecture/écriture`).
- **Enhanced Webdyn definition CSV ingestion in `Extractor.extract_from_csv`**: supports standard 4-part headers (`protocol;category;manufacturer;model`) as well as 5+ parts.
- **Enhanced strict validation in `validate_csv`**: verifying `Info1` in `(1, 2, 3, 4)`, valid WebdynSunPM Action codes, finite float precision for `CoefA`/`CoefB`, and minimum column length.
- **Added `info1`, `info2`, `info3`, `coefa`, and `coefb` aliases to `COLUMN_MAPPING` in `DefFileGenerator/extractor.py`**.

### Changed

- Register processing throughput improved ~1.46x on a 50,000-register map.
  `normalize_type` is substantially faster: twelve sequential `re.search` calls
  per row were replaced by a precompiled, specificity-ordered table behind an
  `lru_cache`. Address normalisation and type-width lookup are likewise
  memoised, action codes moved to `frozenset`, and `bisect` was hoisted out of
  the hot loop.
- Column detection reduced from O(K x T x P) to O(K) by lowercasing each header
  once instead of per probe.
