# DefFileGenerator — WebdynSunPM & WebdynSun Classic

[Français](README.fr.md) · [Bilingual Docs Hub](docs/index.md) · [Production Catalog (1,000 / 176)](production/README.md) · [Catalog Audit](docs/catalog-audit.md)

<p align="center">
  <img src="https://img.shields.io/badge/Catalog-1%2C000%20Pairs%20%7C%20176%20Vendors-0F766E?style=for-the-badge" alt="1,000 Pairs / 176 Vendors" />
  <img src="https://img.shields.io/badge/Sources-633%20Verified%20Docs%20(135%20Vendors)-1D4ED8?style=for-the-badge" alt="633 Verified Sources" />
  <img src="https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white" alt="Python 3.11+" />
  <img src="https://img.shields.io/badge/Version-0.5.0-blue?style=for-the-badge" alt="Version 0.5.0" />
  <img src="https://img.shields.io/badge/License-MIT-green?style=for-the-badge" alt="MIT License" />
</p>

> **Universal Modbus register table converter & certified Webdyn definition catalog.**  
> Extracts Modbus register maps from official manufacturer documentation (**PDF, Excel XLSX/XLSM, CSV, XML, JSON, Markdown**) and generates 5-Pillar validated **WebdynSunPM (`.csv`)** & **WebdynSun Classic (`.ini`)** definitions with deterministic 64-bit split support and full source traceability.

---

## 📊 Verified Catalog & Traceability at a Glance

| Metric | Verified Value | Where to Inspect |
|---|---|---|
| **Certified Production Definitions** | **1,000** CSV/INI pairs (**2,000** files · **223,307** CSV data rows) | [`production/README.md`](production/README.md) · [`production/CATALOG.json`](production/CATALOG.json) |
| **Covered Manufacturers** | **176** equipment manufacturers | [`production/`](production/) |
| **Archived Primary Sources** | **633** SHA-256 verified documents across **135** vendors | [`sources/README.md`](sources/README.md) · [`sources/MANIFEST.json`](sources/MANIFEST.json) |
| **Per-Vendor Provenance Guides** | **311** `README_DOC.md` files (`135` in `sources/` + `176` in `production/`) | [`production/SOURCES.md`](production/SOURCES.md) |
| **Supplementary Catalog (`catalog/`)** | **24** verified pairs (`Gill` + `IMT`) → **1,024** CSV / **1,017** INI / **130** split-64 variants | [`catalog/README.md`](catalog/README.md) · [`scripts/rebuild_definitions.py`](scripts/rebuild_definitions.py) |
| **Hardware Wiring Illustrations** | **21** HD CAD plates (`docs/images/`) + **1,024** unique per-reference PNGs (`1,000` `production/` + `24` `catalog/`) | [`docs/wiring-guide.en.md`](docs/wiring-guide.en.md) · [`docs/wiring-guide.md`](docs/wiring-guide.md) |

---

## 🧭 Quick Navigation

| What do you need? | Go directly to | Notes |
|---|---|---|
| **Find a ready-to-use definition** | [`production/README.md`](production/README.md) or `deffilegen catalog search` | Search by manufacturer, model, prefix (`INV`, `MET`, `BAT`, `SEN`, `COM`, `OTH`) |
| **Check which official doc built a file** | `sources/<Vendor>/README_DOC.md` · `production/<Vendor>/README_DOC.md` | Bidirectional source ↔ CSV/INI traceability with SHA-256 |
| **Wire an inverter, meter, EVSE, or sensor** | [`docs/wiring-guide.en.md`](docs/wiring-guide.en.md) · [`docs/wiring-guide.md`](docs/wiring-guide.md) | RS-485 2/4-wire, Modbus TCP `:502`, termination, per-model PNGs (`refresh-wiring`) |
| **Convert a new manufacturer manual** | [3-Step Quick Start](#-3-step-quick-start) | Web Studio (`deffilegen web`), CLI (`deffilegen run`), or Desktop GUI (`deffilegen gui`) |
| **Change how filenames map to ranges** | [Range rules](docs/development.md#range-classification) | Check aliases, rule order and the resulting folder before consolidation |
| **Full manuals, security & error codes** | [`docs/index.md`](docs/index.md) · [`docs/error-codes.md`](docs/error-codes.md) · [`docs/security.md`](docs/security.md) | Bilingual EN/FR technical documentation |

---

## 🏭 Supported Equipment Families (`1,000` Production Definitions)

| Category Prefix | Count | Covered Equipment Families & Flagship Vendors |
|---|:---:|---|
| **`INV`** (Inverters & Hybrid) | **437** | PV string/central/hybrid inverters: **SMA**, **Fronius**, **Huawei**, **Sungrow**, **ABB**, **Delta**, **SolarEdge**, **GoodWe**, **Solis**, **Growatt**, **Kaco**, **FoxESS**, **SolaX**, **Chint CPS**, **Ingeteam**, **Deye**, **Victron**, **SAJ**, **Kostal**, **SunSpec** |
| **`MET`** (Energy, Thermal & PQ Meters) | **208** | Smart meters, PQ analyzers & thermal/ultrasonic meters: **Socomec** (`DIRIS A20/A30/A40`, `Digiware`), **Schneider**, **Carlo Gavazzi**, **Janitza**, **ABB**, **Legrand**, **Eastron** (`SDM630MCT`), **Bender** (`iso685`), **IME** (`Nemo 96HD`), **Hager**, **Kamstrup** (`MULTICAL 403/603/803`), **DENT**, **ORNO**, **Phoenix Contact**, **Shelly**, **Circutor**, **Siemens**, **Finder**, **go-e**, **Accuenergy**, **ChauvinArnoux**, **Measurlogic**, **Rayleigh Instruments**, **Veris**, **WattNode** |
| **`OTH`** (EVSE, HVAC, Drives & I/O) | **163** | EVSE chargers (**KEBA P30**, **go-eCharger**, **Ingeteam Rapid Fusion**, **ABB Terra AC**), Heat pumps & ventilation (**Stiebel Eltron**, **NIBE**, **Systemair**), VFDs (**ABB ACS580**, **Danfoss VLT**, **Mitsubishi FR-E800**), Charge controllers (**Morningstar**), Relays & I/O (**Advantech ADAM**, **Moxa ioLogik**, **Wago 750-362**, **Waveshare**) |
| **`SEN`** (Weather & Sensors) | **102** | Pyranometers, weather stations, humidity/CO₂ & reference cells: **Kipp & Zonen** (`SMP10`, `RT1`, `DustIQ`), **Lufft** (`WS501_UMB`), **Vaisala** (`WXT530`), **Lambrecht** (`uSonic`), **E+E Elektronik** (`EE071`–`EE872`), **Apogee Instruments**, **Campbell Scientific**, **Comet**, **Elsner**, **Advantech** (`ADAM-6217`), **Hukseflux**, **DeltaOHM**, **Webdyn** |
| **`COM`** (Gateways & Plant Controllers) | **51** | Data loggers, Modbus gateways & cellular routers: **Teltonika** (`RUT200`–`RUTX50`, `TRB140`–`TRB245`), **Victron GX**, **Sinapsi**, **Tbox**, **Siel** |
| **`BAT`** (BESS & Battery Systems) | **39** | Commercial & utility BESS: **AlphaESS** (`SMILE T30`), **Dyness** (`DH100F`/`DH200F`/`DH200Y`), **Sigenergy** (`SigenStor`), **Mars Renewable**, **X7**, **Pixii** (`PowerShaper`), **Huawei LUNA**, **SunSpec Storage** |

---

## ⚡ 3-Step Quick Start

> [!TIP]
> Before parsing a manual, look for your device in [the production catalog](production/README.md) with `deffilegen catalog search --query <keyword>`.

```sh
# 1. Install dependencies (Python 3.11+ and uv)
uv sync --locked --extra web --extra dev --extra build

# 2. Convert a register map and run strict offline validation
uv run --no-sync deffilegen run tests/fixtures/chint_dtsu666_sample.json --manufacturer CHINT --model DTSU666 --category Meter -o meter.csv --diagnostics events.json
uv run --no-sync deffilegen validate meter.csv

# 3. Launch the interactive Web Studio (http://127.0.0.1:8000) or Desktop GUI
uv run --no-sync deffilegen web --host 127.0.0.1 --port 8000
# Optional desktop GUI: uv run --no-sync deffilegen gui
```

<details>
<summary><b>📦 Installation Alternatives (Windows Standalone .exe, Batch Launcher, venv, macOS/Linux)</b></summary>

1. **Windows Standalone `.exe` (no Python required)**: Download `DefFileGenerator-vX.X.X-windows-x64.zip` from [GitHub Releases](https://github.com/Cylae/DefFileGenerator/releases), extract all files, and launch `DefFileGenerator-GUI.exe` (or `deffilegen.exe` for CLI).
2. **Windows Source Folder Express Launch**: Double-click `scripts/launch_gui.bat` (or run `python scripts/run_web.py --open`).
3. **Standard Python `venv` (Windows / macOS / Linux)**:
   ```sh
   python -m venv .venv
   # Windows: .venv\Scripts\activate   |   macOS/Linux: source .venv/bin/activate
   pip install -e ".[web,dev]"
   deffilegen --version
   ```
4. **Full Reproducible Catalog & ZIP Bundle Rebuild** (`1,024 CSV | 1,017 INI | 130 split64`):
   ```sh
   python scripts/rebuild_definitions.py
   ```

</details>

---

## 🖥️ Four Interfaces, One Verified Core

| Mode | Command / Entrypoint | Best For |
|---|---|---|
| **Web Studio & REST API** | `deffilegen web --open` | Interactive table preview, SunSpec mapping, per-model wiring viewer, 1-click `.csv`+`.ini` ZIP bundle |
| **CLI (`deffilegen`)** | `deffilegen run / validate / catalog` | Batch pipelines, CI checks, address-offset fixes, `catalog verify`, `regenerate-ini` |
| **Windows Desktop GUI** | `deffilegen gui` | Offline field engineers on Windows 11 (`CustomTkinter`, non-blocking background workers) |
| **Python API** | `from DefFileGenerator import ...` | Programmatic extraction, semantic SunPM tagging, custom vendor engines |

<details>
<summary><b>🔧 Essential CLI Commands & Output Formats (WebdynSunPM CSV vs WebdynSun Classic INI)</b></summary>

- **WebdynSunPM (`.csv`)**: Strict 11-column semicolon-delimited (`;`), UTF-8 without BOM, CRLF (`\r\n`), canonical SunPM tags, all `FLOAT` mapped to `F32`, deterministic `N` vs `N+1` offset handling, zero `reserve`/placeholder registers.
- **WebdynSun Classic (`.ini`)**: Strict `[Modbus_RequestsTables]` & `[Modbus_VariablesTables]`, deterministic byte-identical regeneration (`deffilegen catalog regenerate-ini --check`). Native 64-bit registers (`U64`/`I64`/`F64`) can be exported as lossless 32-bit split pairs (`python -m DefFileGenerator.webdynsun_ini meter.csv meter-paired.ini`).

```sh
# Unified DefinitionCompiler (Modicon/byte-order intel + optimized Classic .ini + Quality Scorecard + Virtual Modbus loopback check)
deffilegen compile manual.pdf --manufacturer Acme --model Inv100 -o inv100.csv --emit-ini inv100.ini --address-convention modicon5 --byte-order CDAB --sort-registers --deduplicate drop --canonicalize-units --extract-units-from-name --verify-loopback --scorecard-json scorecard.json

deffilegen catalog search --query "Kamstrup"
deffilegen catalog verify --json
deffilegen catalog regenerate-ini --check --json
python scripts/dev_actions.py refresh-wiring
```

</details>

---

## 📚 Provenance & Per-Vendor Documentation (`README_DOC.md`)

Every archived manufacturer manual in [`sources/`](sources/README.md) is SHA-256 indexed in [`sources/MANIFEST.json`](sources/MANIFEST.json) with a classified `document_role` (`primary_spec`, `sunspec_pics`, `datasheet_reference`, `telemetry`).

Every manufacturer folder contains its own **`README_DOC.md`**:
- `sources/<Manufacturer>/README_DOC.md`: Maps each archived source manual → generated WebdynSunPM `.csv` & `.ini` files (plus a reverse index).
- `production/<Manufacturer>/README_DOC.md`: Lists every range, category, exact register count, `.csv`, `.ini`, and verified SHA-256 source link.

---

## 🛡️ Security, Architecture & Quality Gates

<p align="center">
  <img src="docs/images/webdynsunpm_pv_plant_architecture.png" alt="WebdynSunPM PV and BESS Monitoring Architecture" width="88%" />
</p>

- **Untrusted Input Defense**: CSV DDE formula injection neutralization (`sanitize_csv_field`), `defusedxml` XXE prevention, atomic writes (`staged_bytes_output` / `staged_text_output` + `os.fsync` + `os.replace`), bounded uploads (`10 MiB` / `65,536` registers), and strict path containment. See [`docs/security.md`](docs/security.md).
- **Independent Verification**: Standalone CSV/INI oracle (`tests/test_independent_oracle.py`), double-pass determinism matrix (`tests/test_massive_regeneration_matrix.py`), virtual Modbus TCP loopback lab (`DefFileGenerator/virtual_lab/modbus_sim.py`), and 5-Pillar audit (`scripts/validate_production.py`).

<details>
<summary><b>🧪 Verification & Quality Gate Commands</b></summary>

```powershell
# Complete 12-gate verification runner (CLI, hygiene, DOM parity, JS contracts, Ruff, Mypy, Bandit, UV lock, 5-Pillar 1000/1000, wheel, full pytest >=75% branch cov)
.\.venv\Scripts\python.exe .agent/skills/verification-and-e2e/scripts/verify_all.py --full

# Catalog, docs, governance & virtual lab checks
.\.venv\Scripts\python.exe -m DefFileGenerator catalog verify --json
.\.venv\Scripts\python.exe scripts/dev_actions.py docs-audit
.\.venv\Scripts\python.exe scripts/dev_actions.py governance-audit
.\.venv\Scripts\python.exe -m DefFileGenerator.virtual_lab.modbus_sim --self-test
```

</details>

<details>
<summary><b>🚨 Quick Troubleshooting FAQ</b></summary>

| Symptom | Fix |
|---|---|
| `All register addresses are shifted by +1 or -1` | Pass `--address-offset 1` or `--address-offset -1` |
| `0 registers extracted` from PDF | PDF is raster/scanned; run OCR first or use manufacturer's native XLSX/CSV |
| `File already exists` | Pass `--force` or specify a new output path |
| Excel corrupts `.csv` delimiters/encoding | Never re-save WebdynSunPM `.csv` in Excel; inspect via Web Studio or UTF-8 text editor |

</details>

---

## 📂 Repository Layout & License

```text
DefFileGenerator/
├── DefFileGenerator/   # Modular V2 packages: core/, semantics/, extractors/, cli/, gui_parts/, sunspec/ (+ data/), vendors/ (+ data/), discovery/ & virtual_lab/
├── web/                # FastAPI Web Studio backend (app.py, services/) & modular frontend (frontend/ -> static/app.js)
├── production/         # 1,000 certified CSV/INI pairs across 176 manufacturers (`<Mfg>/<Range>/`) + README_DOC.md
├── sources/            # 633 SHA-256 archived primary manuals across 135 vendors (`MANIFEST.json`) + README_DOC.md
├── catalog/            # 24 supplementary Gill & IMT pairs
├── scripts/            # Unified dev_actions.py, rebuild_definitions.py, build_web_frontend.py, wiring & validation scripts
├── tests/              # 5,330+ unit, oracle, fuzz, matrix & E2E tests
└── docs/               # Bilingual EN/FR manuals, ADRs & 21 HD CAD wiring plates (`docs/images/`)
```

Licensed under the **MIT License**. See [`docs/index.md`](docs/index.md) for all bilingual manuals, [`CONTRIBUTING.md`](CONTRIBUTING.md) to propose a change, [`SECURITY.md`](SECURITY.md) for private vulnerability reports, and [`CHANGELOG.md`](CHANGELOG.md) for release history.
