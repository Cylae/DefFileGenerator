# WebdynSunPM DefFileGenerator & Documentation Parser

<p align="center">
  <img src="https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white" alt="Python 3.11+" />
  <img src="https://img.shields.io/badge/Platform-Windows%2011%20%7C%20Linux%20%7C%20macOS-0078D4?style=for-the-badge&logo=windows&logoColor=white" alt="Platforms" />
  <img src="https://img.shields.io/badge/Version-0.5.0-blue?style=for-the-badge" alt="Version 0.5.0" />
  <img src="https://img.shields.io/badge/Code%20Style-Ruff-black?style=for-the-badge" alt="Ruff" />
  <img src="https://img.shields.io/badge/License-MIT-green?style=for-the-badge" alt="MIT License" />
</p>

---

> **Universal and intelligent Modbus register table converter.**  
> Extracts Modbus register maps from manufacturer documentation (**PDF, Excel XLSX/XLSM, CSV, XML, JSON**) and generates WebdynSunPM definition CSVs with offline validation.

---

## 📑 Table of Contents

- [🎯 What is DefFileGenerator?](#-what-is-deffilegenerator)
- [🌟 What's New in v0.5.0](#-whats-new-in-v050)
- [🚀 A-to-Z Installation Guide (Absolute Beginner Friendly)](#-a-to-z-installation-guide-absolute-beginner-friendly)
  - [Method 1 — Ready-to-use Standalone Executable (Recommended for Windows)](#method-1--ready-to-use-standalone-executable-recommended-for-windows)
  - [Method 2 — Express Start via `launch_gui.bat` Script](#method-2--express-start-via-launch_guibat-script)
  - [Method 3 — Complete Step-by-Step Python Installation (The Ultimate Walkthrough)](#method-3--complete-step-by-step-python-installation-the-ultimate-walkthrough)
  - [Method 4 — For macOS and Linux Users](#method-4--for-macos-and-linux-users)
- [⚡ Quick Start in 3 Minutes (First Conversion Walkthrough)](#-quick-start-in-3-minutes-first-conversion-walkthrough)
  - [Case A: Using the Windows Desktop GUI](#case-a-using-the-windows-desktop-gui)
  - [Case B: Using the Command Line Interface (CLI)](#case-b-using-the-command-line-interface-cli)
  - [Case C: Using the Local Web Browser Interface](#case-c-using-the-local-web-browser-interface)
- [🖥️ 4 Ways to Use the Software](#️-4-ways-to-use-the-software)
  - [1. Native Windows 11 Desktop GUI](#1-native-windows-11-desktop-gui)
  - [2. High-Performance CLI (`deffilegen`)](#2-high-performance-cli-deffilegen)
  - [3. Industrial Web Studio & REST API (FastAPI Browser App)](#3-industrial-web-studio--rest-api-fastapi-browser-app)
  - [4. Python Programmatic API](#4-python-programmatic-api)
- [🧠 Semantic Knowledge Miner & SunPM Tagging Engine](#-semantic-knowledge-miner--sunpm-tagging-engine)
- [☀️ SunSpec Alliance Conditional Generation Engine](#-sunspec-alliance-conditional-generation-engine)
- [📊 Technical Audit & Quality Reporting Engine](#-technical-audit--quality-reporting-engine)
- [🔋 Industrial Equipment Suites (Mars Renewable, FoxESS & Dyness BESS)](#-industrial-equipment-suites-mars-renewable-foxess--dyness-bess)
- [🏛️ Apollo-Standard Engineering Architecture & Ledgers](#️-apollo-standard-engineering-architecture--ledgers)
- [📊 System Architecture & Pipeline](#-system-architecture--pipeline)
- [📑 Supported Input Formats & Modbus Semantics](#-supported-input-formats--modbus-semantics)
- [🚨 Beginner SOS & Troubleshooting FAQ](#-beginner-sos--troubleshooting-faq)
- [🛡️ Security & Data Integrity Model](#️-security--data-integrity-model)
- [🧪 Quality Gates & Automated Tests](#-quality-gates--automated-tests)
- [📚 Full Documentation Index](#-full-documentation-index)
- [📂 Repository Structure](#-repository-structure)
- [📄 License](#-license)

---

## 🎯 What is DefFileGenerator?

To connect an industrial photovoltaic inverter (Huawei, SMA, SolarEdge, Sungrow, Fronius, ABB, etc.), energy meter, or weather station to a **WebdynSunPM** data logger, you must provide a strict semicolon-delimited CSV definition file containing every Modbus register address, data type, physical unit, and scaling factor.

Manually creating this file usually requires hours of tedious, error-prone manual work: copy-pasting tables from PDF user manuals or Excel spreadsheets, converting hexadecimal addresses to decimal numbers, calculating scale factors, and checking for overlapping memory registers.

**DefFileGenerator automates the conversion workflow.**
1. **Reads your source document** (PDF datasheet, Excel workbook, CSV table, or XML register map).
2. **Automatically locates register tables** and understands vendor-specific column names in English, French, and German.
3. **Normalizes data types and addresses** (hex/decimal conversions, standard types like `U16`, `I32`, `F32`, individual bitfield slices).
4. **Applies Semantic SunPM Canonical Tags** via a 1,280,000+ register training dataset (`P_AC`, `Q_AC`, `E_TOT`, `E_DAY`, `U_AC_1`, etc.).
5. **Performs strict validation** (unique variable tags, valid Modbus address spaces, interval collision and overlap checks).
6. **Generates a WebdynSunPM CSV file** for review before import. Import and equipment checks have their own acceptance criteria.

<p align="center">
  <img src="docs/images/webdynsunpm_pv_plant_architecture.png" alt="WebdynSunPM PV and BESS Monitoring Architecture" width="90%" />
</p>

---

## 🌟 What's New in v0.5.0

The **v0.5.0** release delivers full runtime optimization, zero-warning CLI execution, hardened PyInstaller packaging, resolved dependency vulnerabilities, and industrial equipment suites:

- ⚡ **Core Performance, Zero-Warning Startup & Web Studio Caching**:
  - Removed the eager `batch_parser` <-> `main` circular import (`python -W error::RuntimeWarning -m DefFileGenerator.main --version` exits cleanly with zero warnings).
  - Replaced unpruned `.rglob(...)` traversals with `iter_definition_csvs` / `find_definition_file` across core engines, scripts, tests, and `web/app.py`, accelerating `scripts/validate_production.py` across the production catalog (**1,244 production CSV/INI pairs across 137 manufacturers**) with zero log spam.
  - Added thread-safe, mtime-validated in-memory catalog caching in `web/app.py` (`~6–8.5x` faster warm `/api/library` responses).
- 📦 **Hardened PyInstaller Bundling, Dependency Security & Test Coverage**:
  - Updated `DefFileGenerator.spec` to include all **54** runtime modules, `web`/`web.app`, `web/static`, `lxml`, and `pydantic` with automated AST regression tests (`test_build_exe.py`).
  - Upgraded `pillow==13.0.0`, `certifi==2026.11.20`, and `setuptools==84.2.1` on Python `>=3.11` (`3.11–3.13` CI matrix) with zero open Dependabot alerts.
  - Test suite expanded to **5,100+ collected automated tests** (verify exact live count via `pytest --collect-only -q`).
- 🧠 **SMA STP-X Semantic Retraining & French Telemetry Harmonization (FIND-029)**:
  - Unicode `NFKD` accent normalization in semantic vocabulary matching (`réseau` -> `reseau`, `température` -> `temperature`, `réactive` -> `reactive`).
  - Native French Modbus register inference for phase-to-phase voltages (`l1 et l2`, `l2 contre l3` -> `U_AC_L1L2`, `U_AC_L2L3`), grid current (`courant du reseau` -> `I_AC`), per-phase active power (`Puissance L1/L2/L3` -> `P_AC_1/2/3`), internal cabinet temperature (`interieure`/`intérieure` -> `TEMP_INT`), and DC intermediate bus voltage (`circuit intermediaire` -> `U_DC`).
  - Production definitions synchronized with 37 canonical, unique SunPM tags and strict UTF-8 without BOM.
- 🏭 **Five-Pillar Production Registry Audit Suite & Range Consolidation (`scripts/validate_production.py`, `DefFileGenerator/versioning.py`)**:
  - Standardized `<Manufacturer>/<Range>/{WebdynSunPM,WebdynSun,sources,VERSIONS.json}` layout. Audit files check headers, one-based indices, address bounds, canonical tags, and UTF-8 encoding without a BOM.
  - Dynamic SemVer versioning (`VERSIONS.json`), automated `sources/README.md` with technical `NOTES.md` injection, and standardized catalog `README.md` indexes across all roots (`production/`, `Definitions/`, `generated_definitions/`, `tagged_definitions/`).
- 🏛️ **Engineering audit**. Recorded commands, results, findings and open gates appear in the [workspace audit](docs/audit/WORKSPACE_AUDIT_2026-12-03.md).
- 🔋 **Dyness DH-Series Commercial & Industrial BESS Generator**:
  - Full end-to-end parsing of Dyness DH-Series Modbus protocol (V1.0 - V2.2) and automated WebdynSunPM CSV definition generation.
  - Dedicated models: `DH200Y` (Liquid-Cooled 232 kWh, 260 cells, 80 temperature probes), `DH200F` (Air-Cooled 215 kWh, 240 cells, 60 temps), `DH100F` (Air-Cooled 100 kWh, 240 cells, 60 temps), and `DH_Series_Generic` (Universal superset).
  - Integrated subsystem mapping for PCS Modules (Positions #4 and #5), DCDC modules, Liquid cooling loop, AC HVAC units, Fire protection, and ambient sensors.
  - Physical offsets calibrated (-40.0 °C for cell/module temperatures, -3200.0 A for pack current).
- ⚡ **FoxESS P3 & H3 Pro Commercial Inverter Suite**:
  - 30 production-grade definition files generated in `FoxESS_P3_H3_Pro_Definitions/` covering P3 Pro, H3 Pro, Common Inverter, Meter, Battery, and All-in-One (1,233 registers).
- 🛡️ **Defense-in-Depth CSV Formula Injection (DDE) Neutralization**:
  - Systematic application of `Generator.sanitize_csv_field()` across all definition generator outputs (`dyness_generator.py`, `mars_generator.py`, `def_gen.py`), quoting formulas starting with `=`, `+`, `-`, `@`, `|`, `%` without corrupting legitimate signed numbers (`-40.0`, `+25.0`).
- 📦 **Package Modularity & Public Python API**:
  - Integrated `DefFileGenerator/dyness_generator.py` into core package with official exports in `DefFileGenerator/__init__.py`.
  - Metadata auto-inference in `DefFileGenerator/main.py` recognizing `Dyness`, `Mars`, and `FoxESS` with automatic classification to `Battery`.
- 🛠️ **Zero-Friction VS Code Environment Auto-Discovery**:
  - Automatic `.venv` site-packages resolution in generators preventing `ModuleNotFoundError` when debugging or running via system Python.

---

## 🚀 A-to-Z Installation Guide (Absolute Beginner Friendly)

Choose **the method that best matches your setup and comfort level**:

```text
┌────────────────────────────────────────────────────────────────────────┐
│                        WHICH METHOD SHOULD YOU PICK?                   │
├────────────────────────────────────────────────────────────────────────┤
│ • You want zero hassle on Windows without installing anything extra:   │
│   👉 Choose METHOD 1 (Standalone pre-compiled .exe — no Python needed) │
│                                                                        │
│ • You downloaded the project repository source folder on Windows:      │
│   👉 Choose METHOD 2 (Double-click launch_gui.bat)                     │
│                                                                        │
│ • You want to install and run the tool properly via Python / uv:       │
│   👉 Follow METHOD 3 (The complete step-by-step beginner guide)        │
│                                                                        │
│ • You are using macOS or Linux:                                        │
│   👉 Follow METHOD 4                                                   │
└────────────────────────────────────────────────────────────────────────┘
```

---

### Method 1 — Ready-to-use Standalone Executable (Recommended for Windows)

This method requires **no Python installation, no terminal commands, and zero technical background**. The application is pre-compiled as a standalone 64-bit Windows executable.

#### Step 1: Download the software
1. Navigate to the official [GitHub Releases Page](https://github.com/Cylae/DefFileGenerator/releases).
2. Locate the latest release (tagged at the top of the page).
3. Under the **Assets** section, click on the download link for:  
   `DefFileGenerator-vX.X.X-windows-x64.zip` (approximately 50 MB).
4. Save the file to your computer (e.g. in your `Downloads` folder).

#### Step 2: Extract the ZIP archive

> [!CAUTION]
> **CRITICAL BEGINNER TRAP #1:**  
> Do **NOT** double-click the executable directly from inside the `.zip` archive! Windows will open it in a temporary read-only state where auxiliary libraries cannot load, causing an immediate crash. You **MUST** extract the folder first.

1. Go to your `Downloads` folder.
2. **Right-click** on `DefFileGenerator-vX.X.X-windows-x64.zip`.
3. Select **Extract All...** (or your preferred unzip utility like 7-Zip).
4. Ensure the checkbox *"Show extracted files when complete"* is checked, then click **Extract**.
5. A new, regular uncompressed folder will open.

#### Step 3: Launch the Desktop Application
Inside the extracted folder, find:
- **`DefFileGenerator-GUI.exe`** (with the application icon).
- Double-click it to start the visual desktop interface.

#### Step 4: If Windows SmartScreen displays an alert

> [!NOTE]
> Windows Defender SmartScreen frequently shows a blue alert screen on newly downloaded open-source tools:  
> *« Windows protected your PC - Microsoft Defender SmartScreen prevented an unrecognized app from starting. »*  
> **This is completely normal** for independent open-source software that is not signed with an expensive corporate certificate.

To proceed:
1. Click the underlined text link: **"More info"** (located under the warning message).
2. A button labeled **"Run anyway"** will appear in the bottom right corner: click it.
3. The application will launch smoothly!

> [!TIP]
> If you prefer command-line usage, the exact same folder also provides **`deffilegen.exe`**. Simply open PowerShell or Command Prompt in that folder and run:  
> `.\deffilegen.exe --help`

---

### Method 2 — Express Start via `launch_gui.bat` Script

If you downloaded or cloned the project repository on a Windows computer with Python installed:

1. Open the repository root folder in Windows File Explorer.
2. Double-click the file named **`launch_gui.bat`**.
3. The script automatically checks for an active `.venv` or system Python and launches the native Windows 11 GUI without leaving an empty command prompt window open.

---

### Method 3 — Complete Step-by-Step Python Installation (The Ultimate Walkthrough)

Want to install the modifiable Python package, run the CLI, or use the local web server? Follow these clear steps.

#### Step 0: Check if Python is already installed on your PC
1. Press the **Windows Key + R** shortcut on your keyboard.
2. A small *Run* window will open in the bottom-left corner: type `cmd` and press **Enter**.
3. In the black console window, type:
   ```cmd
   python --version
   ```
4. Check the output:
   - If you see `Python 3.11.x`, `Python 3.12.x`, `Python 3.13.x`, or `Python 3.14.x`: **Great! Skip directly to Step 2.**
   - If Windows opens the Microsoft Store or prints *"'python' is not recognized"*: **Proceed to Step 1 below.**

#### Step 1: Install Python (Watch out for the #1 beginner trap!)
1. Visit the official Python download page: [python.org/downloads](https://www.python.org/downloads/).
2. Click the yellow button **Download Python** (version $\ge$ 3.11).
3. Run the downloaded installer `.exe` file.
4. ⚠️ **ATTENTION — THE MOST CRITICAL STEP:**  
   At the very bottom of the first installer screen, **you MUST check the box:**  
   ☑️ **Add python.exe to PATH**
5. Click **Install Now**.
6. When the installation finishes, click **Close**.
7. Close your command prompt and open a new one: typing `python --version` should now show your installed version!

#### Step 2: Download the project source code
Choose either option:

- **Option A (Without Git — Easiest for beginners):**
  1. Visit the repository page: [github.com/Cylae/DefFileGenerator](https://github.com/Cylae/DefFileGenerator).
  2. Click the green **`<> Code`** button near the top right.
  3. Click **`Download ZIP`**.
  4. Right-click the downloaded ZIP file > **Extract All...** to an easy-to-find location (e.g. `C:\DefFileGenerator`).

- **Option B (Using Git):**
  Open your terminal and run:
  ```powershell
  git clone https://github.com/Cylae/DefFileGenerator.git
  cd DefFileGenerator
  ```

#### Step 3: Magic trick to open terminal directly in the project folder

> [!TIP]
> **Windows Magic Shortcut to never type long directory paths:**  
> 1. Open your extracted `DefFileGenerator` folder in Windows File Explorer.  
> 2. Click on the **address bar** at the very top (where the folder path is displayed).  
> 3. Delete the text, type `powershell` (or `cmd`), and hit **Enter**.  
> 4. PowerShell will open immediately, pre-positioned in your project directory!

#### Step 4: Create and activate an isolated virtual environment

An isolated virtual environment ensures that project libraries do not conflict with anything else on your computer.

In your PowerShell window, run:

```powershell
# 1. Create the virtual environment in a folder named .venv
python -m venv .venv

# 2. Activate the virtual environment
.\.venv\Scripts\Activate.ps1
```

> [!WARNING]
> **CRITICAL BEGINNER TRAP #2 (PowerShell Execution Policy):**  
> If PowerShell prints red text stating:  
> *« File ...\Activate.ps1 cannot be loaded because running scripts is disabled on this system... »*  
> Do not worry; this is a default Windows policy. Fix it instantly by running:
> ```powershell
> Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass
> ```
> Then re-run the activation command:
> ```powershell
> .\.venv\Scripts\Activate.ps1
> ```
> You will now see `(.venv)` displayed at the start of your command prompt. Your environment is active!

#### Step 5: Install DefFileGenerator and its dependencies

Execute the following commands:

```powershell
# Upgrade pip to the latest release
python -m pip install --upgrade pip

# Install DefFileGenerator with both CLI and Windows Desktop GUI
python -m pip install -e .

# (Optional) If you also want the browser-based Web interface:
python -m pip install -e ".[web]"
```

*Or using modern `uv` (recommended for ultra-fast setup):*
```powershell
uv venv .venv
uv pip install -e ".[dev,web]"

# Optional: initialize docs/audit/ durable ledgers if missing
.\scripts\bootstrap.ps1
```

#### Step 6: Verify the installation!

Run:
```powershell
deffilegen --version
```
The terminal will respond:
```text
deffilegen 0.5.0
```

You are all set! 🎉

---

### Method 4 — For macOS and Linux Users

On macOS or Linux distributions (Ubuntu, Debian, Fedora, Arch):

```bash
# 1. Clone the repository
git clone https://github.com/Cylae/DefFileGenerator.git
cd DefFileGenerator

# 2. Set up venv and install package
python3 -m venv .venv
source .venv/bin/activate
pip install --upgrade pip
pip install -e ".[web]"

# Optional: initialize docs/audit/ durable ledgers if missing
./scripts/bootstrap.sh

# 3. Verify installation
deffilegen --version
```

*(Note: The desktop GUI is optimized for Windows 11. On Linux and macOS, the CLI and the local Web browser interface are recommended).*

---

## ⚡ Quick Start in 3 Minutes (First Conversion Walkthrough)

Validate your installation immediately using the sample files provided in the repository!

### Case A: Using the Windows Desktop GUI

1. Launch the application by double-clicking **`DefFileGenerator-GUI.exe`** or **`launch_gui.bat`** (or execute `deffilegen-gui` in your activated terminal).
2. The modern Windows 11 application window opens.
3. Click **Browse** on the *Source Document* row and select the included sample file:  
   `sample_inverter_registers.xlsx`. You can also create a CSV template with `deffilegen generate --template -o template.csv`.
4. Notice that **Manufacturer** and **Model** fields auto-fill if detected from the filename.
5. Set your destination CSV file path (or keep the suggested default).
6. Click the green **Generate Definition File** button.
7. When conversion completes, inspect the logs and the preview of the generated registers.
8. Click the **Validator** tab to run instant verification on your generated file.

---

### Case B: Using the Command Line Interface (CLI)

Open your terminal in the project directory and run your first conversion:

```powershell
# Direct conversion of the bundled sample Excel register map
deffilegen run sample_inverter_registers.xlsx --manufacturer "MyBrand" --model "Inverter-5000" -o my_inverter.csv

# Immediate audit of the generated CSV file
deffilegen validate my_inverter.csv

# Generate a technical Markdown report
deffilegen report my_inverter.csv -o my_inverter_report.md
```

The CLI outputs a clear validation audit report:
```text
INFO: Validation successful: my_inverter.csv
```

---

### Case C: Using the Local Web Browser Interface

If you installed the `[web]` optional dependencies, start the local server:

```powershell
deffilegen web --open
# Or launch without opening a browser:
uvicorn web.app:app --host 127.0.0.1 --port 8000
```

1. Open your web browser (Chrome, Edge, Firefox, Safari).
2. Navigate to: [http://127.0.0.1:8000](http://127.0.0.1:8000).
3. Drag and drop your manufacturer document into the upload zone, configure equipment metadata, and click **Convert**.
4. Download your validated WebdynSunPM CSV file instantly!
5. To stop the web server, press **Ctrl + C** in the terminal.

---

## 🖥️ 4 Ways to Use the Software

| Interface | Best For | Key Strengths | How to Launch |
|---|---|---|---|
| **Windows Desktop GUI** | Everyone / Beginners | Visual interface, live table preview, dark/light mode, equipment templates | `DefFileGenerator-GUI.exe` or `launch_gui.bat` |
| **Command Line (CLI)** | Engineers & Automation | Fully scriptable, fast, selective PDF pages and Excel worksheet targeting | `deffilegen run ...` |
| **Local Web Interface** | Cross-platform / Browsers | Drag-and-drop web UI, responsive preview, OpenAPI `/docs` endpoints | `deffilegen web --open` or `uvicorn web.app:app` |
| **Python Programmatic API** | Integrators & Developers | Clean functional Python API for data ingestion pipelines | `from generate_webdyn_def import generate_webdyn_definition` |

---

### 1. Native Windows 11 Desktop GUI

Built using **CustomTkinter** to provide a seamless, modern desktop experience:
- 🎨 **Adaptive Light / Dark Themes** matching Windows 11 system preferences.
- ⚡ **Background Worker Threads**: document conversion runs outside the main UI thread.
- 📋 **Pre-configured Equipment Templates**: One-click presets for Solar PV Inverters, Energy Meters, Pyranometers / Irradiance Sensors, Battery Storage Systems (BESS), Weather Stations, and Trackers.
- 🔍 **Interactive Register Preview**: Live filterable data table with quick actions (*Open CSV*, *Open Folder*, *Copy Data*).
- 🛡️ **Embedded Validator**: Immediate diagnostic feedback with color-coded severity badges (green = valid, orange = warning, red = blocker).

```powershell
# Commands to launch the GUI:
deffilegen-gui
deffilegen gui
launch_gui.bat
```

---

### 2. High-Performance CLI (`deffilegen`)

The following examples cover the main conversion and audit commands.

```powershell
# 1. Complete end-to-end workflow (Extract + Generate + Validate)
deffilegen run "datasheet.pdf" --manufacturer "Huawei" --model "SUN2000-50KTL" -o huawei.csv

# 2. Resolve a catalog equipment reference and validate a supplied register map
deffilegen discover "Sungrow SG110CX" --document register-map.csv --no-ocr --sunspec off -o demo-definition.csv --report demo-evidence.md

# 3. Batch process an entire directory (supports recursive discovery and parallel multi-worker jobs)
deffilegen batch datasheets_folder/ -o generated_defs/ --recursive --jobs 4 --tag --report batch_report.md

# 4. Extract registers to an intermediate raw CSV
deffilegen extract "register_map.xlsx" --sheet "Holding Registers" -o raw_registers.csv

# 5. Generate a Webdyn definition from intermediate CSV data
deffilegen generate raw_registers.csv --manufacturer "SMA" --model "STP-5000" -o sma_def.csv

# 6. Validate an existing definition CSV for Webdyn syntax compliance
deffilegen validate sma_def.csv

# 7. Enrich or normalize official Webdyn SunPM semantic tags
deffilegen tag sma_def.csv --category Inverter

# 8. Deep semantic audit (Modbus address overlaps, tag conformity, unit coherence)
deffilegen audit Definitions/ --strict-overlap

# 9. Auto-repair definitions (normalize legacy tags, fill known tags, deduplicate)
deffilegen audit defective_def.csv --fix -o sanitized_def.csv

# 10. Generate comprehensive technical Markdown / JSON reports
deffilegen report Definitions/ -o AUDIT_REPORT.md --json metrics.json

# 11. Train semantic knowledge base from definition datasets (CSV, Excel workbooks, INI profiles, XML tables)
deffilegen train --dir Definitions/ --include-all --summary --export-json learned_knowledge.json
```

The [synthetic register map in the quick start](QUICKSTART.md#example-7-check-a-register-map-with-discovery) supplies `register-map.csv`. Discovery can retrieve a source listed in its built-in catalog or process a supplied document locally. Export requires `VALIDATED_OFFLINE` and supports WebdynSunPM. Unknown equipment, unresolved critical fields, and rejected profiles produce diagnostics without a definition. Scanned PDFs require external OCR. The [Classic conversion script](scripts/generate_classic_definitions.py) offers a separate workflow. See the [discovery specification](docs/audit/autonomous-modbus-discovery.md).

Batch scans match extensions case-insensitively and include JSON. A failure in any input yields exit code `1` and leaves successful outputs available.

#### Helpful CLI Flags:
- `-r` or `--recursive` : Recursively scan directories for nested register map files in batch mode.
- `-j` or `--jobs N` : Number of parallel worker threads for batch processing (default: 1).
- `--include-all` : Mine from all equipment formats (CSV, Excel, INI profiles, XML tables).
- `--pages 12,14-18` : Target specific register table pages in a large manual.
- `--sheet "Registers"` : Target a specific worksheet inside an Excel workbook.
- `--mapping custom.json` : Supply explicit column mapping overrides.
- `--address-offset -1` : Adjust 0-based vs 1-based numbering conventions.
- `--force` : Overwrite existing output files without prompting.
- `-v` or `--verbose` : Print granular parsing heuristics and diagnostic traces.

---

### 3. Industrial Web Studio & REST API (FastAPI Browser App)

The built-in Web Studio provides conversion, discovery, tagging, audit, library, and additional engineering tools.

1. **Convert Datasheet**: Drag-and-drop ingestion of PDF, XLSX, XLSM, CSV, or XML documents, interactive configuration (manufacturer, model, protocol, category), and real-time tabular preview with one-click CSV export.
2. **SunPM Tagger**: Upload an existing or newly generated definition to automatically enrich and align register tags with canonical Webdyn SunPM semantics (`P_AC`, `Q_AC`, `E_TOT`, etc.) with phase inference and category override.
3. **Validator & Auditor**: In-depth rule validation checking syntax, 11-column integrity, Modbus interval address collisions/overlaps, and providing a 1-click automatic remediation download.
4. **Equipment Library**. Search production or reference definitions. Inspection and download use the selected entry's catalog and relative path. The editor keeps unshown rows and operation fields when revalidating edits.
5. **Autonomous Discovery**. Resolve a catalog reference or upload a source for offline semantic and WebdynSunPM profile checks.

```powershell
# Recommended CLI entrypoint (after pip install -e ".[web]"):
deffilegen-web
# Or directly with uvicorn:
uvicorn web.app:app --host 127.0.0.1 --port 8000
```
- **Web Studio Application**: [http://127.0.0.1:8000](http://127.0.0.1:8000)
- **Interactive OpenAPI Documentation**: [http://127.0.0.1:8000/docs](http://127.0.0.1:8000/docs)
- **REST Endpoints**:
  - `POST /api/convert`: Multipart document conversion pipeline.
  - `POST /api/validate`: Structural and syntax validator.
  - `POST /api/tag`: SunPM semantic tag enrichment engine.
  - `POST /api/audit`: Comprehensive audit and automatic remediation engine.
  - `GET /api/library`: Equipment definition catalog metadata provider.
  - `GET /api/library/{filename}` and `GET /api/library/{filename}/inspect` accept the catalog entry's `source` and `relative_path` parameters.
  - `POST /api/discovery/lookup` checks a catalog reference. `POST /api/discovery/upload` accepts a manual register source.

---

### 4. Python Programmatic API

Embed the conversion engine directly into custom Python pipelines:

```python
from generate_webdyn_def import generate_webdyn_definition

success = generate_webdyn_definition(
    input_file="manufacturer_datasheet.pdf",
    output_file="webdyn_definition.csv",
    manufacturer="SolarEdge",
    model="SE10000",
    protocol="Modbus",
    category="Inverter",
    address_offset=0,
    strict_validation=True,
)

if success:
    print("WebdynSunPM definition generated and validated successfully!")
```

---

## 🧠 Semantic Knowledge Miner & SunPM Tagging Engine

The **Semantic Knowledge Miner** (`DefFileGenerator/knowledge_miner.py`) is an autonomous domain intelligence layer trained on **1,280,000+ Modbus registers** across 5,040+ equipment definitions (CSV, Excel, Webdyn INI profile tables, XML tables, and PDF protocol datasheets) representing all 252 energy equipment manufacturers, combined with the official Webdyn SunPM specification (`SunPM_DEfFile_Tags_v1.xlsx`).

### 1. Modern SunPM Canonical Tag Taxonomy

The engine replaces legacy inconsistent tags with official Webdyn SunPM canonical tags:

| Telemetry Domain | Canonical SunPM Tag | Legacy Equivalent(s) | Description |
|---|---|---|---|
| **Active Power** | `P_AC` | `RealPower`, `Pac-Tag`, `ActivePowSumkW` | Total active AC power (W / kW) |
| **Phase Active Power** | `P_AC_1`, `P_AC_2`, `P_AC_3` | `ActivePow1kW`, `Pac_L1` | Per-phase AC active power |
| **Reactive Power** | `Q_AC`, `Q_AC_1`..`3` | `ReactivePower`, `ReactivePowSumkW` | Total and per-phase reactive power (var / kvar) |
| **Total Energy** | `E_TOT` | `EnergyTotal`, `TotalEnergy`, `Eac-Tag` | Cumulative lifetime energy production (Wh / kWh) |
| **Daily Energy** | `E_DAY` | `EnergyDay`, `DailyEnergy`, `EacDay-Tag` | Daily energy yield (Wh / kWh) |
| **Voltages** | `U_AC_1`, `U_AC_2`, `U_AC_3` | `Vac_L1`, `GridVoltage1` | Grid phase-to-neutral / phase-to-phase voltage |
| **Currents** | `I_AC_1`, `I_AC_2`, `I_AC_3` | `Iac_L1`, `GridCurrent1` | Grid phase AC currents |
| **DC Strings** | `U_DC_1`..`N`, `I_DC_1`..`N` | `Vdc_PV1`, `Idc_PV1` | Photovoltaic MPPT string voltages and currents |
| **Frequency & PF** | `FREQ`, `PF` | `GridFrequency`, `CosPhi`, `cosPHI` | AC grid frequency (Hz) and Power Factor |
| **Cabinet Temp** | `TEMP_CAB`, `TEMP_HS` | `InternalTemperature`, `TempHeatsink` | Internal cabinet and heatsink temperatures (°C) |
| **Status & Alarms** | `STATUS`, `ALARM`, `STATE` | `InverterState`, `DeviceStatus` | Operating status and fault alarm bitfields |
| **Remote Commands** | `CMD_ON`, `CMD_OFF`, `CMD_P_AC_SET_PERCENT` | `cmdOn`, `cmdPwrPercent` | Remote Curtailment, Setpoint, and Control |

### 2. Intelligent Semantic Disambiguation & Metrological Ground-Truth

The knowledge miner incorporates multi-signal context disambiguation rules prioritizing **absolute metrological and electrical accuracy over speed**:
- **Phase Detection**: Disambiguates `L1/L2/L3`, `R/S/T`, or `Phase A/B/C` into canonical suffixes `_1`, `_2`, `_3`.
- **Power Factor Disambiguation**: Strictly reserves `PF` for true power factor / displacement power factor ($\cos\phi$, *facteur de décalage*, *verschiebungsfaktor*). Excitation type enums (*type d'excitation du cos phi*, inductive/capacitive state) are guarded to prevent false PF attribution.
- **DC Topology Separation**: Accurately distinguishes DC bus intermediate voltage (`U_DC`, *tension du circuit intermédiaire*) from individual MPPT channels (`U_DC_MPPT_X`, `I_DC_MPPT_X`) and string inputs (`I_DC_STRING_X`, `U_DC_STRING_X`).
- **Absolute vs. Percentage Power**: Distinguishes active power setpoints (`CMD_P_AC_SET_ABS` in kW) from curtailment percentage commands (`CMD_P_AC_SET_PERCENT` in %).
- **Apparent vs. Reactive Power**: Accurately classifies $S$ (VA/kVA) into `S_AC` versus $Q$ (var/kvar) into `Q_AC`.
- **Energy vs. Instantaneous Power Units**: Strict metrological boundary guard ensures cumulative energy (`E_TOT`, `E_DAY`) is never assigned to instantaneous active power variables ($P$ in W / kW) or vice versa.
- **Automated Action Code Attribution**:
  - `4`: Telemetry sensor / read-only measurement (Holding/Input registers).
  - `9`: Status, fault alarm, or warning indicator bitfield (`ALARM_*`, `FAULT_CODE`).
  - `1`: Modbus command / control setpoint (`CMD_*`, Coils, Holding write registers).
  - `0`: Reserved / unmapped memory slot.

---

## ☀️ SunSpec Alliance Conditional Generation Engine

The **SunSpec Alliance Engine** (`DefFileGenerator/sunspec/`) provides intelligent, standards-compliant generation of Webdyn definition files from SunSpec Information Models and PICS (Protocol Implementation Conformance Statement) documents.

### 1. Strict Relevance Gate (`SunSpecRelevanceEvaluator`)
SunSpec definitions are **never hallucinated or forced blindly**. The engine enforces strict gating criteria:
- **Generates ONLY IF**: Actionable Model IDs (`1`, `101–103`, `120–126`, `160`, `201–204`, `701–714`, `802+`), PICS workbooks, or `SunS` markers (`0x53756E53` at base 40000/40001) are verified.
- **Skips Cleanly IF**:
  - The source contains only proprietary Modbus maps (e.g. Huawei 32000..37000, Sungrow 4999..13000).
  - "SunSpec" appears only as commercial marketing text without model specifications.
  - All operational points in detected models are marked unimplemented in PICS.
  - `--sunspec=off` is specified.

### 2. Intelligent Architectural Decoupling
To prevent invalid monoliths, models are automatically partitioned into decoupled, specialized definition files:
- **Architectural Generation Separation**:
  - **Legacy Profile**: Model 1 (Common) + Model 101/102/103 + optional 120–126, 160.
  - **DER 700 Profile**: Model 1 (Common) + Model 701 (IEEE 1547-2018 DER AC) + 702, 704, 714.
  - *Model 103 and Model 701 are never mixed in the same definition file.*
- **Topological Decoupling**: Single-Phase (101/201), Split-Phase (102/202), Three-Phase (103/203/204).
- **Functional Slices**: Core Inverter measurements vs. Storage (Model 124/802) vs. Controls/Curtailment (Model 123/704).
- **Deterministic Naming**: `INV_<Manufacturer>_<Model>_SunSpec_<Profile>_<Topology>.csv` complying with Apollo 5 Pillars.

### 3. Protocol Exactness & Scale Factors (`sunssf`)
- **Address Chaining**: Exact Modbus address chaining: $\text{addr}_{i+1} = \text{addr}_i + 2 + L$.
- **Common Model 1 Length**: Dynamically detects $L = 65$ (standard) vs. $L = 66$ (64-bit alignment pad).
- **Base Addressing**: Auto-detects Base 0 (`40000`) and Base 1 (`40001`).
- **Scale Factors**:
  - When fixed scale factors are guaranteed in PICS/datasheet: applies $10^{\text{SF}}$ (e.g. $\text{A\_SF} = -1 \rightarrow 0.100000$).
  - When dynamic: preserves multiplier `1.000000`, documents `[Dynamic SF: <point>]`, and exposes the scale factor register.
- **Repeating Blocks**: Expands Model 160 (MPPT strings) and Model 714 (DC ports) from PICS data or `--sunspec-ports`.
- **Filtering**: Filters out padding words (`pad`) and unimplemented points; documents sentinel null-values (`0x8000`, `0xFFFF`, `0x80000000`, `0xFFFFFFFF`).

### 4. CLI Controls
```powershell
# Auto-generate SunSpec definitions when technically confirmed (default)
deffilegen run pics.xlsx --manufacturer "ABB" --model "PVS-100" --sunspec=auto

# Force generation using standard SunSpec models
deffilegen run register_map.csv --manufacturer "Generic" --model "Inverter" --sunspec=force --sunspec-ports=4

# Explicitly disable SunSpec generation
deffilegen run manual.pdf --manufacturer "Huawei" --model "SUN2000" --sunspec=off
```

---

## 📊 Technical Audit & Quality Reporting Engine

The **Technical Report Generator** (`DefFileGenerator/report_generator.py`) provides automated reporting and telemetry KPI auditing across equipment definition files:

```powershell
# Generate a Markdown report for a single definition or full directory:
deffilegen report Definitions/ -o docs/RAPPORT_TECHNIQUE.md --json metrics.json
```

### Audited Quality Indicators:
1. **Structural Completeness**: 11-column strict Webdyn conformity, BOM encoding validation.
2. **Modbus Topology**: Function code split (FC01/FC02 Coils vs. FC03/FC04 Registers), memory span, address boundaries.
3. **Semantic Density**: Percentage of registers mapped to standard SunPM canonical tags.
4. **Action Code Distribution**: Read (4) vs. Status/Alarm (9) vs. Command (1) vs. Reserve (0).
5. **Memory Overlap Analysis**: Bisect interval collision check to guarantee zero overlapping register words.

---

## 🔋 Industrial Equipment Suites (Mars Renewable, FoxESS & Dyness BESS)

DefFileGenerator includes specialized industrial generators for utility-scale solar and BESS (Battery Energy Storage Systems):

### 1. Mars Renewable BESS Local Controller V7.0 (`DefFileGenerator/mars_generator.py`)
Generates standardized Webdyn definition architectures for multi-megawatt battery containers:
- **Slave 1 (Local Controller Base)**: Liquid cooling, HVAC, PCS, and fire suppression telemetry.
- **Slave 247 (EMS Energy Management System)**: System overview read telemetry (FC04) and EMS power dispatch writes (FC03).
- **Slave N (Rack & Cell Hierarchy)**: High-granularity monitoring of battery racks and up to 1,000 individual cell voltages/temperatures.
- **All-in-One Generator**: Complete unified definition linking PV, BESS, Inverters, and Substation Meters.
- Full Report: [`docs/RAPPORT_TECHNIQUE_MARS_RENEWABLE.md`](docs/RAPPORT_TECHNIQUE_MARS_RENEWABLE.md).

### 2. FoxESS P3 & H3 Pro Hybrid Storage Inverters (`generate_foxess_definitions.py`)
Generates production-grade definition mappings for three-phase commercial hybrid inverters:
- Full Report: [`docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md`](docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md).

### 3. Dyness DH-Series Commercial & Industrial BESS (`DefFileGenerator/dyness_generator.py` & `generate_dyness_definitions.py`)
Generates verified WebdynSunPM definitions for Dyness Commercial & Industrial BESS platforms:
- **DH200Y (Liquid-Cooled 232 kWh)**: Full telemetry with 260 individual cell voltages (0.001 V) and 80 cell temperature sensors (-40 °C physical offset), PCS Position #4, and liquid cooling chiller loop.
- **DH200F (Air-Cooled 215 kWh)**: High-voltage architecture with 240 cell voltages, 60 cell temperatures, PCS Position #5, DCDC modules, and AC HVAC unit.
- **DH100F (Air-Cooled 100 kWh)**: Compact C&I BESS with 240 cell voltages, 60 cell temperatures, and unified telemetry.
- **DH-Series Universal Generic**: Superset definition covering all modular subsystems and parallel master aggregations.

---

## 🏛️ Apollo-Standard Engineering Architecture & Ledgers

This repository is governed by the **Apollo-Standard Autonomous Constitution** (`AGENTS.md` and `MASTER_CODEX_MISSION.md`). Engineering changes adhere to strict evidence-based invariants:

> [!IMPORTANT]
> **Mandatory Network Storage Policy:**  
> Treat `\\WDN-FILES.WEBDYN.COM` strictly as a read-only equipment library. Never create, modify, overwrite, move, or delete files or folders on the shared network storage; store generated files and working copies locally.

### Durable Engineering Audit Ledgers (`docs/audit/`):
- 📋 **[`docs/audit/PLAN.md`](docs/audit/PLAN.md)**: Master engineering mission plan, phases, and milestone verification.
- 🗺️ **[`docs/audit/REVIEW_MATRIX.md`](docs/audit/REVIEW_MATRIX.md)** documents review scope, domain hazards, and test coverage.
- 🔍 **[`docs/audit/FINDINGS.md`](docs/audit/FINDINGS.md)**: Traceable defect ledger (`FIND-001` through `FIND-043`) with root causes and closure evidence.
- 🛡️ **[`docs/audit/VALIDATION.md`](docs/audit/VALIDATION.md)**: Gate results across linting, strict typing, security, build, and test coverage.
- ⚡ **[`docs/audit/PERFORMANCE.md`](docs/audit/PERFORMANCE.md)**: Benchmarks documenting an 81.3% test collection acceleration (2.50s) and memory profiling.
- 🤝 **[`docs/audit/HANDOFF.md`](docs/audit/HANDOFF.md)**: Operational handoff, reproducible commands, and production maintenance instructions.

### Cross-Platform Audit Ledger Bootstrap Scripts:
- **Windows**: [`scripts/bootstrap.ps1`](scripts/bootstrap.ps1) — initializes the `docs/audit/` durable ledger files if missing.
- **Linux/macOS**: [`scripts/bootstrap.sh`](scripts/bootstrap.sh) — initializes the `docs/audit/` durable ledger files if missing.

---

## 📊 System Architecture & Pipeline

<p align="center">
  <img src="docs/images/webdynsunpm_deffilegenerator_pipeline.png" alt="DefFileGenerator to WebdynSunPM Pipeline" width="90%" />
</p>

```text
┌────────────────────────────────────────────────────────┐
│  Source Input: PDF, Excel (.xlsx), CSV, XML            │
└───────────────────────────┬────────────────────────────┘
                            │ Safe memory buffer ingestion
                            ▼
┌────────────────────────────────────────────────────────┐
│  1. MULTI-FORMAT EXTRACTOR (extractor.py)              │
│  - Engine parsers (pdfplumber, openpyxl, defusedxml)   │
│  - Multi-row banner header merging                     │
│  - 4-tier heuristic column mapping                     │
└───────────────────────────┬────────────────────────────┘
                            │ Streaming intermediate register dicts
                            ▼
┌────────────────────────────────────────────────────────┐
│  2. SEMANTIC KNOWLEDGE MINER (knowledge_miner.py)      │
│  - 1,280,000+ registers training dataset               │
│  - Canonical SunPM tag attribution (P_AC, E_TOT...)    │
│  - Action code inference (4=Telemetry, 9=Alarm...)     │
│  - Phase & scaling factor disambiguation               │
└───────────────────────────┬────────────────────────────┘
                            │
                            ▼
┌────────────────────────────────────────────────────────┐
│  3. NORMALIZATION ENGINE (def_gen.py)                  │
│  - Address resolution (Hex 0x..., Decimal, Ranges)     │
│  - Data type standardization (U16, I32, F32, BITS...)  │
│  - Polynomial scaling computation (CoefA, CoefB)       │
│  - Unique variable tag generation                      │
└───────────────────────────┬────────────────────────────┘
                            │
                            ▼
┌────────────────────────────────────────────────────────┐
│  4. STRICT VALIDATION LAYER (def_gen.py)               │
│  - Address boundary checks (0..65535)                  │
│  - Bisect interval lookup and overlap detection       │
│  - BITS compound validation (startbit 0..15, len 1..16)│
│  - CSV formula injection escaping                      │
└───────────────────────────┬────────────────────────────┘
                            │ Atomic write (fsync + replace)
                            ▼
┌────────────────────────────────────────────────────────┐
│  Output: WebdynSunPM Definition CSV                    │
│  (UTF-8 without BOM, CRLF, semicolon-delimited, 11 col)│
└────────────────────────────────────────────────────────┘
```

---

## 📑 Supported Input Formats & Modbus Semantics

### 1. Accepted Input Formats
- **PDF** : Text-based tabular pages parsed via `pdfplumber`. *(Scanned image-only PDFs require external OCR).*
- **Excel** : Modern `.xlsx`, `.xlsm`, `.xltx`, `.xltm` files handled via `openpyxl`. *(Legacy 1997 `.xls` files must be saved as `.xlsx`).*
- **CSV** : Automatic delimiter detection (comma, semicolon, tab) and multi-encoding recognition (UTF-8, UTF-8-SIG, CP1252, Latin-1).
- **XML** : Hardened XML parsing with `defusedxml` to block XXE attacks.
- **JSON** : Modbus register schemas and device specifications (sectioned with `holding_registers`, `input_registers`, `coils`, `discrete_inputs`, or flat register lists).

### 2. Recognized Column Headers
The extractor recognizes headers in English, French, and German:

| Target Field | Purpose | Sample Vendor Headers Recognized |
|---|---|---|
| **Address** | Register start address | `address`, `addr`, `register`, `reg`, `registre`, `adresse`, `offset`, `index` |
| **Name** | Human description | `name`, `description`, `parameter`, `variable`, `signal`, `grandeur`, `nom` |
| **Type** | Modbus data type | `type`, `data type`, `datatype`, `format`, `taille`, `longueur` |
| **Unit** | Engineering unit | `unit`, `units`, `unite`, `unité`, `symbole` |
| **Factor** | Multiplier / Scale | `scale`, `factor`, `multiplier`, `ratio`, `gain`, `pas`, `coeff`, `multiplicateur` |
| **Offset** | Addition bias | `offset`, `bias`, `decalage`, `b` |
| **Action** | Access permission | `action`, `access`, `read/write`, `r/w`, `droits` |

### 3. Normalized Data Types

| Canonical Code | Common Vendor Names Recognized | Modbus Format |
|---|---|---|
| **U16** | `uint16`, `unsigned short`, `hex16`, `word`, `int16u` | 1 Modbus word (16-bit unsigned) |
| **I16** | `int16`, `short`, `signed short`, `int16s` | 1 Modbus word (16-bit signed) |
| **U32** | `uint32`, `unsigned long`, `dword`, `int32u`, `datetime` | 2 Modbus words (32-bit unsigned) |
| **I32** | `int32`, `long`, `signed long`, `int32s` | 2 Modbus words (32-bit signed) |
| **F32** | `float`, `float32`, `single`, `32-bit IEEE 754` | 2 Modbus words (single-precision float) |
| **U64 / I64** | `uint64`, `int64`, `qword` | 4 Modbus words (64-bit integer) |
| **F64** | `double`, `float64`, `64-bit IEEE 754` | 4 Modbus words (double-precision float) |
| **BITS** | `bit16`, `bitmap`, `bitfield`, e.g. `30001_0_1` | Bitfield slice within a 16-bit register |
| **STRING** | `string 20`, `str*30`, e.g. `30030_20` | ASCII character string |
| **RAW** | `raw`, e.g. `30040_10` (even byte length) | Uninterpreted raw bytes sequence |

---

## 🚨 Beginner SOS & Troubleshooting FAQ

Encountering an issue? Find your immediate solution here:

| Error Message or Symptom | Probable Cause | Immediate Fix |
|---|---|---|
| **`python` is not recognized...** | Python was not added to your system PATH variable during installation. | Try typing `py` instead of `python`. If that fails, reinstall Python and make sure to check **Add python.exe to PATH**. |
| **Running scripts is disabled on this system...** | Default Windows PowerShell execution security policy. | Run this command in PowerShell: `Set-ExecutionPolicy -Scope Process -ExecutionPolicy Bypass` then re-run activation. |
| **Application closes immediately when opening `.exe`** | The executable was double-clicked from inside the `.zip` without extraction. | Right-click the ZIP archive > **Extract All...**, and launch the `.exe` from the unzipped folder. |
| **Blue screen: "Windows protected your PC"** | Standard Windows Defender SmartScreen notice for new open-source software. | Click **More info**, then click **Run anyway**. |
| **No registers extracted (0 registers found)** | The PDF contains scanned pictures of tables rather than selectable text. | Run the PDF through an OCR tool (e.g. Adobe Acrobat or an online OCR tool) to make text selectable, then retry. |
| **All register addresses are shifted by +1 or -1** | The manufacturer used 0-based indexing instead of 1-based indexing (or vice versa). | Add `--address-offset 1` or `--address-offset -1` to your command to re-align all addresses in bulk. |
| **Address overlap validation error** | Multiple variables occupy the same Modbus memory words. | Check the manual and choose the intended variables. `deffilegen validate FILE --lenient` permits overlap diagnostics; normal generation remains strict. |
| **Web browser does not open automatically** | Launched via plain `uvicorn` or without `--open`. | Pass `--open` (`deffilegen web --open`) or navigate manually to `http://127.0.0.1:8000`. |
| **`File already exists`** | The output CSV filename is already taken on your disk. | Pick a different destination name or pass the `--force` flag to permit overwriting. |

---

## 🛡️ Security & Data Integrity Model

DefFileGenerator treats all external documentation files as **untrusted input**:

- **CSV Formula Injection Mitigation (DDE Defense)**: Any cell beginning with active formula triggers (`=`, `+`, `-`, `@`, `|`, `%`, or fullwidth Unicode variants) is prefixed with an apostrophe `'` to prevent arbitrary spreadsheet code execution.
- **XML Entity & XXE Defense**: XML extraction relies exclusively on `defusedxml.ElementTree`. External DTDs, external entity expansions, and "Billion Laughs" denial-of-service payloads are strictly rejected.
- **Atomic File Writes**: Output files are staged into hidden sibling temporary files, flushed with `os.fsync`, and replaced with `os.replace`. Handled failures preserve the previous destination and remove staging files.
- **Upload Bounding**: Web uploads are streamed in 1 MiB chunks, capped at 10 MiB, and restricted to 65,536 registers. Excel ZIP expansion and worksheet dimensions are bounded before expensive processing.
- **Destination Protection**: Conversion validates a staged definition before replacing an existing destination. Source documents are protected even when the output path is a symbolic-link or hard-link alias.

See [`docs/security.md`](docs/security.md) for the complete security specification.

---

## 🧪 Quality Gates & Automated Tests

The codebase is protected by automated unit, integration, frontend contract, and 5-Pillar production audits under strict Apollo standards:

```powershell
# 1. One-command verification runner (quick gate or full gate with coverage & wheel check):
.\.venv\Scripts\python.exe .agent/skills/verification-and-e2e/scripts/verify_all.py --quick
.\.venv\Scripts\python.exe .agent/skills/verification-and-e2e/scripts/verify_all.py --full

# Run the test suite with branch coverage
uv run pytest --cov=DefFileGenerator --cov=web

# 2. Run the entire test suite with branch coverage:
.\.venv\Scripts\python.exe -m pytest -p no:cacheprovider --cov=DefFileGenerator --cov=web

# 3. Check code style and formatting:
.\.venv\Scripts\ruff.exe check --no-cache .
.\.venv\Scripts\ruff.exe format --check --no-cache .

# Static type checking with the repository's mypy configuration
uv run mypy DefFileGenerator web

# 4. Static type verification (Mypy):
.\.venv\Scripts\mypy.exe --no-incremental --cache-dir "$env:TEMP\mypy_cache" DefFileGenerator web

# 5. Security vulnerability scan:
.\.venv\Scripts\bandit.exe -r DefFileGenerator web -ll

# 6. Production 5-Pillar audit & Web Frontend JS contracts:
.\.venv\Scripts\python.exe scripts/validate_production.py
node DefFileGenerator/tests/interface_frontend_contracts.js web/static/app.js

# 7. Build distribution package:
.\.venv\Scripts\python.exe -m pip wheel . --no-deps --wheel-dir dist
```

---

## 📚 Full Documentation Index

| Guide | Description |
|---|---|
| 📖 **[`QUICKSTART.md`](QUICKSTART.md)** | Practical walkthrough with real-world manufacturer file conversions (GoodWe, SMA, ABB). |
| 📋 **[`docs/input-format.md`](docs/input-format.md)** | Technical reference for input columns, BITS compound rules, and data types. |
| 🏛️ **[`docs/ARCHITECTURE.md`](docs/ARCHITECTURE.md)** | Global system architecture, 5 functional domains taxonomy, data-flow diagrams, and governance rules. |
| 🔌 **[`docs/WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md`](docs/WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md)** | Complete WebdynSunPM hardware wiring guide (`Tx-/Tx+/Rx-/Rx+/Ω`), multi-bus RS-485, TCP, and field troubleshooting. |
| 🗺️ **[`docs/WIRING_DIAGRAMS_CATALOG.md`](docs/WIRING_DIAGRAMS_CATALOG.md)** | Complete catalog of **21 HD CAD wiring plates** + **1,244 per-range topology diagrams** covering meters, weather/soiling sensors, inverters, EVSE, gateways `:502`, and BESS. |
| 📚 **[`docs/MANUFACTURERS_SOURCES_CATALOG.md`](docs/MANUFACTURERS_SOURCES_CATALOG.md)** | Authoritative source provenance catalog covering **100% of all 137 manufacturers** (`1,244` ranges) linked to `sources/MANIFEST.json` (`112` SHA-256 archived documents) and `production/SOURCES.md`. |
| ⚙️ **[`docs/GITHUB_ACTIONS_AND_DEV_WORKFLOWS.md`](docs/GITHUB_ACTIONS_AND_DEV_WORKFLOWS.md)** | Complete guide to all **9 GitHub Actions CI/CD workflows**, Dependabot, Issue/PR templates, and the local [`scripts/dev_actions.py`](scripts/dev_actions.py) runner. |
| 🧭 **[`docs/ROADMAP_NEXT_ACTIONS.md`](docs/ROADMAP_NEXT_ACTIONS.md)** | Prioritized next engineering actions and release milestones (`v0.6.0` → `v1.0.0`). |
| 🗂️ **[`docs/PROJECT_ORGANIZATION.md`](docs/PROJECT_ORGANIZATION.md)** | Uniform `<Manufacturer>/<Range>/{WebdynSunPM, WebdynSun, sources, VERSIONS.json}` spec & `.csv`/`.ini` formats. |
| 🗺️ **[`docs/DIRECTORY_TAXONOMY.md`](docs/DIRECTORY_TAXONOMY.md)** | Detailed repository layout mapping and purpose of every directory. |
| **[Discovery specification](docs/audit/autonomous-modbus-discovery.md)** | Current scope, future integration contracts, and acceptance rules. |
| **[Workspace audit](docs/audit/WORKSPACE_AUDIT_2026-12-03.md)** | Findings, compatibility checks, and executed evidence for the audited workspace. |
| ☀️ **[`docs/KIPP_ZONEN_ECOSYSTEM_GUIDE.md`](docs/KIPP_ZONEN_ECOSYSTEM_GUIDE.md)** | Complete Kipp & Zonen wiring (`SMP10` 8-wire cable, `RT1`, `DustIQ`) & RS-485 (`19200 8E1`) reference. |
| 🛡️ **[`docs/security.md`](docs/security.md)** | In-depth security model, CSV injection defense, and automation protections. |
| 📑 **[`docs/WEBDYN_TAGS_REFERENCE.md`](docs/WEBDYN_TAGS_REFERENCE.md)** | Official SunPM tag dictionary & supervisory telemetry reference. |
| 🔋 **[`docs/RAPPORT_TECHNIQUE_MARS_RENEWABLE.md`](docs/RAPPORT_TECHNIQUE_MARS_RENEWABLE.md)** | Technical report on Mars Renewable BESS Local Controller V7.0 definition generation. |
| ⚡ **[`docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md`](docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md)** | Technical report on FoxESS P3/H3 Pro Inverters & Storage integration (see also [`docs/FOXESS_RANGE_ARBITRATION.md`](docs/FOXESS_RANGE_ARBITRATION.md)). |
| 📊 **[`docs/RAPPORT_AUDIT_DOCUMENTS_TECHNIQUES_WEBDYN.md`](docs/RAPPORT_AUDIT_DOCUMENTS_TECHNIQUES_WEBDYN.md)** | Detailed audit of technical vendor documentation conversions. |
| 📋 **[`docs/audit/PLAN.md`](docs/audit/PLAN.md)** | Apollo engineering plan, phases, and milestone tracking. |
| 🗺️ **[`docs/audit/REVIEW_MATRIX.md`](docs/audit/REVIEW_MATRIX.md)** | Codebase file review matrix and verification mapping. |
| 🔍 **[`docs/audit/FINDINGS.md`](docs/audit/FINDINGS.md)** | Durable defect and remediation ledger (`FIND-001` through `FIND-043`). |
| 🛡️ **[`docs/audit/VALIDATION.md`](docs/audit/VALIDATION.md)** | Verification gate results, commands, and outputs. |
| ⚡ **[`docs/audit/PERFORMANCE.md`](docs/audit/PERFORMANCE.md)** | Performance benchmarks and test collection optimization. |
| 🤝 **[`docs/audit/HANDOFF.md`](docs/audit/HANDOFF.md)** | Operational handoff and maintenance documentation. |
| 📜 **[`AGENTS.md`](AGENTS.md)** | Apollo-Standard Autonomous Engineering Constitution. |
| 🎯 **[`MASTER_CODEX_MISSION.md`](MASTER_CODEX_MISSION.md)** | Full Codex Apollo mission contract and authority mandate. |
| 📝 **[`CHANGELOG.md`](CHANGELOG.md)** | Chronological history of releases, performance improvements, and fixes. |

---

## 📂 Repository Structure

Each catalog groups entries by manufacturer and equipment range. The ABB M2M range illustrates how WebdynSunPM and WebdynSun files sit alongside source references and version metadata.

```text
DefFileGenerator/
├── production/                    # Production catalog
│   └── ABB/M2M/
│       ├── WebdynSunPM/MET_ABB_M2M_Generic.csv
│       ├── WebdynSun/MET_ABB_M2M_Generic.ini
│       ├── sources/README.md       # Source references and any retained documents
│       └── VERSIONS.json          # Range version metadata
├── Definitions/                   # Reference catalog
├── generated_definitions/         # Generated catalog
├── tagged_definitions/            # Tag-enriched catalog
├── *_Definitions/                  # Dedicated equipment bundles
├── definitions_history/            # Definition version history
├── sources/                        # Shared local source collection and manifest
├── DefFileGenerator/               # Python application, domain code, and tests
├── scripts/                        # Build, generation, and maintenance utilities
├── web/                            # FastAPI app and static browser UI
└── docs/                           # Guides, architecture, and audit evidence
```

Exact historical model profiles retain their published filenames under `Legacy_*` ranges. Their paired definitions and Git provenance travel with each range. [Directory taxonomy](docs/DIRECTORY_TAXONOMY.md) · [Architecture](docs/ARCHITECTURE.md)

---

## 📄 License

This project is licensed under the open-source **MIT License**. You are free to use, modify, and distribute it in personal and commercial environments.
