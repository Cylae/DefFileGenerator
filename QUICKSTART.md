# WebdynSunPM DefFileGenerator — Quick Start Guide

<p align="center">
  <a href="README.md"><b>Home & Installation</b></a> •
  <a href="docs/input-format.md"><b>Input Formats</b></a> •
  <a href="docs/ARCHITECTURE.md"><b>Architecture</b></a> •
  <a href="DEVELOPER_GUIDE.md"><b>Developer Guide</b></a> •
  <a href="docs/security.md"><b>Security</b></a> •
  <a href="docs/audit/VALIDATION.md"><b>Audit Ledger</b></a>
</p>

---

> [!NOTE]
> For a comprehensive, step-by-step installation guide designed for complete beginners, check out the [A-to-Z Installation Guide in the README](README.md#-a-to-z-installation-guide-absolute-beginner-friendly).

---

## 📑 Table of Contents

- [🎯 What This Tool Does](#-what-this-tool-does)
- [⚡ Quick Installation Options](#-quick-installation-options)
- [🚀 Real-World Conversion Examples](#-real-world-conversion-examples)
  - [Example 1: Inverter PDF Datasheet (GoodWe)](#example-1-inverter-pdf-datasheet-goodwe)
  - [Example 2: Multi-Sheet Excel Workbook (SMA)](#example-2-multi-sheet-excel-workbook-sma)
  - [Example 3: Exported CSV Register Map (ABB)](#example-3-exported-csv-register-map-abb)
  - [Example 4: Semantic SunPM Tagging & Enrichment](#example-4-semantic-sunpm-tagging--enrichment)
  - [Example 5: Technical Audit & Markdown Reporting](#example-5-technical-audit--markdown-reporting)
  - [Example 6: High-Throughput Batch Processing](#example-6-high-throughput-batch-processing)
  - [Example 7: Check a Register Map with Discovery](#example-7-check-a-register-map-with-discovery)
- [🔍 How Conversion Works Under the Hood](#-how-conversion-works-under-the-hood)
- [🛠️ Command-Line Options Reference](#️-command-line-options-reference)
- [🧪 Testing Immediately with Bundled Sample Files](#-testing-immediately-with-bundled-sample-files)
- [✅ What the Generated WebdynSunPM File Contains](#-what-the-generated-webdynsunpm-file-contains)
- [💡 Pro-Tips for Best Results](#-pro-tips-for-best-results)
- [❓ Quick Troubleshooting](#-quick-troubleshooting)

---

## 🎯 What This Tool Does

This tool **automatically extracts** Modbus register tables from heterogeneous manufacturer documentation files and generates clean, verified definition files for **WebdynSunPM** telemetry gateways.

Simply supply a source document (**PDF, Excel `.xlsx`/`.xlsm`, CSV, or XML**), and the engine will:
1. Locate register tables automatically across pages or sheets.
2. Extract addresses, names, data types, units, and scaling factors.
3. Apply SunPM canonical tags (`P_AC`, `Q_AC`, `E_TOT`, `U_AC_1`...) and infer action codes.
4. Validate Modbus constraints (boundaries, overlaps, bitfield slices).
5. Produce a standardized semicolon-delimited CSV definition file ready to be uploaded to your gateway.

---

## ⚡ Quick Installation Options

### Option A: Pre-compiled Windows Standalone Executable (.exe)
1. Download `DefFileGenerator-vX.X.X-windows-x64.zip` from the [GitHub Releases](https://github.com/Cylae/DefFileGenerator/releases).
2. Right-click the ZIP archive > **Extract All...**.
3. Double-click **`DefFileGenerator-GUI.exe`** to launch the Windows 11 desktop app.

### Option B: Python Installation via Pip / uv
```bash
# Core CLI and Windows 11 Desktop GUI:
pip install -e .

# Or with FastAPI Web Interface:
pip install -e ".[web]"

# Or using uv:
uv sync --extra web
```

*(Optional — for contributors initializing local `docs/audit/` ledgers: run `.\scripts\bootstrap.ps1` on Windows or `./scripts/bootstrap.sh` on Linux/macOS.)*

---

## 🚀 Real-World Conversion Examples

### Example 1: Inverter PDF Datasheet (GoodWe)

Suppose you have a manufacturer PDF datasheet containing a table like this:

```text
Modbus Register Map
-------------------
Register | Parameter Name    | Type   | Unit | Scale | Access
---------|-------------------|--------|------|-------|-------
40001    | AC Power          | uint16 | W    | 1     | R
40002    | DC Voltage        | uint16 | V    | 0.1   | R
40003    | Temperature       | int16  | °C   | 0.1   | R
```

Run:
```bash
deffilegen run "GoodWe_Modbus_Datasheet.pdf" \
    --manufacturer "GoodWe" \
    --model "GW5000-DNS" \
    -o "goodwe_definition.csv"
```

The output file `goodwe_definition.csv` contains:
```csv
Modbus;Inverter;GoodWe;GW5000-DNS;;;;;;;
1;3;40001;U16;;AC Power;ac_power;1.000000;0.000000;W;4
2;3;40002;U16;;DC Voltage;dc_voltage;0.100000;0.000000;V;4
3;3;40003;I16;;Temperature;temperature;0.100000;0.000000;°C;4
```

---

### Example 2: Multi-Sheet Excel Workbook (SMA)

To convert an Excel workbook containing registers:

```bash
# Process all worksheets in the workbook
deffilegen run "SMA_Inverter_Registers.xlsx" \
    --manufacturer "SMA" \
    --model "STP-5000TL" \
    -o "sma_definition.csv"

# Or target a specific worksheet
deffilegen run "SMA_Inverter_Registers.xlsx" \
    --sheet "Holding Registers" \
    --manufacturer "SMA" \
    --model "STP-5000TL" \
    -o "sma_definition.csv"
```

---

### Example 3: Exported CSV Register Map (ABB)

To convert a CSV export from a manufacturer configuration tool:

```bash
deffilegen run "abb_registers.csv" \
    --manufacturer "ABB" \
    --model "PVS-5.0-TL" \
    -o "abb_definition.csv"
```

---

### Example 4: Semantic SunPM Tagging & Enrichment

To enrich an existing definition file with official Webdyn SunPM canonical tags (`P_AC`, `E_TOT`, `FREQ`, `U_AC_1`...):

```bash
# Tag and normalize an existing definition file:
deffilegen tag "abb_definition.csv" --category Inverter -o "abb_tagged_definition.csv"
```

The command maps standard signals to their canonical supervisory tags, normalizes legacy variable names, and assigns appropriate Webdyn action codes (`4` for telemetry, `9` for status/alarms, `1` for commands).

---

### Example 5: Technical Audit & Markdown Reporting

To audit one or more definition files and generate a comprehensive quality report:

```bash
# Audit a directory of definition files with strict overlap enforcement:
deffilegen audit Definitions/ --strict-overlap

# Generate a publication-quality Markdown report and machine-readable JSON metrics:
deffilegen report Definitions/ -o "docs/AUDIT_REPORT.md" --json "docs/metrics.json"
```

---

### Example 6: High-Throughput Batch Processing

Convert a directory of PDF, Excel, CSV, XML, and JSON files with metadata inferred from filenames. File extensions are matched case-insensitively.

```bash
# Automatically infer manufacturer, model, and equipment category from filenames:
deffilegen batch ./manuals/ -o ./definitions/ --jobs 4 --tag --report batch_report.md
```

This runs parallel extraction, applies SunPM canonical tags, validates the generated definitions, and writes a Markdown batch report. If any input fails, the command returns exit code `1` and keeps the successful CSVs. Add `--recursive` to scan nested directories.

---

### Example 7: Check a Register Map with Discovery

`discover` resolves equipment against its built-in catalog and can use a supplied document. Catalog lookup can retrieve a known source from its listed URL. Use a manual CSV for a reproducible local exercise.

Save this synthetic table as `register-map.csv`. Use the equipment name below only to exercise identity resolution. The values in this example are synthetic.

```csv
PDU Address,Name,Type,Function Code,Multiplier,Unit
100,Demo Voltage,U16,3,0.1,V
101,Demo Current,U16,3,0.01,A
```

```bash
deffilegen discover "Sungrow SG110CX" --document register-map.csv --no-ocr --sunspec off -o demo-definition.csv --report demo-evidence.md
```

Open the **Autonomous Discovery** tab in WebdynSunPM Studio and upload the CSV with the same equipment reference to use the web workflow.
```bash
deffilegen web --open
# Or directly via Uvicorn:
uvicorn web.app:app --port 8000
```
The local address is `http://localhost:8000`. Export requires `VALIDATED_OFFLINE`. Unknown equipment, unresolved critical fields, and failed checks return a diagnostic without a definition. Offline validation provides no consumer import or hardware evidence. Scanned documents require external OCR. Discovery exports WebdynSunPM CSV. For WebdynSun Classic conversion, use the separate [Classic conversion script](scripts/generate_classic_definitions.py).

See the [discovery specification](docs/audit/autonomous-modbus-discovery.md) and [workspace audit](docs/audit/WORKSPACE_AUDIT_2026-12-03.md) for capability and verification details.

---

## 🔍 How Conversion Works Under the Hood

```text
[ Source File ]      ──▶  [ Step 1: Extraction ]  ──▶  [ Step 2: Semantic Tagging ]  ──▶  [ Step 3: Normalization ]  ──▶  [ Step 4: Webdyn CSV ]
(PDF, XLSX, CSV, XML,     Smart column matching        SunPM Canonical Tags              Decimal / Hex addresses          UTF-8 (no BOM) CSV
 JSON)                    (address, name, type...)     (P_AC, E_TOT, U_AC_1...)          Canonical types (U16, F32...)    Semicolon-delimited, CRLF
                                                                                         Linear scaling & unique tags     Overlap-free & validated
```

### Step 1: Intelligent Column Recognition
The extractor recognizes headers in English, French, and German:
- **Address**: `address`, `addr`, `register`, `reg`, `adresse`, `offset`, `index`
- **Name**: `name`, `description`, `parameter`, `variable`, `signal`, `grandeur`
- **Type**: `type`, `data type`, `datatype`, `format`, `taille`
- **Unit**: `unit`, `units`, `unite`, `symbole`
- **Scale / Factor**: `scale`, `factor`, `multiplier`, `gain`, `ratio`, `pas`

### Step 2: Semantic Knowledge Attribution
- Canonical SunPM tags are mapped based on a 1,280,000+ register industrial training dataset (`36,243` curated mappings in `DefFileGenerator/dataset_knowledge.json`).
- Phase indicators (`L1`, `L2`, `L3`) are converted to standard `_1`, `_2`, `_3` suffixes.
- Action codes are inferred: `4` (telemetry read), `9` (status/alarm), `1` (command write).

### Step 3: Data Normalization
- Hexadecimal addresses (`0x9C40` or `9C40h`) are automatically converted to decimal (`40000`).
- Vendor type expressions (`uint16`, `float32`, `signed int`, etc.) are mapped to canonical Webdyn codes (`U16`, `F32`, `I16`, etc.).
- Bitfield slices (`address_startbit_length`) and character strings (`address_length`) are normalized.
- Clean, lowercase variable tags are synthesized automatically.

### Step 4: Strict Validation & Atomic Disk Writing
The definition is validated for duplicate tags, bit slice limits, and register collisions before the staged file is flushed with `os.fsync` and published with `os.replace`.

---

## 🛠️ Command-Line Options Reference

General syntax:
```bash
deffilegen [SUBCOMMAND] [OPTIONS]
```

### Available Subcommands:
| Subcommand | Description |
|---|---|
| `run` | End-to-end extraction and Webdyn definition generation in one step |
| `discover` | Resolves catalog equipment and validates a known or supplied register source for WebdynSunPM export |
| `extract` | Parses input document into an intermediate tabular register CSV |
| `generate` | Converts an intermediate register CSV into a validated Webdyn definition CSV |
| `validate` | Validates a Webdyn definition CSV for compliance and address collisions |
| `tag` | Enriches and normalizes official SunPM canonical tags |
| `audit` | Comprehensive semantic audit of definition file(s) with optional `--fix` |
| `report` | Generates structured Markdown and JSON technical quality reports |
| `batch` | High-throughput multi-threaded conversion of directories of datasheets |
| `train` | Trains knowledge base from a directory of definition files |
| `commit` | Records an immutable CAS version snapshot of a definition catalog |
| `history` / `log` | Lists reverse-chronological CAS commit history (globally or per file) |
| `diff` | Computes semantic Modbus register diffs between two CAS commits |
| `restore` | Restores definitions atomically from a past CAS commit (`--dry-run` supported) |
| `duplicates` | Scans a catalog for exact SHA-256, category-conflict, alias, and body duplicates |
| `consolidate` | Consolidates per-range CSVs into Generic pairs with WebdynSun `.ini` companions |
| `web` | Launches the local FastAPI WebdynSunPM Studio (`--open` launches your browser) |
| `gui` | Launches the native Windows 11 desktop application |

### Primary Options for `deffilegen discover`:
| Option | Default | Description |
|---|---|---|
| `query` | *(required)* | Equipment reference query (e.g. `"Huawei SUN2000-100KTL"`, `"Sungrow SG110CX"`) |
| `-o, --output` | Auto-generated | Target output definition CSV path |
| `--document` | `None` | Optional local file fallback override (PDF/Excel/CSV) if doc is offline |
| `--target` | `webdyn_sunpm` | WebdynSunPM exporter. Requests for `webdyn_classic` return a validation failure. |
| `--ocr` / `--no-ocr` | `--ocr` | Compatibility flags. Scanned PDF OCR is unavailable in the discovery workflow. |
| `--report` | `None` | Path for the Markdown evidence report, including the source SHA-256 |
| `--force` | `false` | Force overwrite output CSV if destination file already exists |

### Primary Options for `deffilegen run`:
| Option | Default | Description |
|---|---|---|
| `SOURCE_FILE` | *(required)* | Path to manufacturer documentation (PDF, Excel, CSV, XML, or JSON) |
| `--manufacturer` | *(required)* | Equipment brand or manufacturer name (e.g. `"Huawei"`) |
| `--model` | *(required)* | Equipment model name (e.g. `"SUN2000-50KTL"`) |
| `-o, --output` | Auto-generated | Path of the generated CSV file |
| `--protocol` | `Modbus` | Modbus protocol (standard: `Modbus`) |
| `--category` | `Inverter` | Equipment classification (`Inverter`, `Meter`, `Sensor`, `Battery`) |
| `--sheet` | *(all)* | Target specific Excel worksheet |
| `--pages` | *(all)* | Target specific PDF pages (e.g. `1,3-5` or `12-18`) |
| `--mapping` | *(heuristic)* | Path to custom JSON column mapping override file |
| `--address-offset` | `0` | Global address shift (e.g. `-1` to fix 1-based indexing) |
| `--report` | `""` | Optional path to generate a technical Markdown report during generation |
| `--force` | `false` | Overwrite destination file without prompting |
| `--no-validate` | `false` | Skip post-generation validation check |
| `-v, --verbose` | `false` | Enable verbose diagnostic logging |

---

## 🧪 Testing Immediately with Bundled Sample Files

The repository bundles sample files so you can verify your installation immediately:

### Test 1: Using the Bundled Excel File
```bash
deffilegen run sample_inverter_registers.xlsx \
    --manufacturer "TestBrand" \
    --model "TEST-2000" \
    -o test_excel_output.csv
```

### Test 2: Generating and Converting a CSV Template
```bash
deffilegen generate --template --template-mode input -o template.csv
deffilegen run template.csv \
    --manufacturer "TestBrand" \
    --model "TEST-1000" \
    -o test_csv_output.csv
```

### Test 3: Validating and Auditing Output
```bash
deffilegen validate test_excel_output.csv
deffilegen report test_excel_output.csv -o test_report.md
```

---

## ✅ What the Generated WebdynSunPM File Contains

The resulting CSV file strictly satisfies WebdynSunPM telemetry gateway specifications:

1. **Header Row (Line 1):**
   ```text
   Modbus;Inverter;GoodWe;GW5000-DNS;;;;;;;
   ```
2. **Register Rows (Lines 2+) with exactly 11 semicolon-separated columns:**
   - **Index**: 1-based sequential counter (`1`, `2`, `3`...).
   - **Info1**: Modbus function code (`1` = Coil, `2` = Discrete Input, `3` = Holding Register, `4` = Input Register).
   - **Info2**: Normalized Modbus address (e.g. `40001`, `30001_0_1` for bits, `30030_20` for strings).
   - **Info3**: Normalized Webdyn data type (`U16`, `I16`, `U32`, `F32`, `STRING`, `BITS`, etc.).
   - **Info4**: Reserved field (always empty `""`).
   - **Name**: Clear human-readable description.
   - **Tag**: Unique variable identifier in lowercase ASCII or canonical SunPM tag.
   - **CoefA**: Multiplier factor formatted to 6 decimal places ($Factor \times 10^{ScaleFactor}$).
   - **CoefB**: Offset / bias formatted to 6 decimal places.
   - **Unit**: Engineering physical unit (`V`, `A`, `W`, `°C`, `Hz`).
   - **Action**: Webdyn action code (`4` for normal read, `9` for alarm/status, `1` for command, `10` for constant).

---

## 💡 Pro-Tips for Best Results

1. **Prefer text-based documents**: Selectable text is required for PDF extraction. Scanned PDFs require external OCR.
2. **Narrow down PDF pages**: For large 300-page user manuals where registers only appear on pages 45 to 52, use `--pages 45-52` to save time.
3. **Use verbose mode for diagnostics**: If column detection seems unexpected, pass `-v` to inspect exact heuristic scores.
4. **Always validate before site deployment**: Run `deffilegen validate output.csv` or `deffilegen audit output.csv --strict-overlap` to ensure zero register collisions before importing into your gateway.

---

## ❓ Quick Troubleshooting

- **No registers found in PDF?**  
  The PDF might be a scanned image. Use an OCR utility to convert scanned pages into selectable text first.
- **Addresses are off by 1?**  
  Some vendors use 0-based addresses while others use 1-based addresses. Use `--address-offset 1` or `--address-offset -1` to align them.
- **Unusual vendor column headers?**  
  Provide a simple `mapping.json` file (e.g. `{"Address": "Reg_Num", "Name": "Signal"}`) and pass `--mapping mapping.json`.

For the complete troubleshooting matrix, check the [Troubleshooting FAQ in the README](README.md#-beginner-sos--troubleshooting-faq).

---

<p align="center">
  <a href="README.md"><b>⬅ Back to README</b></a> •
  <a href="docs/input-format.md"><b>Input Formats Guide ➡</b></a>
</p>
