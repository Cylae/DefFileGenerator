# Quick Start Cheatsheet & CLI Reference

[Français](fr/quickstart.md) · [Diagnostics and verification](verification.md) · [Classic compatibility](catalog-audit.md)

<p align="center">
  <a href="../README.md"><b>README</b></a> •
  <a href="input-format.md"><b>Input Formats</b></a> •
  <a href="architecture.md"><b>Architecture</b></a> •
  <a href="security.md"><b>Security</b></a> •
  <a href="development.md"><b>Development</b></a>
</p>

---

## ⚡ Direct File Conversion

Convert a manufacturer documentation file into a WebdynSunPM definition CSV in a single step:

```bash
deffilegen run register_map.xlsx \
  --manufacturer "Huawei" \
  --model "SUN2000-50KTL" \
  -o huawei_definition.csv
```

Supported input formats include **PDF, Excel (`.xlsx`, `.xlsm`, `.xltx`, `.xltm`), CSV, TSV, delimited TXT, XML, and JSON**.

### 🔄 Multi-File Batch Conversion

Convert an entire directory of mixed manufacturer documents using parallel worker threads:

```bash
# Convert all files in ./manuals/ into ./definitions/ recursively with 4 threads
deffilegen batch ./manuals/ -o ./definitions/ --recursive --jobs 4
```

File extensions are matched case-insensitively. Any failed input sets exit code `1`; successful outputs remain available.

---

## 🛠️ Multi-Step Pipeline Commands

For custom workflows and intermediate data inspection, `deffilegen` provides decoupled subcommands:

```text
┌─────────────────┐       ┌─────────────────┐       ┌─────────────────┐
│   1. extract    │ ───▶  │   2. generate   │ ───▶  │   3. validate   │
│ (Raw registers) │       │  (Webdyn CSV)   │       │(Strict checks)  │
└─────────────────┘       └─────────────────┘       └─────────────────┘
```

```bash
# 1. Extract raw registers into an intermediate CSV file
deffilegen extract datasheet.pdf -o raw_registers.csv

# 2. Generate a WebdynSunPM definition CSV from intermediate registers
deffilegen generate raw_registers.csv --manufacturer "SMA" --model "STP5000" -o sma_def.csv

# 3. Validate an existing definition file
deffilegen validate sma_def.csv

# Optional: Validate in lenient mode (permits address overlaps for diagnostics)
deffilegen validate sma_def.csv --lenient
```

---

## 🧠 Semantic SunPM Tagging & Auditing

```bash
# Enrich or normalize canonical SunPM tags (P_AC, E_TOT, U_AC_1...)
deffilegen tag sma_def.csv --category Inverter

# Audit definitions for Modbus address overlaps and tag coherence
deffilegen audit production/ --strict-overlap

# Automatically repair and sanitize defective definitions
deffilegen audit defective.csv --fix -o repaired.csv

# Generate structured technical Markdown and JSON audit reports
deffilegen report production/ -o AUDIT_REPORT.md --json metrics.json

# Train the knowledge base from a directory of definition files
deffilegen train --dir production/ --summary --export-json knowledge.json

# Search the production catalog with source provenance (or --json)
deffilegen catalog search --manufacturer Siemens --prefix MET

# Verify all 5 Pillars + WebdynSun Classic INI byte-parity across production/
deffilegen catalog verify

# Dry-run check or deterministically regenerate all companion Classic .ini files
deffilegen catalog regenerate-ini --check

```

## Equipment lookup and manual evidence

`discover` resolves references against a built-in equipment catalog. It can fetch the catalog's listed source or process a supplied document locally.

```bash
deffilegen discover "Sungrow SG110CX" --document register-map.csv --no-ocr --sunspec off -o demo-definition.csv --report demo-evidence.md
```

WebdynSunPM export requires `VALIDATED_OFFLINE`. Unknown equipment, unresolved critical fields, and rejected profiles produce diagnostics without a definition. OCR is unavailable in this workflow. The [Classic vendor engine](../DefFileGenerator/vendors/classic.py) provides programmatic classic profiles, and [`discovery-specification.md`](discovery-specification.md) documents the discovery pipeline contracts.

---

## 📋 Common Command Options

| Flag | Description | Example |
|---|---|---|
| `-o, --output FILE` | Destination output file path | `-o definition.csv` |
| `--protocol PROTO` | Modbus protocol (standard: `Modbus`) | `--protocol Modbus` |
| `--category CAT` | Device classification (`Inverter`, `Meter`, `Sensor`, `Battery`) | `--category Inverter` |
| `--sheet NAME` | Specific Excel worksheet name | `--sheet "Holding Registers"` |
| `--pages RANGE` | Selective PDF pages range | `--pages "12,14-18"` |
| `--mapping FILE` | Custom JSON column mapping dictionary | `--mapping custom_map.json` |
| `--address-offset N` | Global address shift (applied once) | `--address-offset -1` |
| `--report FILE` | Output path for Markdown report generated during run | `--report report.md` |
| `--force` | Overwrite existing output without prompt | `--force` |
| `--no-validate` | `run` only: opt out of generation validation for diagnostics | `--no-validate` |
| `-v, --verbose` | Enable diagnostic logging output | `-v` |

---

## 📄 Generating Built-in Templates

Create blank template files without requiring an input document:

```bash
# Generate intermediate register input template
deffilegen generate --template --template-mode input -o template_input.csv

# Generate full WebdynSunPM definition CSV template
deffilegen generate --template --template-mode definition -o template_definition.csv
```

---

## 🧪 Quality Gates & Validation Suite

```bash
# Run the complete automated test suite with coverage (75% branch floor)
uv run pytest --cov=DefFileGenerator --cov=web --cov-fail-under=75

# Code formatting and linting
uv run ruff check .
uv run ruff format --check .

# Static type analysis
uv run mypy DefFileGenerator web

# Security scanning
uv run bandit -r DefFileGenerator web scripts -ll

# Packaging verification
uv build --offline

# Validate production definitions against the five pillars
python scripts/validate_production.py
```

---

<p align="center">
  <a href="../README.md"><b>⬅ Back to README</b></a> •
  <a href="input-format.md"><b>Input Formats Guide ➡</b></a>
</p>
