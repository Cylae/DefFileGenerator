# Project Organization & Technical Architecture

This document defines the canonical organization, file format specifications, generation workflows, and validation contracts for **DefFileGenerator**.

---

## 1. Canonical Per-Manufacturer, Per-Range & Dual-Target Layout

Every definition catalog and staging repository follows a strict uniform hierarchy organized by **Manufacturer**, **Equipment Range (Series)**, and **Target Platform** (`WebdynSunPM/` vs. `WebdynSun/`), with co-located **`sources/`** inside each range and **one canonical `*_Generic` definition pair per range** (eliminating intra-range and cross-range duplicates):

```text
<root>/                                  # production/, Definitions/, generated_definitions/, tagged_definitions/, *_Definitions/
└── <Manufacturer>/                      # Canonical PascalCase manufacturer (e.g., FoxESS, Huawei, SMA, ABB, Chint)
    └── <Range>/                         # Equipment family / series (e.g., P3_H3_Pro, DTSU666, SUN2000, Sunny_Tripower_X)
        ├── WebdynSunPM/
        │   └── <PREFIX>_<Manufacturer>_<Range>_Generic.csv   # WebdynSunPM definition file (.csv)
        ├── WebdynSun/
        │   └── <PREFIX>_<Manufacturer>_<Range>_Generic.ini   # WebdynSun Classic definition file (.ini)
        ├── VERSIONS.json                                     # SemVer + SHA-256 tracking per generated file
        └── sources/                                          # Manufacturer source documentation & traceability
            ├── <manual>.pdf / <regmap>.xlsx / <spec>.xml
            ├── NOTES.md                                      # Optional technical/wiring notes injected into README.md
            └── README.md                                     # Range provenance, file index, versions & SHA-256 digests
```

### Key Architectural Rules

1. **Universal Generic Consolidation (`deffilegen consolidate`)**:
   - Implemented in [`DefFileGenerator/range_consolidator.py`](../DefFileGenerator/range_consolidator.py) and available universally via `deffilegen consolidate <dir>`, `deffilegen batch --consolidate`, and `scripts/reorganize_repo.py`.
   - Consolidates multi-version, clone, `INV_`/`OTH_`, and compatible sub-model files into **one canonical `<PREFIX>_<Manufacturer>_<Range>_Generic.{csv,ini}` pair per range** with strict non-overlapping register/address arbitration and unique SunPM telemetry tags.
2. **Dual Target Folder Separation in Every Range**:
   - **`WebdynSunPM/` (`.csv`)**: Semicolon-delimited 11-column CSV, pure UTF-8 without BOM, CRLF (`\r\n`) line endings, sequential 1-based row indices, normalized `Modbus;` protocol header, and 6-decimal numeric scaling coefficients (`CoefA`, `CoefB`).
   - **`WebdynSun/` (`.ini`)**: Native WebdynSun Gateway v2.0 INI configuration containing `Modbus_RequestsTables={...}` (10 fields per request, contiguous reads bounded to `<= 32` registers, writable parameters mapped with FC 5/6/16) and `Modbus_VariablesTables={...}` (12 fields per variable, exact `varType` numeric codes `1..9`, explicit signedness `1=signed` / `2=unsigned`, 1-based `varPosition` within the Modbus response packet, and mapped `varAction`).
3. **Co-located `sources/` Subdirectory & `VERSIONS.json` Manifest**:
   - Every `<Range>/` directory contains a `sources/` subdirectory holding the exact manufacturer manuals, register workbooks (PDF, XLSX, XML, JSON, HTML, CSV), an optional curated `NOTES.md` (technical parameters, serial framing, pinout/wiring), and an auto-synced `README.md` with source-to-definition mapping, SemVer version table, and SHA-256 checksums.
   - `VERSIONS.json` in each `<Range>/` tracks monotonic SemVer (`v1.0.0`, bumped dynamically when `.csv`/`.ini` SHA-256 changes) via [`DefFileGenerator/versioning.py`](../DefFileGenerator/versioning.py).
   - Any recursive scanner (`iter_definition_csvs`, `find_definition_file`, `verify_file_pillars`, `DuplicateDetector`, `DefinitionVersionControl`, FastAPI Web Studio, and `validate_production.py`) explicitly excludes `sources/` paths when discovering Webdyn definition CSVs so raw manufacturer source CSVs are never misclassified as Webdyn gateway definitions.

---

## 2. FoxESS Ecosystem Layout (`production/FoxESS/` — 9 Deduplicated Multi-Range Definitions)

Special care applies to the **FoxESS** catalog (see also [`FOXESS_RANGE_ARBITRATION.md`](FOXESS_RANGE_ARBITRATION.md)), which covers **25+ product models across 9 zero-duplicate range directories** (each directory holds **1 `.csv`** + **1 `.ini`**):

| Range Directory | Equipment Scope (Multi-Range) | `WebdynSunPM/` (`.csv`) | `WebdynSun/` (`.ini`) | Source Documents (`sources/`) |
|---|---|---|---|---|
| `H1_G1_AC1/` | **`H1-G1`, `H1-LAN`, `AC1`, `AIO-H1`, `H1-US`** (`10xxx`/`11xxx`/`31xxx` + US `5200..6010`) | `INV_FoxESS_H1_G1_AC1_Generic.csv` | `INV_FoxESS_H1_G1_AC1_Generic.ini` | `foxess_modbus_upstream_reference.json`, `LICENSE_foxess_modbus_MIT.txt` |
| `H1_G2_P1/` | **`H1-G2`, `AC1-G2`, `P1-E`** (`32022 U32`, `36xxx`/`39xxx`) | `INV_FoxESS_H1_G2_P1_Generic.csv` | `INV_FoxESS_H1_G2_P1_Generic.ini` | `foxess_modbus_upstream_reference.json`, `FoxESS_Modbus_Protocol_V1.05.04.00.pdf` |
| `H3/` | **`H3`, `AC3`, `AIO-H3`** (`31000`/`41000` 3-phase Gen1) | `INV_FoxESS_H3_Generic.csv` | `INV_FoxESS_H3_Generic.ini` | `foxess_modbus_upstream_reference.json`, `FoxESS_Modbus_Protocol_V1.05.04.00.pdf` |
| `P3_H3_Smart_Common/` | **`P3`, `H3 Smart`, `EVO`, `KH Series`** (`31xxx..49xxx`, 154 regs, 0 conflicts) | `INV_FoxESS_P3_H3_Smart_Common_Generic.csv` | `INV_FoxESS_P3_H3_Smart_Common_Generic.ini` | `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf`, `FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf`, `foxess_modbus_upstream_reference.json` |
| `P3_H3_Pro/` | **`P3 Pro`, `H3 Pro`** All-In-One (Inverter + `Meter1/2` + `BMS1/2` + kWh + Load, 1,280 regs) | `INV_FoxESS_P3_H3_Pro_Generic.csv` | `INV_FoxESS_P3_H3_Pro_Generic.ini` | `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf`, `RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md`, `NOTES.md` |
| `R_Series/` | **`R75`, `R100`, `R110`** (SunSpec `701 + 65000` Strings 1..32, 757 regs) | `INV_FoxESS_R_Series_Generic.csv` | `INV_FoxESS_R_Series_Generic.ini` | `FoxESS RSeries xml file.xml`, `FR-R-Series-Datasheet-4.20.pdf`, `RSeries - Sunspec_Modbus_FOXESS_V1.06.pdf` |
| `R_V_H3plus_GmaxPlus/` | **`R`, `V / VL`, `H3 Plus`, `G-MAX Plus`** SunSpec V1.07/V1.08 | `INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv` | `INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.ini` | `RVH3plus- Sunspec_Modbus_FOXESS_V1.07.pdf`, `R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08.pdf` |
| `Battery_HV_ECS_EP_Mira/` | **`ECS`, `EP5/EP11`, `Energy Cube`, `Mira`, `Mini-Qube`** (`BMS1`/`BMS2`) | `BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv` | `BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.ini` | `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf`, `EN-Mini-Qube-datasheet-V1.1-20250523-2.pdf`, `Fox_ESS_MQ2200_User_Manual.pdf` |
| `G_MAX/` | **`G-MAX`** C&I BESS (`215 kWh`, `FC 02/03/04`, 1,705 regs) | `BAT_FoxESS_G_MAX_Generic.csv` | `BAT_FoxESS_G_MAX_Generic.ini` | `G-MAX Communication Protocol modbusTcp-EN-20250425(1).xlsx` |

---

## 3. Repository Directories Overview

```text
DefFileGenerator/
├── production/                   # Master validated library (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── Definitions/                  # Legacy compatibility mirror (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── generated_definitions/        # Parser staging output (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── tagged_definitions/           # SunPM semantically enriched mirror (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── FoxESS_P3_H3_Pro_Definitions/ # FoxESS delivery bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── Dyness_DH_Series_Definitions/ # Dyness delivery bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── MarsRenewable_Definitions/    # Mars Renewable bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── X7_Definitions/               # X7 BESS bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── sources/                      # Cryptographically sealed master manual archive (`MANIFEST.json`)
├── DefFileGenerator/             # Core Python package
│   ├── def_gen.py                # Core WebdynSunPM generator, type/address normalization, and validation
│   ├── webdynsun_ini.py          # Official WebdynSun Classic (.ini) converter & structural validator
│   ├── range_consolidator.py     # Universal per-range Generic deduplication & subfolder consolidator
│   ├── versioning.py             # Dynamic SemVer VERSIONS.json, sources/README.md (+NOTES.md) & catalog READMEs
│   ├── foxess_definitions_engine.py # Complete FoxESS inverter/battery/meter/sensor Generic generator
│   ├── sma_definitions_engine.py # SMA Modbus / Sunny Tripower X HTML parameter parser & generator
│   ├── extractor.py              # Multi-format PDF/XLSX/CSV/XML/JSON Modbus register extractor
│   ├── production_governor.py    # 5-Pillar compliance validator (naming, UTF-8 no BOM, CRLF, FCs, tags)
│   ├── io_utils.py               # Atomic staged writes, recursive find_definition_file() & iter_definition_csvs()
│   ├── knowledge_miner.py        # Canonical WebdynSunPM semantic tag inference & auto-tagging
│   ├── duplicate_detector.py     # SHA-256, structural, and alias duplicate analyzer
│   ├── version_manager.py        # Content-addressable definition snapshot versioning
│   ├── *_definitions_engine.py   # Manufacturer-specific generation engines
│   ├── sunspec/                  # SunSpec PICS Excel parser and DER 700-series model generator
│   ├── discovery/                # Autonomous Modbus discovery scaffold (Phase B specification target)
│   └── tests/                    # Automated unit, contract, security, and production certification suites
├── web/                          # FastAPI Web Studio (`web/app.py`, `web/static/`)
├── scripts/                      # Maintenance, validation (`validate_production.py`), and reorganization CLIs
└── docs/                         # Technical documentation (`PROJECT_ORGANIZATION.md`, `FOXESS_RANGE_ARBITRATION.md`, `audit/`)
```

---

## 4. Target Format Specifications

### 4.1 WebdynSunPM (`.csv`) — 5 Apollo Pillars

1. **Filename Convention**: `<PREFIX>_<Manufacturer>_<Model>.csv` where `<PREFIX>` is in `{INV, MET, SEN, BAT, COM, OTH}`.
2. **Binary Hygiene**: Strict UTF-8 without BOM (`\xef\xbb\xbf` forbidden) and CRLF (`\r\n`) line terminators.
3. **Header**: Line 1 has 11 semicolon-delimited columns starting with `Modbus;<Category>;<Manufacturer>;<Model>;;;;;;;`.
4. **Row Invariants**: Sequential 1-based `Index` matching row order, Modbus read function codes `{1, 2, 3, 4}`, bounded decimal addresses `0..65535` (or `addr_byteLen` for `STRING`/`RAW`, `addr_bit_len` for `BITS`), 6-decimal `CoefA`/`CoefB`, valid Webdyn action codes `{0..12}`, and unique single-instance physical SunPM tags.

### 4.2 WebdynSun Classic (`.ini`) — Gateway Specification v2.0

Generated and verified by [`DefFileGenerator/webdynsun_ini.py`](../DefFileGenerator/webdynsun_ini.py):

- **`Modbus_RequestsTables`**:
  - Fields: `reqIndex;reqName;reqReadFctCode;reqWriteFctCode;reqStartRegister;reqNbRegisters;reqEnableReading;reqEnableWriting;reqOption1;reqOption2`
  - Contiguous read registers are grouped up to `MAX_WEBDYNSUN_READ_REGS = 32` per request.
  - Writable parameters (`action == 1`) receive dedicated write-enabled requests (`writeFctCode` = `5` for coils, `6` for single holding register, `16` for multi-register values).
- **`Modbus_VariablesTables`**:
  - Fields: `varIndex;varReqIndex;varName;varType;varSigned;varPosition;varOption1;varOption2;coeffA;coeffB;unit;varAction`
  - `varType` codes: `1` (Bit), `2` (Byte), `3` (Word), `4` (Reversed Word), `5` (Double Word), `6` (Reversed Double Word), `7` (Float32), `8` (Reversed Float32), `9` (String).
  - `varSigned`: `1` (signed) or `2` (unsigned).
  - `varPosition`: 1-based register (or bit) offset inside the parent request packet (`1 + (reg_addr - req_start)`).
  - Unsupported 64-bit (`U64`/`I64`/`F64`) or network (`IP`/`MAC`) registers are explicitly documented in `# NOTE:` header comments rather than silently truncated.

---

## 5. Validation & Maintenance Commands

```bash
# Reorganize any new definition files into <Manufacturer>/<Range>/{.csv, .ini, sources/}
python scripts/reorganize_repo.py

# Validate all WebdynSunPM (.csv), WebdynSun (.ini), and sources/ directories in production/
python scripts/validate_production.py

# Run full automated verification suite
pytest -q
```
