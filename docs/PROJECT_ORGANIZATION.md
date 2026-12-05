# Project Organization and Technical Architecture

DefFileGenerator maintains equipment definitions, source evidence and the tools used to generate and verify them. The system flow and repository roles are described in the architecture and taxonomy. [Architecture](ARCHITECTURE.md) · [Directory taxonomy](DIRECTORY_TAXONOMY.md)

## 1. Canonical Manufacturer and Range Layout

An equipment definition lives at `<root>/<Manufacturer>/<Range>/`. The primary catalog, compatibility library, staging catalogs and delivery bundles use the same structure.

```text
<root>/<Manufacturer>/<Range>/
├── WebdynSunPM/
│   └── <PREFIX>_<Manufacturer>_<Range>_Generic.csv
├── WebdynSun/
│   └── <PREFIX>_<Manufacturer>_<Range>_Generic.ini
├── VERSIONS.json
└── sources/
    ├── README.md
    ├── NOTES.md                       # When available
    └── <manual, workbook or protocol reference>
```

The consolidated layout uses a canonical pair per range. Keep device facets or versions distinct when they require different register spaces, access, scaling or applicability. Resolve conflicts using the documented range and hardware identity before merging or replacing a definition. The consolidation command can combine rows, rename files and remove legacy outputs. [Range consolidator](../DefFileGenerator/range_consolidator.py)

A range source README lists local source material, file associations and digests. It can document missing evidence. `VERSIONS.json` records per-output SHA-256 values and increments patch versions when the output bytes change. The top-level source archive and per-range evidence remain independently identifiable. [Range versioning](../DefFileGenerator/versioning.py) · [Source archive](../sources/README.md)

## 2. FoxESS Ecosystem Layout

The production FoxESS catalog groups equipment into nine ranges, with one CSV and one INI per range. [FoxESS range arbitration](FOXESS_RANGE_ARBITRATION.md)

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

## 3. Catalog and Compatibility Contracts

- `production/` is the primary catalog. `Definitions/` supplies historical compatibility. `generated_definitions/` and `tagged_definitions/` are staging catalogs. The four named delivery bundles serve partner-specific needs. [Directory taxonomy](DIRECTORY_TAXONOMY.md)
- These roots agree on the directory layout. Their coverage and content come from their own generation and qualification workflows. Check exact bytes when a synchronization contract requires identity.
- Recursive CSV discovery excludes `sources/`. Exact filename helpers can find a legacy flat file or a nested file with the same name. The Web Studio also accepts the catalog source and relative path to identify a specific entry. Select the catalog and range explicitly for compatibility work involving renamed or retired files. [Catalog API](../web/app.py) · [Definition discovery helpers](../DefFileGenerator/io_utils.py)
- Manufacturer-specific aliases and consolidated-source heuristics can help locate candidates. Inclusive range names can refer to several device variants. Verify the manufacturer, equipment facet and register map before retargeting a test or deployment. [Consolidated-source lookup](../DefFileGenerator/range_consolidator.py)

## 4. Target Format Specifications

### 4.1 WebdynSunPM CSV

The catalog convention uses `<PREFIX>_<Manufacturer>_<Range>_Generic.csv` with `INV`, `MET`, `SEN`, `BAT`, `COM` or `OTH`. The production verifier checks the supported definition filename form. [Production governor](../DefFileGenerator/production_governor.py)

- Encode in UTF-8 without BOM and use CRLF line endings.
- The 11-column header starts with `Modbus;<Category>;<Manufacturer>;<Model>`.
- Rows contain sequential one-based indices, function codes `1` through `4`, type-aware addresses, names, tags, coefficients, units and action codes. String and bit formats carry length or bit information in the address field. Use finite, locale-independent decimals for coefficients and preserve source scaling within the target profile's precision.
- Validate the occupied address span and overlaps under the target's type constraints. Verify canonical tags and tag uniqueness under the validator's rules. [CSV generator and validator](../DefFileGenerator/def_gen.py)

### 4.2 WebdynSun INI

The converter derives the `Modbus_RequestsTables` and `Modbus_VariablesTables` sections from supported CSV rows. Its structural verifier checks references, field types and bounds. [WebdynSun converter and verifier](../DefFileGenerator/webdynsun_ini.py)

| Section | Fields |
|---|---|
| `Modbus_RequestsTables` | `reqIndex;reqName;reqReadFctCode;reqWriteFctCode;reqStartRegister;reqNbRegisters;reqEnableReading;reqEnableWriting;reqOption1;reqOption2` |
| `Modbus_VariablesTables` | `varIndex;varReqIndex;varName;varType;varSigned;varPosition;varOption1;varOption2;coeffA;coeffB;unit;varAction` |

- The converter coalesces adjacent compatible values only when the combined request fits within 32 units. It can emit a supported individual value in a larger standalone request. The encoded count must fit in `1..125` and the entire span must fit in the Modbus address space `0..65535`.
- Write-enabled parameters receive dedicated requests where the converter can represent the write operation. The write function is FC05 for coils, FC06 for a single holding register or FC16 for multi-register holding values.
- The converter emits `varType` 1 for bits, 2 for bytes, 3 or 4 for words, 5 or 6 for double words, 7 or 8 for Float32 and 9 for strings. `varSigned` encodes signedness as 1 or 2. `varPosition` is one-based relative to the parent request.
- Unsupported types such as `U64`, `I64` or `F64` can be omitted from the INI with a diagnostic. Check the diagnostics alongside the CSV and INI before delivery.

## 5. Validation & Maintenance Commands

Run these commands from the repository root with the project's Python environment.

```bash
python scripts/validate_production.py
python scripts/validate_production.py production/Chint/DTSU666
python -m pytest -q
python -m pytest --cov=DefFileGenerator --cov=web --cov-report=term-missing
```

Directory validation visits CSV definitions outside range `sources/` directories. For each CSV it checks the serialized file, its placement in `WebdynSunPM/`, the same-stem INI in `WebdynSun/` and the presence of `sources/README.md`. A single-file invocation checks that CSV. Verify the version ledger and source applicability separately. [Production verification script](../scripts/validate_production.py)

`deffilegen consolidate --path <dir>` and `deffilegen batch --consolidate` write generated output. `python scripts/reorganize_repo.py` is a catalog maintenance command that can regenerate definitions, consolidate ranges, remove legacy paths and update local source records. Run these commands in the intended checkout after reviewing the affected paths. The reorganization command can read from the equipment network share while assembling local evidence. [Reorganization script](../scripts/reorganize_repo.py)

For manual stress and edge-case checks, run the following modules from the checkout. Their default output directories are under `build/test-batteries/`.

~~~console
python -m scripts.test_batteries.run_gigantic_battery
python -m scripts.test_batteries.run_torture_battery
python -m scripts.test_batteries.stress_test_gen
~~~

The first two commands read the tracked fixtures. The third generates synthetic measurement fixtures for inspection in its output directory.

## 6. Catalog Migration Evidence

The paired migration organized the original 626 production ranges under their manufacturer and model directories. The integrated catalog now contains **1,244 CSV and INI pairs** across **137 manufacturers** (including official-source-verified extensions for `Smappee/Infinity`, `Fronius/SmartMeter_TS`, `Eastron/SDM630_Modbus_V2`, `Shelly/Pro_3EM`, `KEBA/KeContact_P30`, and `Sigenergy/SigenStor_Plant_ESS`). It retains published historical variants under separate ranges with their original filenames and Git provenance.

`python scripts/validate_production.py` accepted all **1,244** production pairs (strict Apollo 5-Pillar + CRLF + paired WebdynSun `.ini` + `sources/README.md`) and returned exit code 0. For full source provenance across all 137 manufacturers, see [Manufacturers Sources Catalog](MANUFACTURERS_SOURCES_CATALOG.md) and [Production Sources](../production/SOURCES.md). Review overlap warnings, source applicability and consumer acceptance alongside this structural result. The audit ledger records the scope and outstanding cross-catalog discrepancies. [Audit ledger](audit/WORKSPACE_AUDIT_2026-12-03.md)
