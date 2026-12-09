---
name: deffilegen-domain-standards
description: Authoritative WebdynSunPM 11-column CSV schema, WebdynSun Classic .ini format, valid Modbus FCs/data types/addressing bounds, canonical SunPM tags, SunSpec relevance gating/slicing, and the 5 Apollo Pillars checklist.
---

# DefFileGenerator Domain & Protocol Standards

All invariants below are enforced by `DefFileGenerator/def_gen.py`, `DefFileGenerator/production_governor.py`, `DefFileGenerator/webdynsun_ini.py`, `DefFileGenerator/knowledge_miner.py`, and `DefFileGenerator/sunspec/`.

- **Trigger**: Generating, editing, normalizing, or auditing any WebdynSunPM `.csv`, WebdynSun Classic `.ini`, SunPM tag, or SunSpec profile.
- **Inputs**: Extracted register records, manufacturer/model/category metadata, and target profile (`WebdynSunPM` vs `WebdynSun Classic` vs `SunSpec`).
- **Expected Result**: Strict UTF-8 without BOM, CRLF (`\r\n`), 11-column `;`-delimited CSV (`Modbus;...`) or valid `.ini` tables passing `verify_file_pillars()` and `verify_webdynsun_ini()`.
- **Failure Recovery**: On Pillar/INI errors, inspect the offending row/field via `Generator().validate_csv_detailed(..., strict=True)` or `verify_webdynsun_ini()`, fix the upstream normalizer/exporter rather than relaxing validators, and preserve existing valid output via `staged_text_output()`.

---

## 1. WebdynSunPM 11-Column CSV Schema

- **Delimiter**: Semicolon (`;`)
- **Encoding**: Strict **UTF-8 without BOM** (reject `\xef\xbb\xbf`)
- **Line Endings**: Strict **CRLF (`\r\n`)** for all physical WebdynSunPM definitions
- **Production Naming (`production/`)**: `<PREFIX>_<Manufacturer>_<Model>.csv`
  - Allowed `<PREFIX>`: `INV` (`Inverter`), `MET` (`Meter`), `SEN` (`Sensor`), `BAT` (`Battery`), `COM` (`Logger`), `OTH` (`Other`/`Io`/`Display`).
  - Forbidden: double underscores `__`, leading/trailing `_` on model, artifact suffixes (`_2.csv`, `_Test.csv`, `_draft.csv`, `_wip.csv`, `_old.csv`, `_copy.csv`).
- **Production layout** uses `production/<Manufacturer>/<Category>/<Range>/WebdynSunPM/<file>.csv`, with a same-stem INI in the range's `WebdynSun/` directory. Each manufacturer, category, and range has a README. Keep `VERSIONS.json` in the range and the source originals in `sources/`. Run `python scripts/validate_production.py --check-layout` to verify the complete catalog.

### Header Row (Row 1 — 11 Columns)
```text
Modbus;<Category>;<Manufacturer>;<Model>;<ForcedWrite>;;;;;;
```
- Column 0 **must** be `Modbus` (`ModbusRTU`, `ModbusTCP`, `modbus_rtu`, `modbus_tcp` are deprecated and rejected by `verify_file_pillars`).
- Columns 5–10 in the header row are empty strings (`;;;;;;`).

### Data Rows (11 Columns)
```text
Index;Info1;Info2;Info3;Info4;Name;Tag;CoefA;CoefB;Unit;Action
```

| Col | Field | Rules & Bounds |
|---|---|---|
| 0 | `Index` | Strictly sequential `1..N` (`row[0] == str(idx)`). |
| 1 | `Info1` | Modbus Function Code: strictly `1` (Coil), `2` (Discrete Input), `3` (Holding Register), `4` (Input Register). |
| 2 | `Info2` | Base decimal address `0..65535`, with `start_addr + reg_count - 1 <= 65535`. Compound forms: `<addr>_<len>` (`STRING`/`RAW`), `<addr>_<startbit>_<bitlen>` (`BITS` with `startbit >= 0`, `bitlen > 0`, `startbit + bitlen <= 16`), `<addr>_[0\|1]` (`U8`/`I8`). |
| 3 | `Info3` | Validated by `Generator.validate_type()`: `U8`, `I8`, `U16`, `I16`, `U32`, `I32`, `U64`, `I64`, `F32`, `F64` (with optional `_W`, `_B`, `_WB` swap suffixes), plus `BITS`, `STRING`, `STR<N>` (`N > 0`), `RAW` (even byte len), `IP`, `IPV6`, `MAC`. |
| 4 | `Info4` | Optional parameter / reserved field (often empty). |
| 5 | `Name` | Sanitized human description (no `;`, `\r`, `\n`, or unescaped formula prefixes). |
| 6 | `Tag` | Canonical SunPM tag (optional on non-standard registers, never duplicated for unique physical tags). |
| 7 | `CoefA` | Finite float multiplier (e.g. `1.0`, `0.1`, `0.001`). |
| 8 | `CoefB` | Finite float additive offset (e.g. `0.0`, `-40.0`). |
| 9 | `Unit` | Engineering unit (`W`, `kW`, `V`, `A`, `Hz`, `kWh`, `degC`/`°C`, `%`, etc.). |
| 10 | `Action` | `production_governor.VALID_ACTIONS` (`0..12`); core WebdynSunPM operational codes: `4` (Telemetry Read), `9` (Status/Alarm), `1` (Command/Write), `10` (Constant), `0` (Reserved), `2` (1-min periodic), `8` (Parameter/Alarm on change). |

### Register Word Counts (`Generator.get_register_count`)
- **1 word (16-bit)**: `U8`, `I8`, `U16`, `I16`, `BITS` (plus `_W`/`_B`/`_WB` variants)
- **2 words (32-bit)**: `U32`, `I32`, `F32`, `IP`
- **3 words (48-bit)**: `MAC`
- **4 words (64-bit)**: `U64`, `I64`, `F64`
- **8 words (128-bit)**: `IPV6`
- **Variable**: `STRING`, `STR<N>`, `RAW` -> `ceil(byte_length / 2)` (`(byte_len + 1) // 2`; `RAW` requires even `byte_len`).

---

## 2. WebdynSun Classic `.ini` Format (`DefFileGenerator/webdynsun_ini.py`)

Every production `.csv` requires a companion `.ini` file verified by `verify_webdynsun_ini()` (`scripts/validate_production.py`):
- **Encoding / EOL**: Strict UTF-8 without BOM, CRLF line endings.
- **`Modbus_RequestsTables={...}`** (10 `;`-separated fields):
  `reqIndex;reqName;reqReadFctCode;reqWriteFctCode;reqStartRegister;reqNbRegisters;reqEnableReading;reqEnableWriting;reqOption1;reqOption2`
  - Contiguous reads are packed up to `MAX_WEBDYNSUN_READ_REGS = 32` (validator allows `1..125`), `reqStartRegister` in `0..65535`, `reqReadFctCode` in `{0, 1, 2, 3, 4}`.
- **`Modbus_VariablesTables={...}`** (12 `;`-separated fields):
  `varIndex;varReqIndex;varName;varType;varSigned;varPosition;varOption1;varOption2;coeffA;coeffB;unit;varAction`
  - `varType` in `1..10`, `varSigned` in `{1 (signed), 2 (unsigned)}`, `varPosition >= 1`, `varAction` in `{0, 1, 2, 4, 8}`.

---

## 3. Canonical SunPM Tags (`DefFileGenerator/knowledge_miner.py`)

Use `normalize_tag_to_sunpm()` and `is_canonical_sunpm_tag()`. Never emit legacy aliases (`RealPower`, `EnergyTotal`, `CosPhi`, `GridFrequency`, `NominalPower`) in new definitions:

- **Power & Energy**: `P_AC`, `P_AC_1..3`, `Q_AC`, `Q_AC_1..3`, `S_AC`, `S_AC_1..3`, `P_DC`, `E_TOT`, `E_DAY`, `E_EXP`, `E_IMP`, `P_RATED`, `Q_RATED`
- **Grid & DC**: `U_AC`, `U_AC_1..3`, `U_AC_L1L2`, `U_AC_L2L3`, `U_AC_L3L1`, `I_AC`, `I_AC_1..3`, `FREQ`, `PF`, `U_DC`, `I_DC`, `U_DC_MPPT_<i>`, `I_DC_MPPT_<i>`, `P_DC_MPPT_<i>`, `U_DC_STRING_<i>`, `I_DC_STRING_<i>`
- **Identity & Diagnostics**: `MANUFACTURER`, `MODEL`, `SERIAL`, `UNIT_ID`, `STATE`, `STATE_<i>`, `ALARM_<i>`, `FAULT_CODE`, `TEMP_INT`, `R_ISO`
- **Commands**: `CMD_ON`, `CMD_OFF`, `CMD_P_AC_SET_PERCENT`, `CMD_P_AC_SET_ABS`, `CMD_P_ENA`, `CMD_Q_PERCENT`, `CMD_PF`, `CMD_COMMIT`
- **Unique Single-Instance Tags** (must never appear twice in one CSV): `P_AC`, `Q_AC`, `S_AC`, `P_DC`, `FREQ`, `PF`, `E_TOT`, `E_DAY`, `MODEL`, `SERIAL`.
- **Metrological Guard**: Never assign `E_TOT`/`E_DAY` to instantaneous power (`W`/`kW`), and never assign `PF` to cosine-phi excitation type enums.

---

## 4. SunSpec Relevance Gating & Slicing (`DefFileGenerator/sunspec/`)

- **Relevance Gate (`SunSpecRelevanceEvaluator`)**:
  - Generates ONLY when explicit SunSpec Model IDs (`1`, `101–103`, `120–126`, `160`, `201–204`, `701–714`, `802+`), PICS workbooks, or `SunS` (`0x53756E53`) at Base `40000`/`40001` are confirmed (unless `--sunspec=force`).
  - Cleanly skips marketing-only "SunSpec" mentions, purely proprietary Modbus maps, unimplemented models, or `--sunspec=off`.
- **Architectural Decoupling**:
  - **Legacy Profile**: `1 + 101/102/103 + 120–126 + 160`
  - **DER 700 Profile**: `1 + 701, 702, 704, 714`
  - **Never mix Model 103 and Model 701 in the same definition file.**
  - Partition functional slices (Core vs Storage `124/802` vs Controls `123/704`) and AC topologies (`SinglePhase`, `SplitPhase`, `ThreePhase`).
- **Protocol Exactness**:
  - Chaining: `next_addr = current_addr + 2 + L`; Common Model 1 supports `L=65` (standard) and `L=66` (alignment pad).
  - Filter `pad` and unimplemented points; apply `10^SF` when fixed SF is guaranteed, otherwise keep `CoefA=1.000000` and expose the `sunssf` register.

---

## 5. Apollo 5 Pillars Checklist (Pre-Flight for Any Definition)

1. **Pillar 1 — Encoding**: Strict UTF-8 without BOM (`\xef\xbb\xbf` prohibited).
2. **Pillar 2 — Line Endings**: Strict CRLF (`\r\n`), zero bare LF or corrupted `\r\r\n`.
3. **Pillar 3 — Structure**: Exact 11 `;`-delimited columns on header (`Modbus;...`) and every row.
4. **Pillar 4 — Indexing**: Strictly sequential 1-based `Index` (`1..N`) with valid Modbus bounds (`0..65535`).
5. **Pillar 5 — Semantics & Tags**: Valid Info1 (`1..4`), Info3 types, Actions, and zero duplicate unique SunPM tags.
