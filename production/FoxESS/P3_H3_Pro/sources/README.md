# FoxESS - P3_H3_Pro Sources

Source documentation and traceability manifest for **FoxESS / P3_H3_Pro**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf` | 2212603 | `2b1642aa345db58c00206237d051cd6a4098ba234c1333088b89c16378bd4b59` | `WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv` | `WebdynSun/INV_FoxESS_P3_H3_Pro_Generic.ini` |
| `FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf` | 224052 | `88854af0b5861fdf6d810df7321a3b90205a1c667a40ec31f5cbb562480062fb` | `WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv` | `WebdynSun/INV_FoxESS_P3_H3_Pro_Generic.ini` |
| `RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md` | 5396 | `4389c5f1f2d6b4b1715a167fbf0924d05a7c313cefbb7e45d33f26599f672238` | `WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv` | `WebdynSun/INV_FoxESS_P3_H3_Pro_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_FoxESS_P3_H3_Pro_Generic.ini` | `WebdynSun` | `v1.0.5` | 1280 | `27bfbbe1e7dc4039` |
| `WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv` | `WebdynSunPM` | `v1.0.5` | 1280 | `5a3eb1d31e778b9e` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_FoxESS_P3_H3_Pro_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf` | 2212603 | `2b1642aa345db58c00206237d051cd6a4098ba234c1333088b89c16378bd4b59` |
| `FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf` | 224052 | `88854af0b5861fdf6d810df7321a3b90205a1c667a40ec31f5cbb562480062fb` |
| `RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md` | 5396 | `4389c5f1f2d6b4b1715a167fbf0924d05a7c313cefbb7e45d33f26599f672238` |

## Technical Documentation & Unified Architecture

- **Protocol & Access**: Modbus RTU / TCP (FC 03 Holding Registers, FC 06 / FC 16 Writes), documented in `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf`.
- **Consolidated Unified Webdyn Definition (`WebdynSunPM/` & `WebdynSun/`)**:
  - `INV_FoxESS_P3_H3_Pro_Generic.{csv,ini}` (1,280 registers): Single unified definition covering **P3 Pro** & **H3 Pro** inverters, 24 MPPT DC strings, integrated AC meters (`Meter1/CT1`, `Meter2/CT2`), dual HV BMS (`BMS1`/`BMS2` + fault bitfields with `Action=9`), load powers (`39219..39225`), energy counters (`39605..39631`), thermal/`R_ISO` sensors, and `CMD_*` / `Work mode` / `G100` / `MQ` setpoints — 100% aligned with `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf`.
- **Additional Engineering Docs**: See [`docs/FOXESS_RANGE_ARBITRATION.md`](../../../../docs/FOXESS_RANGE_ARBITRATION.md) and [`docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md`](../../../../docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md).
