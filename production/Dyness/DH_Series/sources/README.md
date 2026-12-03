# Dyness - DH_Series Sources

Source documentation and traceability manifest for **Dyness / DH_Series**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx` | 161149 | `9055623d77daec8d2904d5b9385198f62e49d977b1ddb29b6c897f3049fd4b43` | `WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv` | `WebdynSun/BAT_Dyness_DH_Series_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_Dyness_DH_Series_Generic.ini` | `WebdynSun` | `v1.0.0` | 1024 | `3adfdd1fa04d5bcc` |
| `WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 1024 | `cdae66758fed200d` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_Dyness_DH_Series_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx` | 161149 | `9055623d77daec8d2904d5b9385198f62e49d977b1ddb29b6c897f3049fd4b43` |

## Technical Documentation & Modbus Parameters

- **Protocol & Scope**: Modbus RTU / TCP (FC 03 Holding, FC 04 Input), generated from `Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx` via `DefFileGenerator/dyness_generator.py`.
- **Hardware Models Covered**: Liquid-cooled `DH200Y` (232 kWh, 260 cells, 80 temperature probes) and air-cooled `DH200F` / `DH100F` (215 / 100 kWh, 240 cells, 60 temps), unified in `BAT_Dyness_DH_Series_Generic.{csv,ini}` (1,024 registers).
- **Subsystems**: EMS/PCS active & reactive control (`700..715`), BMS rack & cell voltages (`0.001 V`) and temperatures (`-40.0 degC` physical offset), liquid cooling / HVAC loop, DCDC modules, and fire protection telemetry.
