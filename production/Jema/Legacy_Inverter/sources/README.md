# Jema - Legacy_Inverter Sources

Source documentation and traceability manifest for **Jema / Legacy_Inverter**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Jema_Inverter.csv` | `WebdynSun/INV_Jema_Inverter.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Jema_Inverter.ini` | `WebdynSun` | `v1.0.0` | 57 | `6baf0199216b9d7d` |
| `WebdynSunPM/INV_Jema_Inverter.csv` | `WebdynSunPM` | `v1.0.0` | 57 | `2a8eccc9fb54d809` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Jema_Inverter.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Jema_Inverter.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Jema/Inverter/INV_Jema_Inverter.csv`
- INI source path `production/Jema/Inverter/INV_Jema_Inverter.ini`
- Git CSV blob SHA-256 `656cc31b782df730ec88d7f0cf06b99f14283160f6469b8de42d0295cf808c96`
- Git INI blob SHA-256 `44d3cb183d58583de1e8218bf3929bdee37289b0191612939b13d4a5763375da`
