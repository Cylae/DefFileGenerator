# Solis - Legacy_Inverter Sources

Source documentation and traceability manifest for **Solis / Legacy_Inverter**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Solis_Inverter.csv` | `WebdynSun/INV_Solis_Inverter.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Solis_Inverter.ini` | `WebdynSun` | `v1.0.0` | 93 | `dc59f7b9d65bc065` |
| `WebdynSunPM/INV_Solis_Inverter.csv` | `WebdynSunPM` | `v1.0.0` | 93 | `e49c1637c8c0337b` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Solis_Inverter.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Solis_Inverter.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Solis/Inverter_Standard/INV_Solis_Inverter.csv`
- INI source path `production/Solis/Inverter_Standard/INV_Solis_Inverter.ini`
- Git CSV blob SHA-256 `d49d95c88f85c785365940e0cb3fd0adafd8941eda57783eee9e60f14d5c770a`
- Git INI blob SHA-256 `97508d851b39a20e0917e6c62edc37e59498b51c09686182b70500168411d990`
