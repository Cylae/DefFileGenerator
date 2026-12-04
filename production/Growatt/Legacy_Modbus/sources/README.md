# Growatt - Legacy_Modbus Sources

Source documentation and traceability manifest for **Growatt / Legacy_Modbus**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Growatt_Modbus.csv` | `WebdynSun/INV_Growatt_Modbus.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Growatt_Modbus.ini` | `WebdynSun` | `v1.0.0` | 25 | `6055d1127c66f3ac` |
| `WebdynSunPM/INV_Growatt_Modbus.csv` | `WebdynSunPM` | `v1.0.0` | 25 | `2afff5647f53ecac` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Growatt_Modbus.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Growatt_Modbus.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Growatt/Modbus/INV_Growatt_Modbus.csv`
- INI source path `production/Growatt/Modbus/INV_Growatt_Modbus.ini`
- Git CSV blob SHA-256 `f49d7875866136dd74a4109327a726e1d91c3e4a944cc497a5c961d043da44ac`
- Git INI blob SHA-256 `887223fad8bef9ddf7c3a9b42ad5ce6f66dd58074497aef0bac1b49c6aa3084d`
