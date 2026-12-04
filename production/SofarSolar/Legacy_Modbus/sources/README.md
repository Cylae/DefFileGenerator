# SofarSolar - Legacy_Modbus Sources

Source documentation and traceability manifest for **SofarSolar / Legacy_Modbus**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_SofarSolar_Modbus.csv` | `WebdynSun/INV_SofarSolar_Modbus.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_SofarSolar_Modbus.ini` | `WebdynSun` | `v1.0.0` | 425 | `a2017d1d83dc1929` |
| `WebdynSunPM/INV_SofarSolar_Modbus.csv` | `WebdynSunPM` | `v1.0.0` | 435 | `6695a68de9323396` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_SofarSolar_Modbus.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_SofarSolar_Modbus.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SofarSolar/Modbus/INV_SofarSolar_Modbus.csv`
- INI source path `production/SofarSolar/Modbus/INV_SofarSolar_Modbus.ini`
- Git CSV blob SHA-256 `19295ac12603b991544acc11736548eff2b9af414be23f07f50a73e76c4577d0`
- Git INI blob SHA-256 `e16e8fa66d3a99dcbbf2f1f9b31641f53061b1247c5b9f2744cfa7e7f8cfe857`
