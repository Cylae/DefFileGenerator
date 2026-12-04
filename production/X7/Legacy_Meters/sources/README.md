# X7 - Legacy_Meters Sources

Source documentation and traceability manifest for **X7 / Legacy_Meters**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/MET_X7_Meters.csv` | `WebdynSun/MET_X7_Meters.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_X7_Meters.ini` | `WebdynSun` | `v1.0.0` | 66 | `a66729cb020e256a` |
| `WebdynSunPM/MET_X7_Meters.csv` | `WebdynSunPM` | `v1.0.0` | 66 | `6cd9cc212265eab1` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_X7_Meters.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_X7_Meters.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/X7/Meters/MET_X7_Meters.csv`
- INI source path `production/X7/Meters/MET_X7_Meters.ini`
- Git CSV blob SHA-256 `d0702e1091f3f46fc4efa620260f994cd52b5deaf36a6376a69a88a5a3a8479d`
- Git INI blob SHA-256 `f8c22ed44b7920e4169aed43222f68636cc2a5229af9040bea181f4e391a26ab`
