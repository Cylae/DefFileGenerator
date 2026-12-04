# Growatt - Legacy_PM_5 Sources

Source documentation and traceability manifest for **Growatt / Legacy_PM_5**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Growatt_PM_5.csv` | `WebdynSun/INV_Growatt_PM_5.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Growatt_PM_5.ini` | `WebdynSun` | `v1.0.0` | 203 | `d54e9d7ed6cb1cb3` |
| `WebdynSunPM/INV_Growatt_PM_5.csv` | `WebdynSunPM` | `v1.0.0` | 203 | `40fcc2fa2fb9224b` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Growatt_PM_5.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Growatt_PM_5.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Growatt/PM_5/INV_Growatt_PM_5.csv`
- INI source path `production/Growatt/PM_5/INV_Growatt_PM_5.ini`
- Git CSV blob SHA-256 `fe9c2e889c56dbae859c26e104450ac569feeceee081462fb1fdc3cb9a3c0b54`
- Git INI blob SHA-256 `b5e8fa9e29475ca739e408412d3361f913b602db65b86c607493c5fec1312a41`
