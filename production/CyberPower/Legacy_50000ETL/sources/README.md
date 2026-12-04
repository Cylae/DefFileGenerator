# CyberPower - Legacy_50000ETL Sources

Source documentation and traceability manifest for **CyberPower / Legacy_50000ETL**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Cyberpower_50000ETL.csv` | `WebdynSun/INV_Cyberpower_50000ETL.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Cyberpower_50000ETL.ini` | `WebdynSun` | `v1.0.0` | 80 | `2a366689286186c6` |
| `WebdynSunPM/INV_Cyberpower_50000ETL.csv` | `WebdynSunPM` | `v1.0.0` | 80 | `af88122d4f41f6d4` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Cyberpower_50000ETL.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Cyberpower_50000ETL.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/CyberPower/50000ETL/INV_Cyberpower_50000ETL.csv`
- INI source path `production/CyberPower/50000ETL/INV_Cyberpower_50000ETL.ini`
- Git CSV blob SHA-256 `727a14b24ca3e69d7a38346b175c09fda97f79448bc1e90eee62d02f61413b87`
- Git INI blob SHA-256 `acaefdb17188b64be61563d883ae94dd8ddfbf79d8eb94a7825648047678dc3d`
