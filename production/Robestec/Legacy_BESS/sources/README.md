# Robestec - Legacy_BESS Sources

Source documentation and traceability manifest for **Robestec / Legacy_BESS**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/BAT_Robestec_BESS.csv` | `WebdynSun/BAT_Robestec_BESS.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_Robestec_BESS.ini` | `WebdynSun` | `v1.0.0` | 1723 | `9e2f3ece4633fdcb` |
| `WebdynSunPM/BAT_Robestec_BESS.csv` | `WebdynSunPM` | `v1.0.0` | 1723 | `0fb4b308912424d0` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_Robestec_BESS.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_Robestec_BESS.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Robestec/BESS/BAT_Robestec_BESS.csv`
- INI source path `production/Robestec/BESS/BAT_Robestec_BESS.ini`
- Git CSV blob SHA-256 `a43ec5b05fc2e92cc09001799d12185b7c261123c8fe7e8eeb7128cb5c1b80f2`
- Git INI blob SHA-256 `9bfe739bbbaeae8f566654ff428cb9decccdc55d652f595c28945d4dc3c8ad46`
