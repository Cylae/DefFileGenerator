# ABB - Legacy_M4M Sources

Source documentation and traceability manifest for **ABB / Legacy_M4M**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/MET_ABB_M4M.csv` | `WebdynSun/MET_ABB_M4M.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_ABB_M4M.ini` | `WebdynSun` | `v1.0.0` | 298 | `9b0b2f71347c5194` |
| `WebdynSunPM/MET_ABB_M4M.csv` | `WebdynSunPM` | `v1.0.0` | 298 | `cf37bb92a0d2b8ce` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_ABB_M4M.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_ABB_M4M.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/ABB/M4M/MET_ABB_M4M.csv`
- INI source path `production/ABB/M4M/MET_ABB_M4M.ini`
- Git CSV blob SHA-256 `46ae7e95410c46d5f94d5b0041cadffa61666c7691ac6668db547eb9fd570392`
- Git INI blob SHA-256 `37282f2bdb3824b5deff07d90520b8e2feba85b4ac0b5cac1ae4c7ae3f1b9f3c`
