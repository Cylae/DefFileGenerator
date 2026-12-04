# SLEnergy - Legacy_GridMeter Sources

Source documentation and traceability manifest for **SLEnergy / Legacy_GridMeter**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/MET_SLEnergy_GridMeter.csv` | `WebdynSun/MET_SLEnergy_GridMeter.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_SLEnergy_GridMeter.ini` | `WebdynSun` | `v1.0.0` | 65 | `0e56cebe85bec19c` |
| `WebdynSunPM/MET_SLEnergy_GridMeter.csv` | `WebdynSunPM` | `v1.0.0` | 65 | `ccf56b2565a49f2d` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_SLEnergy_GridMeter.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_SLEnergy_GridMeter.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SLEnergy/Grid/MET_SLEnergy_GridMeter.csv`
- INI source path `production/SLEnergy/Grid/MET_SLEnergy_GridMeter.ini`
- Git CSV blob SHA-256 `6568198725270e4cedd1b57346f87bc8d51ca0de40c011e86d940d1c43bceafa`
- Git INI blob SHA-256 `8d71ac4d6b16f3adafebc51b3e571e442a1eb296a8d78d6c05fb611d05d3170c`
