# SLEnergy - Legacy_ConsoMeter Sources

Source documentation and traceability manifest for **SLEnergy / Legacy_ConsoMeter**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/MET_SLEnergy_ConsoMeter.csv` | `WebdynSun/MET_SLEnergy_ConsoMeter.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_SLEnergy_ConsoMeter.ini` | `WebdynSun` | `v1.0.0` | 4 | `d952b73b1ef783a3` |
| `WebdynSunPM/MET_SLEnergy_ConsoMeter.csv` | `WebdynSunPM` | `v1.0.0` | 4 | `257c63a2018153d0` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_SLEnergy_ConsoMeter.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_SLEnergy_ConsoMeter.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SLEnergy/Conso/MET_SLEnergy_ConsoMeter.csv`
- INI source path `production/SLEnergy/Conso/MET_SLEnergy_ConsoMeter.ini`
- Git CSV blob SHA-256 `72a9d380c3f96389a5ae67530b0a3ad7029c81e2d77de520cabd8e6c599fcadf`
- Git INI blob SHA-256 `258adb1474637264518c865b6dcac3d58f3839cefd91caf4e5c5adfe4cfa03d9`
