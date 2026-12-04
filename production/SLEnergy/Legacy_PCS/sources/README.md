# SLEnergy - Legacy_PCS Sources

Source documentation and traceability manifest for **SLEnergy / Legacy_PCS**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/BAT_SLEnergy_PCS.csv` | `WebdynSun/BAT_SLEnergy_PCS.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_SLEnergy_PCS.ini` | `WebdynSun` | `v1.0.0` | 683 | `62d73e51465d7bb5` |
| `WebdynSunPM/BAT_SLEnergy_PCS.csv` | `WebdynSunPM` | `v1.0.0` | 683 | `87b57a8920b91c96` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_SLEnergy_PCS.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_SLEnergy_PCS.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SLEnergy/PCS/BAT_SLEnergy_PCS.csv`
- INI source path `production/SLEnergy/PCS/BAT_SLEnergy_PCS.ini`
- Git CSV blob SHA-256 `f1b5db44e225a219a4fe30ce4d20ad7f5e8c677a23c245ce49ec95773e3ecebd`
- Git INI blob SHA-256 `de3e711b74fa0df157cf5fc2fe7189264913d24409171f2749b212e09ea2f53b`
