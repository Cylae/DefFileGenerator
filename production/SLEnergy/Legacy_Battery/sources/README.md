# SLEnergy - Legacy_Battery Sources

Source documentation and traceability manifest for **SLEnergy / Legacy_Battery**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/BAT_SLEnergy_Battery.csv` | `WebdynSun/BAT_SLEnergy_Battery.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_SLEnergy_Battery.ini` | `WebdynSun` | `v1.0.0` | 188 | `3f0d0f54c987ee12` |
| `WebdynSunPM/BAT_SLEnergy_Battery.csv` | `WebdynSunPM` | `v1.0.0` | 188 | `13f557b93a99953e` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_SLEnergy_Battery.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_SLEnergy_Battery.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SLEnergy/Battery/BAT_SLEnergy_Battery.csv`
- INI source path `production/SLEnergy/Battery/BAT_SLEnergy_Battery.ini`
- Git CSV blob SHA-256 `c5b52852bd0be7afcc2edd13557aaf98afae8273c3562fd02343959c9019d4d0`
- Git INI blob SHA-256 `f62cd482037222d3fa8efa9cca473d3f7f42b35e35d2e0c700c1e1773aac0be2`
