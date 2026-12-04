# SLEnergy - Legacy_DG Sources

Source documentation and traceability manifest for **SLEnergy / Legacy_DG**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_SLEnergy_DG.csv` | `WebdynSun/INV_SLEnergy_DG.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_SLEnergy_DG.ini` | `WebdynSun` | `v1.0.0` | 615 | `3bacc1dc44a3f9f5` |
| `WebdynSunPM/INV_SLEnergy_DG.csv` | `WebdynSunPM` | `v1.0.0` | 615 | `63fb2a71d80b8417` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_SLEnergy_DG.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_SLEnergy_DG.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SLEnergy/DG/INV_SLEnergy_DG.csv`
- INI source path `production/SLEnergy/DG/INV_SLEnergy_DG.ini`
- Git CSV blob SHA-256 `80f27f609912076969db2bd4dc20fab880b19ac9384ecefe939936b236da2ba0`
- Git INI blob SHA-256 `66393e0f3d1a384f4935f6287d409ffcfca1c49e0cbbb7c8ee131bc9aa49812c`
