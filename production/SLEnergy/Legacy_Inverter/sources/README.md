# SLEnergy - Legacy_Inverter Sources

Source documentation and traceability manifest for **SLEnergy / Legacy_Inverter**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_SLEnergy_Inverter.csv` | `WebdynSun/INV_SLEnergy_Inverter.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_SLEnergy_Inverter.ini` | `WebdynSun` | `v1.0.0` | 263 | `0efd4802d61d9f48` |
| `WebdynSunPM/INV_SLEnergy_Inverter.csv` | `WebdynSunPM` | `v1.0.0` | 263 | `8398e95988827567` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_SLEnergy_Inverter.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_SLEnergy_Inverter.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SLEnergy/Inverter/INV_SLEnergy_Inverter.csv`
- INI source path `production/SLEnergy/Inverter/INV_SLEnergy_Inverter.ini`
- Git CSV blob SHA-256 `1065624ac0271693236daafc17ed12b93f275cba2436e06164f30604d07659ca`
- Git INI blob SHA-256 `bb834a5a8c60661a5243883f93b1c2a8deb51cf61085876b0ac6b4077b9e5805`
