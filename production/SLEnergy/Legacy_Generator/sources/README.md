# SLEnergy - Legacy_Generator Sources

Source documentation and traceability manifest for **SLEnergy / Legacy_Generator**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/BAT_SLEnergy_Generator.csv` | `WebdynSun/BAT_SLEnergy_Generator.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_SLEnergy_Generator.ini` | `WebdynSun` | `v1.0.0` | 16 | `a5838e24051dd81f` |
| `WebdynSunPM/BAT_SLEnergy_Generator.csv` | `WebdynSunPM` | `v1.0.0` | 16 | `e5529ecd9964a8e6` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_SLEnergy_Generator.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_SLEnergy_Generator.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/SLEnergy/Generator/BAT_SLEnergy_Generator.csv`
- INI source path `production/SLEnergy/Generator/BAT_SLEnergy_Generator.ini`
- Git CSV blob SHA-256 `ad317adb3d8c1feaa4f20c62793f5a788d2310a7fcfe395ec0cc1a9b08bae923`
- Git INI blob SHA-256 `903862a6cac88632685404e76571ac646ee6a249d49586a39698d40576f867ae`
