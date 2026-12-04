# Thies - Legacy_CLIMA Sources

Source documentation and traceability manifest for **Thies / Legacy_CLIMA**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/SEN_Thies_CLIMA.csv` | `WebdynSun/SEN_Thies_CLIMA.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/SEN_Thies_CLIMA.ini` | `WebdynSun` | `v1.0.0` | 110 | `7e4a48701de02134` |
| `WebdynSunPM/SEN_Thies_CLIMA.csv` | `WebdynSunPM` | `v1.0.0` | 110 | `dec553341cd9225e` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/SEN_Thies_CLIMA.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/SEN_Thies_CLIMA.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Thies/CLIMA/SEN_Thies_CLIMA.csv`
- INI source path `production/Thies/CLIMA/SEN_Thies_CLIMA.ini`
- Git CSV blob SHA-256 `ad68366265e4c33ae3e7e08a3de4ef1ddccac3a7925dac9e9eaf1e72221b52da`
- Git INI blob SHA-256 `ba74a2188902349d895ba6926d9d0aadc15cafebe11045ddcde944e2421eb04f`
