# X7 - Legacy_EMS Sources

Source documentation and traceability manifest for **X7 / Legacy_EMS**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/BAT_X7_EMS.csv` | `WebdynSun/BAT_X7_EMS.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_X7_EMS.ini` | `WebdynSun` | `v1.0.0` | 164 | `343df498a9adc07f` |
| `WebdynSunPM/BAT_X7_EMS.csv` | `WebdynSunPM` | `v1.0.0` | 164 | `f9d41e9d2f15f858` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_X7_EMS.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_X7_EMS.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/X7/EMS/BAT_X7_EMS.csv`
- INI source path `production/X7/EMS/BAT_X7_EMS.ini`
- Git CSV blob SHA-256 `b77fa9d4c34f113ce84e97255f8420270edcbec1254d25e2b77bb18185477f64`
- Git INI blob SHA-256 `4c02bb832409d16416befe2f559c477014c5fffe1492adf8e28559a82f012f2e`
