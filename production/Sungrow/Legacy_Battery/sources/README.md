# Sungrow - Legacy_Battery Sources

Source documentation and traceability manifest for **Sungrow / Legacy_Battery**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/BAT_Sungrow_Battery.csv` | `WebdynSun/BAT_Sungrow_Battery.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_Sungrow_Battery.ini` | `WebdynSun` | `v1.0.0` | 172 | `050cf446c25a0567` |
| `WebdynSunPM/BAT_Sungrow_Battery.csv` | `WebdynSunPM` | `v1.0.0` | 172 | `af8f832bb9045d54` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_Sungrow_Battery.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_Sungrow_Battery.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Sungrow/Battery/BAT_Sungrow_Battery.csv`
- INI source path `production/Sungrow/Battery/BAT_Sungrow_Battery.ini`
- Git CSV blob SHA-256 `976ee4319bb25cd6771bcfeed8cb399fe0b2b401049efc03a454ad807257379f`
- Git INI blob SHA-256 `d88370472a16128d4d1715d609dc677bf823e9c9841b5da72a3f8c42c3e25368`
