# Fronius - Legacy_Card Sources

Source documentation and traceability manifest for **Fronius / Legacy_Card**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/SEN_Fronius_Card.csv` | `WebdynSun/SEN_Fronius_Card.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/SEN_Fronius_Card.ini` | `WebdynSun` | `v1.0.0` | 54 | `5d7c49b51f642447` |
| `WebdynSunPM/SEN_Fronius_Card.csv` | `WebdynSunPM` | `v1.0.0` | 54 | `dfec8d14a2d361e9` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/SEN_Fronius_Card.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/SEN_Fronius_Card.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Fronius/Card/SEN_Fronius_Card.csv`
- INI source path `production/Fronius/Card/SEN_Fronius_Card.ini`
- Git CSV blob SHA-256 `355842da28ab07003ed964797c2eb31bb1423c74dfc98d032ea08da7880d055c`
- Git INI blob SHA-256 `7f7645ea39d0515d5e0cab28ee6b69d6697cd224ab5acfc2b10e4ae62e55e3a6`
