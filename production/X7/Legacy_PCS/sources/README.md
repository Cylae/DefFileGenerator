# X7 - Legacy_PCS Sources

Source documentation and traceability manifest for **X7 / Legacy_PCS**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_X7_PCS.csv` | `WebdynSun/INV_X7_PCS.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_X7_PCS.ini` | `WebdynSun` | `v1.0.0` | 127 | `7bafebd1ecbdd97b` |
| `WebdynSunPM/INV_X7_PCS.csv` | `WebdynSunPM` | `v1.0.0` | 127 | `b85de7198b1ae4d5` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_X7_PCS.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_X7_PCS.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/X7/PCS/INV_X7_PCS.csv`
- INI source path `production/X7/PCS/INV_X7_PCS.ini`
- Git CSV blob SHA-256 `52daece0ef75ce5f37305a6904ab82f6f71b43c86e26a11cfb8a0945c0aa8272`
- Git INI blob SHA-256 `e9dacea89a656c102e2820df1ad7d4fccf317d5e27d8a6a7c49a0c1d736ae6f3`
