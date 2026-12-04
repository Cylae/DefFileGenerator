# Growatt - Legacy_125kw Sources

Source documentation and traceability manifest for **Growatt / Legacy_125kw**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Growatt_125kw.csv` | `WebdynSun/INV_Growatt_125kw.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Growatt_125kw.ini` | `WebdynSun` | `v1.0.0` | 156 | `5fbed13bf670a602` |
| `WebdynSunPM/INV_Growatt_125kw.csv` | `WebdynSunPM` | `v1.0.0` | 156 | `0d1c5b29e7dd3181` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Growatt_125kw.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Growatt_125kw.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Growatt/125kw/INV_Growatt_125kw.csv`
- INI source path `production/Growatt/125kw/INV_Growatt_125kw.ini`
- Git CSV blob SHA-256 `24d1fd844f22b28cc41c150dd424d1f5ba1b6f0d78c9b2f6bd9bc23f56a73a4f`
- Git INI blob SHA-256 `e2dd7ac3bb21ff4b006d8a796f4d5242cbc29db3c724a2280a432e16488afdde`
