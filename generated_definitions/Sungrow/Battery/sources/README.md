# Sungrow - Battery Sources

Source documentation and traceability manifest for **Sungrow / Battery**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Sungrow_Battery_Generic.csv` | `WebdynSun/INV_Sungrow_Battery_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Sungrow_Battery_Generic.ini` | `WebdynSun` | `v1.0.1` | 172 | `ccbe12add11c463f` |
| `WebdynSunPM/INV_Sungrow_Battery_Generic.csv` | `WebdynSunPM` | `v1.0.1` | 172 | `6b9a7dee042208fd` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Sungrow_Battery_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Sungrow_Battery_Generic.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Production mirror

Mirrors the released pair `production/Sungrow/Battery/WebdynSunPM/INV_Sungrow_Battery_Generic.csv` and `production/Sungrow/Battery/WebdynSun/INV_Sungrow_Battery_Generic.ini` byte for byte.
The previous map is under `generated_definitions/Sungrow/Legacy_INV_Sungrow_Battery_Generic_BeforePromotion`.
