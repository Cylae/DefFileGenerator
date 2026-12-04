# Hoymiles - Legacy_METER Sources

Source documentation and traceability manifest for **Hoymiles / Legacy_METER**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/COM_Hoymiles_METER.csv` | `WebdynSun/COM_Hoymiles_METER.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/COM_Hoymiles_METER.ini` | `WebdynSun` | `v1.0.0` | 291 | `b8f95099c5d39441` |
| `WebdynSunPM/COM_Hoymiles_METER.csv` | `WebdynSunPM` | `v1.0.0` | 291 | `3ff1f93650aa0700` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/COM_Hoymiles_METER.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/COM_Hoymiles_METER.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. Register and variable content is unchanged.

- CSV source path `production/Hoymiles/METER/COM_Hoymiles_METER.csv`
- INI source path `production/Hoymiles/METER/COM_Hoymiles_METER.ini`
- Git CSV blob SHA-256 `e31b854c8fb44e4e869a5415425e605fa91ad469bf1ae44a64e42e491a417a34`
- Git INI blob SHA-256 `c8c4f1711dee6b78eada02d7b2b6495508b12052064dbfa42257eab15a2b5177`
