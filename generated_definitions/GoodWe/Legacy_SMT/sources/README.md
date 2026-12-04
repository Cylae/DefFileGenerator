# GoodWe - Legacy_SMT Sources

Source documentation and traceability manifest for **GoodWe / Legacy_SMT**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_Goodwe_SMT.csv` | `WebdynSun/INV_Goodwe_SMT.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_Goodwe_SMT.ini` | `WebdynSun` | `v1.0.0` | 115 | `65248f692b083fa0` |
| `WebdynSunPM/INV_Goodwe_SMT.csv` | `WebdynSunPM` | `v1.0.0` | 115 | `d25f2d703a620b91` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_Goodwe_SMT.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_Goodwe_SMT.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Historical profile provenance

Recovered the published profile from Git commit `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`. The register and variable content is unchanged.

- CSV source path `production/GoodWe/SMT/INV_Goodwe_SMT.csv`
- INI source path `production/GoodWe/SMT/INV_Goodwe_SMT.ini`
- Git CSV blob SHA-256 `a059a049f58378650610ea4633ff66f3eed901bf3098a22eb8de871431e3087c`
- Git INI blob SHA-256 `fd69018315cbde0ed6b961bd50f644a00f4f6a6904f9694733573b7924db4952`
