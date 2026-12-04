# SMA - Legacy_INV_SMA_SC2xxx Sources

Source documentation and traceability manifest for **SMA / Legacy_INV_SMA_SC2xxx**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/INV_SMA_SC2xxx.csv` | `WebdynSun/INV_SMA_SC2xxx.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_SMA_SC2xxx.ini` | `WebdynSun` | `v1.0.0` | 55 | `3c2087d7a851b666` |
| `WebdynSunPM/INV_SMA_SC2xxx.csv` | `WebdynSunPM` | `v1.0.0` | 59 | `3b7910d74b84e0aa` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_SMA_SC2xxx.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_SMA_SC2xxx.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

## Model Profile Provenance

Restored from Git commit 8291c163e4c55049fa7539f8b5e28dddbbb69b7c.

- WebdynSunPM profile production/SMA/SC2xxx/INV_SMA_SC2xxx.csv
- WebdynSun profile production/SMA/SC2xxx/INV_SMA_SC2xxx.ini

This model profile is distributed alongside the consolidated SMA ranges.

The WebdynSunPM row at register 30955 retains the transformer temperature measurement and clears its incorrect battery-state tag.

- Original Git CSV blob SHA-256 `9062404e5b7abaf98c89045a41e52623d9f62d9a54bb2d5ba5622261d1c6ad4c`
- Original Git INI blob SHA-256 `6f1fe9a3d610880805dfacb25334980c94a72b22653601f5c267a2f46c2a45de`
