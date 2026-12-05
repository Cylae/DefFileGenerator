# Shelly - Pro_3EM Sources

Source documentation and traceability manifest for **Shelly / Pro_3EM**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv` | `WebdynSun/MET_Shelly_Pro_3EM_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_Shelly_Pro_3EM_Generic.ini` | `WebdynSun` | `v1.0.0` | 23 | `1b8c8e582252089a` |
| `WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 23 | `433649ced2b6ba7b` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_Shelly_Pro_3EM_Generic.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

# Provenance & Wiring Notes — Shelly Pro 3EM (Modbus TCP)

- **Official Reference**: *Shelly Gen2+ Technical Documentation — EM & EMData Modbus Components* (`https://shelly-api-docs.shelly.cloud`).
- **Network Interface**: Ethernet `RJ45` (or Wi-Fi) via WebdynSunPM `LAN1`, **Modbus TCP Port `502`**, Unit ID `1` (enable Modbus-TCP in Shelly web UI -> Settings -> Modbus).
- **Word Order (CRITICAL)**: Per Shelly official docs, 32-bit `float` and `uint32` values use **word-swapped CDAB** (`low word first`, encoded as `F32_W` / `U32_W`).
- **CT Safety**: Connect split-core CTs (`120 A` or `400 A`) to `IA/IB/IC` matching voltage references `VA/VB/VC` and `N`; verify K->L arrow orientation toward load.
