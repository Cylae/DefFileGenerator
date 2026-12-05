# Sigenergy - SigenStor_Plant_ESS Sources

Source documentation and traceability manifest for **Sigenergy / SigenStor_Plant_ESS**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv` | `WebdynSun/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.ini` | `WebdynSun` | `v1.0.0` | 24 | `8ba925c5ca61b66d` |
| `WebdynSunPM/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 24 | `534611250d207dcd` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

# Provenance & Wiring Notes — Sigenergy SigenStor Plant / ESS (Slave ID 247)

- **Official Reference**: *Sigenergy Modbus Protocol EN V2.5–V2.9* (`https://www.sigenergy.com`).
- **Network Interface**: Ethernet `RJ45` on WebdynSunPM `LAN1` OT VLAN, **Modbus TCP Port `502`**, **Plant Slave ID `247`** (enable Modbus TCP Server in Sigen app -> Settings -> System Settings -> Modbus TCP Server Settings).
- **Register Architecture**: Plant-level telemetry uses `FC 04` (`30000..30099`), Plant EMS dispatch commands use `FC 03 / FC 06 / FC 16` (`40000..40099`). Individual inverter telemetry resides at Slave ID `1..N` (`30500+`).
