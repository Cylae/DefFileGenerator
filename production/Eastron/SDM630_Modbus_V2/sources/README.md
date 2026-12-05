# Eastron - SDM630_Modbus_V2 Sources

Source documentation and traceability manifest for **Eastron / SDM630_Modbus_V2**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv` | `WebdynSun/MET_Eastron_SDM630_Modbus_V2_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_Eastron_SDM630_Modbus_V2_Generic.ini` | `WebdynSun` | `v1.0.0` | 37 | `f0ca2753711d76f9` |
| `WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 37 | `ae378d6baa43dacb` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_Eastron_SDM630_Modbus_V2_Generic.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

# Provenance & Wiring Notes — Eastron SDM630-Modbus V2 / SDM630MCT

- **Official Reference**: *Eastron SDM630-Modbus V2 / SDM630MCT Smart Meter Modbus Protocol* (`https://www.eastroneurope.com`).
- **Physical Wiring**: RS-485 2-wire half-duplex (`Pin 14 = A+`, `Pin 13 = B-`, `Pin 12 = GND` on SDM630MCT; `B-/A+/G` on SDM630-Modbus DIN).
- **UART Parameters**: Factory default `9600 bps, 8N1, Slave ID 1` (configurable `2400..38400 bps`, front-panel setup password `1000`).
- **Protocol Rule**: All measurement registers are **Input Registers (`FC 04`)**, IEEE 754 `Float32` Big-Endian (`ABCD`), occupying 2 registers per value (always poll even register counts).
