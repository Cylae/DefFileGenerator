# KEBA - KeContact_P30 Sources

Source documentation and traceability manifest for **KEBA / KeContact_P30**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Webdyn Manufacturer Baseline / SunSpec Profile` | - | - | `WebdynSunPM/OTH_KEBA_KeContact_P30_Generic.csv` | `WebdynSun/OTH_KEBA_KeContact_P30_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/OTH_KEBA_KeContact_P30_Generic.ini` | `WebdynSun` | `v1.0.0` | 27 | `51bac1b2c5345457` |
| `WebdynSunPM/OTH_KEBA_KeContact_P30_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 27 | `b1efc7cb899c3289` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/OTH_KEBA_KeContact_P30_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/OTH_KEBA_KeContact_P30_Generic.ini`

## Source Documents

Derived from the validated Webdyn manufacturer definition baseline / SunSpec model profile.
No separate standalone PDF/XLSX manual file was bundled in local `sources/` for this legacy model.

# Provenance & Wiring Notes — KEBA KeContact P30 (c-series / x-series EVSE)

- **Official Reference**: *KEBA KeContact P30 Modbus TCP Programmer's Guide* (`https://www.keba.com`).
- **Network Interface**: Ethernet `RJ45` on WebdynSunPM `LAN1` OT VLAN, **Modbus TCP Port `502`**, **Unit ID `255`**.
- **Hardware Commissioning Prerequisite**: Set internal DIP switch **`DSW1.3 = ON`** and reboot via service button `T1` to enable Modbus TCP (mutually exclusive with legacy UDP mode).
- **Polling Rule**: Keep polling interval `> 0.5 s` to avoid overloading the wallbox MCU. Writable control registers `5004..5020` use `FC 06` (`U16`).
