# KippZonen - KippZonen_DustIQ Sources

Source documentation and traceability manifest for **KippZonen / KippZonen_DustIQ**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `DustIQ_hand-out_V1808.pdf` | 1664336 | `a58ebfbc3020276c45857ceee09d2e5ba48f98d379803bdcfe17cb3333a7bd90` | `WebdynSunPM/SEN_KippZonen_KippZonen_DustIQ_Generic.csv` | `WebdynSun/SEN_KippZonen_KippZonen_DustIQ_Generic.ini` |
| `SmartExplorer_software_manual.pdf` | 3810889 | `3ba8f02905af986fcf79645c47e5ee2c69b149c0e85a01e606a0ac135b56e4e1` | `WebdynSunPM/SEN_KippZonen_KippZonen_DustIQ_Generic.csv` | `WebdynSun/SEN_KippZonen_KippZonen_DustIQ_Generic.ini` |
| `User_manual_DustIQ_0386900_model_201807-01.pdf` | 2562352 | `8423ba0d15c3a4e87fc8144dcc661a8827506ac49156477f4fdc672b33e9ba05` | `WebdynSunPM/SEN_KippZonen_KippZonen_DustIQ_Generic.csv` | `WebdynSun/SEN_KippZonen_KippZonen_DustIQ_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/SEN_KippZonen_KippZonen_DustIQ_Generic.ini` | `WebdynSun` | `v1.0.0` | 19 | `6bcc83b58dcd7e82` |
| `WebdynSunPM/SEN_KippZonen_KippZonen_DustIQ_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 19 | `a819dd4df3a9bdde` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/SEN_KippZonen_KippZonen_DustIQ_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/SEN_KippZonen_KippZonen_DustIQ_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `DustIQ_hand-out_V1808.pdf` | 1664336 | `a58ebfbc3020276c45857ceee09d2e5ba48f98d379803bdcfe17cb3333a7bd90` |
| `SmartExplorer_software_manual.pdf` | 3810889 | `3ba8f02905af986fcf79645c47e5ee2c69b149c0e85a01e606a0ac135b56e4e1` |
| `User_manual_DustIQ_0386900_model_201807-01.pdf` | 2562352 | `8423ba0d15c3a4e87fc8144dcc661a8827506ac49156477f4fdc672b33e9ba05` |

## Technical Documentation, Wiring & Modbus Parameters

- **Equipment Scope**: Optical PV panel soiling monitor (light loss %, soiling ratio, 2 optical sensors, aligned with IEC 61724-1:2017). Allow 5-10 minutes stabilization after power-up.
- **Protocol & Factory Settings**: Modbus RTU (isolated 2-wire RS-485 half-duplex), 19200 baud, 8E1, default slave address 1 (configurable via **DustExplorer**).
- **Wiring**: 5..30 VDC (12 VDC recommended), RS-485 B (+) Yellow, RS-485 A (-) Grey, Common/Ground Blue/Black, Shield to Earth.
- **Full Ecosystem Guide**: See [KIPP_ZONEN_ECOSYSTEM_GUIDE.md](../../../../docs/KIPP_ZONEN_ECOSYSTEM_GUIDE.md).
