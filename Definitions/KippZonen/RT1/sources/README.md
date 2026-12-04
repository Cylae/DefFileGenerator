# KippZonen - RT1 Sources

Source documentation and traceability manifest for **KippZonen / RT1**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Capture.PNG` | 19451 | `8220e27042502792403665434ffcab7a36e5ad2caf7c16f27779dc5305a36511` | `WebdynSunPM/SEN_KippZonen_RT1_Generic.csv` | `WebdynSun/SEN_KippZonen_RT1_Generic.ini` |
| `KippZonen_Manual_RT1.pdf` | 5096861 | `5fc7914f2981881a0dbdc37bdccd9ec7027dcc10f33461cfe5cb06f6f3ac7200` | `WebdynSunPM/SEN_KippZonen_RT1_Generic.csv` | `WebdynSun/SEN_KippZonen_RT1_Generic.ini` |
| `SmartExplorer_software_manual.pdf` | 3810889 | `3ba8f02905af986fcf79645c47e5ee2c69b149c0e85a01e606a0ac135b56e4e1` | `WebdynSunPM/SEN_KippZonen_RT1_Generic.csv` | `WebdynSun/SEN_KippZonen_RT1_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/SEN_KippZonen_RT1_Generic.ini` | `WebdynSun` | `v1.0.1` | 15 | `ea352bda3d687419` |
| `WebdynSunPM/SEN_KippZonen_RT1_Generic.csv` | `WebdynSunPM` | `v1.0.1` | 15 | `7b435d11b8eb04bd` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/SEN_KippZonen_RT1_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/SEN_KippZonen_RT1_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `Capture.PNG` | 19451 | `8220e27042502792403665434ffcab7a36e5ad2caf7c16f27779dc5305a36511` |
| `KippZonen_Manual_RT1.pdf` | 5096861 | `5fc7914f2981881a0dbdc37bdccd9ec7027dcc10f33461cfe5cb06f6f3ac7200` |
| `SmartExplorer_software_manual.pdf` | 3810889 | `3ba8f02905af986fcf79645c47e5ee2c69b149c0e85a01e606a0ac135b56e4e1` |

## Technical Documentation, Wiring & Modbus Parameters

- **Equipment Scope**: Rooftop PV Reference Cell (0..2000 W/m2) + external **10 kOhm NTC** back-of-module temperature sensor (-40..+100 degC, +-1 degC, 2-pin plug, 5 m cable).
- **Protocol & Factory Settings**: Modbus RTU (RS-485 2-wire), 19200 baud, 8E1, default slave address 1 (configurable via **SmartExplorer**).
- **Termination**: 120 Ohm (or 150 Ohm) across B (+) and A (-) plus 650..850 Ohm pull-up/pull-down bias resistors if required (KippZonen_Manual_RT1.pdf, Section 3.13).
- **5-Wire Host Cable Pinout**:
  - **White**: Power + (5..30 VDC, 12 VDC recommended, 60 mW max; legacy yellow-cable lots use **Red** V+)
  - **Black**: Power GND
  - **Yellow**: Modbus RS-485 B / + (RX+)
  - **Grey**: Modbus RS-485 A / - (RX-)
  - **Green**: Modbus Common / Ground
  - **Shield**: Housing / Earth ground
- **Key Input Registers (FC 4)**: 6 (Sensor1, W/m2), 9 (PanelTemp, 0.1 Deg.Celsius), 10 (VSupply, 0.1 V), 26 (IO_ERROR_CODE).
- **Full Ecosystem Guide**: See [KIPP_ZONEN_ECOSYSTEM_GUIDE.md](../../../../docs/KIPP_ZONEN_ECOSYSTEM_GUIDE.md).
