# KippZonen - SENSOR_KIPPZONEN Sources

Source documentation and traceability manifest for **KippZonen / SENSOR_KIPPZONEN**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `cablageSMP.PNG` | 50724 | `8483e9863dfe19790431b6905470ed0b09f7ac2078b2c99243c54f73ebca722c` | `WebdynSunPM/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.csv` | `WebdynSun/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.ini` |
| `configModbusSMP.PNG` | 14673 | `43dd7118c058c379f6d3c408970789be4bfb2de0392001d284445ae8b46e9e85` | `WebdynSunPM/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.csv` | `WebdynSun/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.ini` |
| `Smart_Pyranometer_SMP12_-_Communications_Manual_V01-0324.pdf` | 336322 | `0f8bf73fe0bfed680a39960f5b7f626646031dbd7f2b264aabc79067b114ea3e` | `WebdynSunPM/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.csv` | `WebdynSun/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.ini` |
| `SmartExplorer_software_manual.pdf` | 3810889 | `3ba8f02905af986fcf79645c47e5ee2c69b149c0e85a01e606a0ac135b56e4e1` | `WebdynSunPM/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.csv` | `WebdynSun/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.ini` | `WebdynSun` | `v1.0.0` | 53 | `273055cc827a0e75` |
| `WebdynSunPM/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 53 | `3af6f7ac88f1fa38` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/SEN_KippZonen_SENSOR_KIPPZONEN_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `cablageSMP.PNG` | 50724 | `8483e9863dfe19790431b6905470ed0b09f7ac2078b2c99243c54f73ebca722c` |
| `configModbusSMP.PNG` | 14673 | `43dd7118c058c379f6d3c408970789be4bfb2de0392001d284445ae8b46e9e85` |
| `Smart_Pyranometer_SMP12_-_Communications_Manual_V01-0324.pdf` | 336322 | `0f8bf73fe0bfed680a39960f5b7f626646031dbd7f2b264aabc79067b114ea3e` |
| `SmartExplorer_software_manual.pdf` | 3810889 | `3ba8f02905af986fcf79645c47e5ee2c69b149c0e85a01e606a0ac135b56e4e1` |

## Technical Documentation, Wiring & Modbus Parameters

- **Protocol & Factory Settings**: Modbus RTU (RS-485 2-wire), 19200 baud, 8E1 (8 bits, Even parity, 1 stop bit), default slave address 1 (configurable via **SmartExplorer**).
- **Termination**: 120 Ohm across RS-485 B (+) and A (-) at end of bus.
- **8-Wire Cable Pinout** (cablageSMP.PNG):
  - **Pin 7 - White**: Power + (5..30 VDC, 12 VDC recommended)
  - **Pin 8 - Black**: Power GND / RS-485 Common
  - **Pin 4 - Yellow**: Modbus RS-485 B / + (Data +)
  - **Pin 5 - Grey**: Modbus RS-485 A / - (Data -)
  - **Pin 2 - Blue**: Modbus Common / Ground
  - **Pin 3 - Green**: Analog Out (V+ / 4-20 mA (+), SMP-V / SMP-A only)
  - **Pin 6 - Brown**: Analog Ground (V- / 4-20 mA (-), SMP-V / SMP-A only)
  - **Pin 1 - Red**: Not connected
  - **Shield**: Housing / Earth ground (if sensor housing is not already grounded)
- **Key Input Registers (FC 4)**: 1 (MODEL), 5 (IO_SENSOR1_DATA, W/m2, IRR), 8 (IO_BODY_TEMPERATURE, 0.1 degC, TEMP_INT), 26 (IO_ERROR_CODE, ALARM_1), 42 (IO_SERIAL_NUMBER, SERIAL).
- **Full Ecosystem Guide**: See [KIPP_ZONEN_ECOSYSTEM_GUIDE.md](../../../../docs/KIPP_ZONEN_ECOSYSTEM_GUIDE.md).
