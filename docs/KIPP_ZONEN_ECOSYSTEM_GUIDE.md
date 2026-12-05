# Kipp & Zonen — Complete Sensor Ecosystem Guide (WebdynSunPM & WebdynSun)

> **Authoritative Engineering Reference** compiled from Kipp & Zonen official documentation (`KippZonen_Manual_Smart_Pyranometers(05-2020).pdf`, `Smart_Pyranometer_SMP12_-_Communications_Manual_V01-0324.pdf`, `KippZonen_Manual_RT1.pdf`, `User_manual_DustIQ_0386900_model_201807-01.pdf`, `SmartExplorer_software_manual.pdf`) and Webdyn field references (`cablageSMP.PNG`, `configModbusSMP.PNG`, `Readme.txt`).

---

## 1. Range Inventory & Definition Files

| Range | Definition File (WebdynSunPM / WebdynSun) | Role / Measurements | Primary Source Manuals |
|---|---|---|---|
| **SMP10** | `SEN_KippZonen_SMP10_Generic` | Class A Smart Pyranometer (Irradiance `IRR` W/m², internal body temp `TEMP_INT` 0.1 degC, supply `V`, diagnostics) | `KippZonen_Manual_Smart_Pyranometers(05-2020).pdf`, `cablageSMP.PNG` |
| **SMP12 / K_SMP12 / SENSOR_KIPPZONEN** | `SEN_KippZonen_SMP12_Generic` / `SEN_KippZonen_K_SMP12_Generic` | Next-gen Class A Smart Pyranometer (processed radiation, body temp, ADC counts, discrete error flags & coils) | `Smart_Pyranometer_SMP12_-_Communications_Manual_V01-0324.pdf` |
| **SMP_full / IDsite_SMP / Si-SMP-full / KippZonen_SMP** | `SEN_KippZonen_SMP_full_Generic` / `SEN_KippZonen_IDsite_SMP_Generic` | Generic Smart Pyranometer family (SMP3, SMP6, SMP10, SMP11, SMP21, SMP22, SHP1) full & lite Modbus maps | `KippZonen_Manual_Smart_Pyranometers(05-2020).pdf`, `configModbusSMP.PNG` |
| **RT1** | `SEN_KippZonen_RT1_Generic` | Rooftop PV Reference Cell + external **10 kΩ NTC** PV panel temperature sensor (`PanelTemp`, `-40..+100 °C ±1 °C`, irradiance `0..2000 W/m²`) | `KippZonen_Manual_RT1.pdf`, `Capture.PNG` |
| **DustIQ** | `SEN_KippZonen_DustIQ_Generic` | Optical PV module soiling monitor (light loss %, soiling ratio, 2 optical sensors, tilt/flags per IEC 61724-1:2017) | `User_manual_DustIQ_0386900_model_201807-01.pdf`, `DustIQ_hand-out_V1808.pdf` |

---

## 2. Factory Modbus RTU Communication Parameters (All Smart Sensors)

Per Kipp & Zonen official communication specification (`configModbusSMP.PNG` & product manuals):
- **Protocol**: Modbus RTU over 2-wire RS-485 (half-duplex)
- **Baud Rate**: `19200 bps`
- **Frame Format**: `8 data bits`, **`Even` parity**, `1 stop bit` (`8E1`)
- **Default Slave Address**: `1`
- **Bus Termination**: `120 Ω` (or `150 Ω`) across RS-485 `B (+)` and `A (-)` at the end of the bus; `650..850 Ω` pull-up/pull-down bias resistors recommended if not already provided by the Webdyn gateway.
- **Configuration Utility**: **SmartExplorer** (or **DustExplorer** for DustIQ) via an isolated USB-to-RS485 converter (e.g. B&B USOPTL4).

---

## 3. Pinout & Wiring Reference

![WebdynSunPM RS-485 Terminal Block and 2-Wire Half-Duplex Wiring](images/wiring_webdynsunpm_rs485_pinout.png)

![WebdynSunPM Dual RS-485 Daisy-Chain Bus Architecture](images/wiring_webdynsunpm_daisy_chain_bus.png)

### A. Smart Pyranometer Series (SMP3 / SMP6 / SMP10 / SMP11 / SMP12 / SMP21) — 8-wire Cable

![WebdynSunPM to Kipp & Zonen SMP10 Modbus RTU Wiring](images/webdynsunpm_kippzonen_smp10_wiring.png)

| Pin | Wire Color | Function | Connection |
|---:|---|---|---|
| **7** | **White** | Power `+` | `5 .. 30 VDC` (`12 VDC` recommended) |
| **8** | **Black** | Power `GND` / RS-485 Common | `GND` |
| **4** | **Yellow** | Modbus RS-485 `B / B' / +` | `Data +` (`RX+/TX+`) |
| **5** | **Grey** | Modbus RS-485 `A / A' / -` | `Data -` (`RX-/TX-`) |
| **2** | **Blue** | Modbus Common / Ground | `RS-485 GND` |
| **3** | **Green** | Analog Output *(SMP-V / SMP-A)* | `V+` / `4-20 mA (+)` *(cut/unused if Modbus only)* |
| **6** | **Brown** | Analog Ground *(SMP-V / SMP-A)* | `V-` / `4-20 mA (-)` |
| **1** | **Red** | Reserved | **Do not connect** |
| — | **Shield** | Housing | Earth ground *(if sensor housing is ungrounded)* |

### B. RT1 Rooftop Monitoring System — 5-wire Host Cable + 2-pin NTC Sensor

![WebdynSunPM to Kipp & Zonen RT1 and NTC Panel Temp Wiring](images/wiring_webdynsunpm_kippzonen_rt1.png)

| Wire Color | Function | Connection |
|---|---|---|
| **White** | Power `+` | `5 .. 30 VDC` (`12 VDC` recommended, `60 mW` max) |
| **Black** | Power `GND` | `GND` *(also note legacy Webdyn yellow-cable lots: Red `V+`, Black `GND`)* |
| **Yellow** | Modbus RS-485 `B / B' / +` | `Data +` (`RX+`) |
| **Grey** | Modbus RS-485 `A / A' / -` | `Data -` (`RX-`) |
| **Green** | Modbus Common / Ground | `RS-485 GND` |
| **Shield** | Housing | Earth ground *(if not already grounded)* |
| **2-pin plug (5 m)** | PV Back-of-Module Temp | `10 kΩ NTC` sticker sensor (center of PV module backsheet) |

### C. DustIQ Soiling Monitor — Complete 8-Pin Cable & Multi-Sensor Bus

![Kipp & Zonen Complete Weather & Soiling Bus including DustIQ](images/wiring_sensors_kippzonen_dustiq_weather_bus.png)

- Uses isolated 2-wire RS-485 (`19200 baud, 8E1, addr 1`) configured via **DustExplorer**.
- **Power budget (Manual p.27)**: `12..30 VDC` (`12–24 VDC` recommended), `500 mA` fast-blow fuse, `300 mA` max inrush (`130 mA` @ 12 V with LEDs active).
- **Shield rule (Manual p.26)**: Shield braid is bonded to the DustIQ housing — earth the housing and leave the shield open at WebdynSunPM to avoid ground loops.
- Install the same number of DustIQ units as irradiance sensors across the PV plant per IEC 61724-1:2017; allow 5–10 minutes stabilization before reading measurements.

---

## 4. Detailed Modbus Register Maps by Sensor Model

### 4.1 SMP10 / SMP10-X30-1260 Smart Pyranometer (`SEN_KippZonen_SMP10_Generic.csv` — 35 Registers, FC 04)
| PDU Addr | Type | Scale (`CoefA`) | Unit | Register Name | Action | SunPM Tag | Role |
|---:|---|---:|---|---|---:|---|---|
| `0` | `U16` | `1.0` | — | `IO_DEVICE_TYPE` | `4` | — | Device code |
| `1` | `U16` | `1.0` | — | `IO_DATAMODEL_VERSION` | `4` | `MODEL` | Model / Data model version |
| `2..3` | `U16` | `1.0` | — | `IO_OPERATIONAL_MODE`, `IO_STATUS_FLAGS` | `4` | — | Mode & operating status flags |
| `5` | `I16` | `1.0` | `W/m2` | `IO_SENSOR1_DATA` | `4` | `IRR` | Solar irradiance (compensated) |
| `6..7` | `I16` | `1.0` | `W/m2` / — | `IO_RAW_SENSOR1_DATA`, `IO_STDEV_SENSOR1` | `4` | — | Uncompensated irradiance & std dev |
| `8` | `I16` | `0.1` | `degC` | `IO_BODY_TEMPERATURE` | `4` | `TEMP_INT` | Internal housing temperature (`0.1 °C`) |
| `9` | `I16` | `1.0` | `V` | `IO_EXT_POWER_SENSOR` | `4` | — | Supply voltage monitor |
| `22..24` | `I32` | `0.01` | `uV` | `IO_ADC3_COUNTS`, `IO_ADC4_COUNTS` | `4` | — | Raw thermopile / ADC microvolts |
| `26..29` | `U16` | `1.0` | — | `IO_ERROR_CODE`, `IO_PROTOCOL_ERROR`, `COUNT_PRIO1/2` | `9` | `ALARM_1` | Sensor & Modbus error counters |
| `41..45` | `U16` | `1.0` | — | `BATCH`, `SERIAL`, `SW_VER`, `HW_VER`, `NODE_ID` | `4` | `SERIAL` | Traceability & Slave ID |

### 4.2 SMP12 Next-Gen Pyranometer (`SEN_KippZonen_SMP12_Generic.csv` — 53 Registers, FC 03 + FC 04)
- **Floating-Point Holding Block (`FC 03`, `F32`)**:
  - `43`: `FL_SENSOR1_DATA` (`W/m2`, `POA`)
  - `45`: `FL_STDEV_SENSOR1` (`W/m2`)
  - `51`: `FL_BODY_TEMPERATURE` (`K`, `TEMP_INT`)
  - `53`: `FL_EXT_POWER_SENSOR` (`V`)
  - `55`: `F_PVPANEL_TEMP_K` (`K`, `TEMP_CELL`)
  - `57, 61, 63`: `FL_TILT`, `FL_TILT_ROLL`, `FL_TILT_PITCH` (`°`)
  - `59`: `FL_RH` (`%` relative humidity)
- **Integer Input Block (`FC 04`)**: Mirrors `IO_DEVICE_TYPE` (`1`), `IO_SENSOR1_DATA` (`6`), `IO_BODY_TEMPERATURE` (`9`, `C`), `IO_EXT_POWER_SENSOR` (`10`, `V`), `IO_TILT` (`16`), `IO_RH` (`17`), and alarms `IO_ERROR_CODE` (`24..27`, `Action=9`).

### 4.3 RT1 Rooftop PV Reference Cell + NTC (`SEN_KippZonen_RT1_Generic.csv` — 15 Registers, FC 04)
| PDU Addr | Type | Scale (`CoefA`) | Unit | Register Name | Action | Physical Meaning |
|---:|---|---:|---|---|---:|---|
| `0..2` | `U16` | `1.0` | — | `DevType`, `Dataset`, `DevMode` | `4` | Device identification & operating mode |
| `3` | `U16` | `1.0` | — | `STATUS` | `8` | Instrument status word |
| `6` | `I16` | `1.0` | `W/m2` | `Sensor1` | `4` | Plane-of-Array PV irradiance (`0..2000 W/m2`) |
| `9` | `I16` | `0.1` | `degC` | `PanelTemp` | `4` | External **10 kΩ NTC** PV module temp (`-40..+100 °C ±1 °C`) |
| `10` | `I16` | `0.1` | `V` | `VSupply` | `4` | Supply voltage (`0.1 V` resolution) |
| `26..27` | `U16` | `1.0` | — | `IO_ERROR_CODE`, `IO_PROTOCOL_ERROR` | `9` | Instrument & Modbus fault counters |
| `41..45` | `U16` | `1.0` | — | `IO_BATCH_NUMBER..IO_NODE_ID` | `4` | Serial number, firmware/hardware rev, Slave ID |
| `332` | `F32` | `1.0` | — | `Calibration` | `4` | Factory calibration factor |

### 4.4 DustIQ Soiling Monitor (`SEN_KippZonen_DustIQ_Generic.csv` — 19 Registers, FC 04)
| PDU Addr | Type | Scale (`CoefA`) | Unit | Register Name | Action | Physical Meaning |
|---:|---|---:|---|---|---:|---|
| `0..5` | `U16` | `1.0` | — | `IR_DEVICE_TYPE..IR_HARDWARE_VERSION` | `4` | Hardware/firmware/serial traceability |
| `6..8` | `U16` | `1.0 / 0.1` | — | `IR_CALIBRATION_YEAR / MONTH / DAY` | `4` | Last local zero/clean reference calibration date |
| `20, 24` | `U16` | `0.1` | `%` | `IR_SOILING_RATIO_SENSOR1 / 2` | `4` | Optical soiling ratio for Sensor 1 & 2 (`0.1 %`) |
| `21, 25` | `I16` | `0.1` | `%` | `IR_TR_LOSS_SENSOR1 / 2` | `4` | Optical transmission loss due to dust (`0.1 %`) |
| `32..34` | `U16` | `1.0` | — | `IR_DEVICE_VOLTAGE`, `OPERATIONAL_MODE`, `STATUS_FLAGS` | `4` | Supply health & measurement state |

---

## 5. Multi-Sensor Commissioning & WebdynSunPM Setup

1. **WebdynSunPM Terminal Jumpers (Mandatory for 2-Wire RS-485)**:
   - On the WebdynSunPM serial port (`Serial 1`, `Serial 2`, or `Serial 3`), physically bridge **`Tx+ ↔ Rx+`** (`Data +` / Yellow Pin 4) and **`Tx- ↔ Rx-`** (`Data -` / Grey Pin 5).
   - Enable the internal **`120 Ω`** termination (`Ω ↔ Tx+/Rx+`) only when the WebdynSunPM is located at a physical end of the daisy-chain bus, and place a matching `120 Ω` resistor across `B+`/`A-` at the last sensor.
2. **Assigning Unique Modbus Slave IDs (`SmartExplorer` / `DustExplorer`)**:
   - Every new Kipp & Zonen sensor ships at **`Slave ID = 1`**, `19200 baud, 8E1`. Connect **one sensor at a time** via an isolated USB-to-RS485 converter (e.g. `USOPTL4`), open **SmartExplorer** (or **DustExplorer** for DustIQ), and assign unique addresses (`ID 1` = SMP10, `ID 2` = RT1, `ID 3` = DustIQ) before wiring them onto the same daisy-chain bus.
3. **Separate Different UART Profiles Across Gateway Serial Ports**:
   - Never combine Kipp & Zonen sensors (`19200 baud, 8E1`) with energy meters or inverters running `9600 baud, 8N1` (e.g., **Chint DTSU666**) on the same RS-485 cable unless all slaves are reconfigured to identical baud and parity. Keep sensors on **`Serial 1`** and meters/inverters on **`Serial 2`**.
4. **Definition Verification & Deployment**:
   - Verify the target CSV in `production/KippZonen/<Range>/WebdynSunPM/*.csv` (or `.ini` in `WebdynSun/` for Classic gateways), run `scripts/validate_production.py`, and deploy alongside [`docs/WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md`](WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md).

---

## 6. Field Troubleshooting Matrix

| Issue Observed | Probable Cause | Resolution |
|---|---|---|
| Sensor replies in **SmartExplorer** on bench, but times out on **WebdynSunPM** | Missing `Tx+↔Rx+` / `Tx-↔Rx-` jumpers on WebdynSunPM connector, or swapped `B+`/`A-` | Install 2-wire jumpers on `Serial x` and ensure Yellow=`Tx+/Rx+`, Grey=`Tx-/Rx-` |
| Reading irradiance fails or shows wrong scale (`SMP10` vs `RT1`) | Loaded `SMP10` definition (`Sensor1` at Addr `5`) for an `RT1` (`Sensor1` at Addr `6`) or vice versa | Match the exact CSV (`SEN_KippZonen_SMP10_Generic` vs `SEN_KippZonen_RT1_Generic`) |
| **RT1** `V+` cable colors do not match standard White/Black table | Legacy Webdyn yellow-cable production lot (`Red = V+`, `Black = GND`) | Verify conductor pinout against lot label before powering `12 VDC` |
| **DustIQ** optical transmission readings unstable right after power-up | Initial stabilization period not elapsed or dusty glass during zeroing | Wait 5–10 minutes after installation and perform clean-glass calibration per manual |
