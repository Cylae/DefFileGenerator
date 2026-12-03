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
