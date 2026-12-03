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
