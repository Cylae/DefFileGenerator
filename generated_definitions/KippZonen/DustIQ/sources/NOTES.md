## Technical Documentation, Wiring & Modbus Parameters

- **Equipment Scope**: Optical PV panel soiling monitor (light loss %, soiling ratio, 2 optical sensors, aligned with IEC 61724-1:2017). Allow 5-10 minutes stabilization after power-up.
- **Protocol & Factory Settings**: Modbus RTU (isolated 2-wire RS-485 half-duplex), 19200 baud, 8E1, default slave address 1 (configurable via **DustExplorer**).
- **Wiring**: 5..30 VDC (12 VDC recommended), RS-485 B (+) Yellow, RS-485 A (-) Grey, Common/Ground Blue/Black, Shield to Earth.
- **Full Ecosystem Guide**: See [KIPP_ZONEN_ECOSYSTEM_GUIDE.md](../../../../docs/KIPP_ZONEN_ECOSYSTEM_GUIDE.md).
