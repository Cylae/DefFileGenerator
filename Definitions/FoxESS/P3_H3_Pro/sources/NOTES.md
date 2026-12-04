## Technical Documentation & Unified Architecture

- **Protocol & Access**: Modbus RTU / TCP (FC 03 Holding Registers, FC 06 / FC 16 Writes), documented in `FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf`.
- **Consolidated Unified Webdyn Definition (`WebdynSunPM/` & `WebdynSun/`)**:
  - `INV_FoxESS_P3_H3_Pro_Generic.{csv,ini}` (1,233 registers): Single unified definition covering **P3 Pro** & **H3 Pro** inverters, 24 MPPT DC strings, integrated AC meters (`Meter1/CT1`, `Meter2/CT2`), dual HV BMS (`BMS1`/`BMS2` + fault bitfields with `Action=9`), thermal/`R_ISO` sensors, and `CMD_*` setpoints — eliminating redundant standalone `P3_Pro`, `H3_Pro`, `Meter_CT`, `Sensor_Environment`, and partial split CSVs.
- **Additional Engineering Docs**: See [`docs/FOXESS_RANGE_ARBITRATION.md`](../../../../docs/FOXESS_RANGE_ARBITRATION.md) and [`docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md`](../../../../docs/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md).
