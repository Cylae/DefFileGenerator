## Technical Documentation & Modbus Parameters

- **Protocol & Scope**: Modbus RTU / TCP (FC 03 Holding, FC 04 Input), generated from `Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx` via `DefFileGenerator/dyness_generator.py`.
- **Hardware Models Covered**: Liquid-cooled `DH200Y` (232 kWh, 260 cells, 80 temperature probes) and air-cooled `DH200F` / `DH100F` (215 / 100 kWh, 240 cells, 60 temps), unified in `BAT_Dyness_DH_Series_Generic.{csv,ini}` (1,024 registers).
- **Subsystems**: EMS/PCS active & reactive control (`700..715`), BMS rack & cell voltages (`0.001 V`) and temperatures (`-40.0 degC` physical offset), liquid cooling / HVAC loop, DCDC modules, and fire protection telemetry.
