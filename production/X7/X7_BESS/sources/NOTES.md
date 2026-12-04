## Technical Documentation & Modbus Parameters

- **Protocol**: Modbus TCP (Port 502, default Slave ID 1), FC 02 (Discrete Inputs for cabinet safety alarms & comm health), FC 03 (Holding Registers for EMS commands & strings), FC 04 (Input Registers for telemetry). Source: `X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx`.
- **Unified Master Definition (`BAT_X7_X7_BESS_Generic.{csv,ini}`, 794 registers)**:
  - **Safety & Auxiliaries (FC 02)**: Emergency stop, surge, water immersion, fire extinguisher, smoke detector, access control, combustible gas, liquid cooling, dehumidifier, and PCS/BMS comm faults (`54200..56000`).
  - **EMS Remote Control (`80..186`)**: Backup reserve SOC, SOC upper/lower limits, active/reactive setpoints, and multi-slot schedule parameters.
  - **BMS Cell Instrumentation**: 128 individual cell temperatures (`6200..6327`, `T_CELL_1..128`) and 240 individual cell voltages (`6600..6839`, `0.001 V`, `U_CELL_1..240`).
  - **ASCII Strings**: `<addr>_24` syntax (`48` ASCII chars per serial/software/hardware string).
- **Full Engineering Report**: See [`docs/RAPPORT_TECHNIQUE_X7_BESS.md`](../../../../docs/RAPPORT_TECHNIQUE_X7_BESS.md).
