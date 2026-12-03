# X7 - X7_BESS Sources

Source documentation and traceability manifest for **X7 / X7_BESS**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx` | 57075 | `17630570efc930b43e01e76a7679f653d3b8fc6c32f82cb0887f76341351dae2` | `WebdynSunPM/BAT_X7_X7_BESS_Generic.csv` | `WebdynSun/BAT_X7_X7_BESS_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/BAT_X7_X7_BESS_Generic.ini` | `WebdynSun` | `v1.0.0` | 794 | `72b35bbe5393f6b1` |
| `WebdynSunPM/BAT_X7_X7_BESS_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 794 | `f74568eba3536e28` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/BAT_X7_X7_BESS_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/BAT_X7_X7_BESS_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx` | 57075 | `17630570efc930b43e01e76a7679f653d3b8fc6c32f82cb0887f76341351dae2` |

## Technical Documentation & Modbus Parameters

- **Protocol**: Modbus TCP (Port 502, default Slave ID 1), FC 02 (Discrete Inputs for cabinet safety alarms & comm health), FC 03 (Holding Registers for EMS commands & strings), FC 04 (Input Registers for telemetry). Source: `X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx`.
- **Unified Master Definition (`BAT_X7_X7_BESS_Generic.{csv,ini}`, 794 registers)**:
  - **Safety & Auxiliaries (FC 02)**: Emergency stop, surge, water immersion, fire extinguisher, smoke detector, access control, combustible gas, liquid cooling, dehumidifier, and PCS/BMS comm faults (`54200..56000`).
  - **EMS Remote Control (`80..186`)**: Backup reserve SOC, SOC upper/lower limits, active/reactive setpoints, and multi-slot schedule parameters.
  - **BMS Cell Instrumentation**: 128 individual cell temperatures (`6200..6327`, `T_CELL_1..128`) and 240 individual cell voltages (`6600..6839`, `0.001 V`, `U_CELL_1..240`).
  - **ASCII Strings**: `<addr>_24` syntax (`48` ASCII chars per serial/software/hardware string).
- **Full Engineering Report**: See [`docs/RAPPORT_TECHNIQUE_X7_BESS.md`](../../../../docs/RAPPORT_TECHNIQUE_X7_BESS.md).
