# Fronius - SmartMeter_TS Sources

Source documentation and traceability manifest for **Fronius / SmartMeter_TS**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Smart_Meter_Register_Map_Float.xlsx` | 16061 | `eea65f2c1d15bbae295831ae58671632b5745e21eda247f0bdc26915ff9e1fdf` | `WebdynSunPM/MET_Fronius_SmartMeter_TS_Generic.csv` | `WebdynSun/MET_Fronius_SmartMeter_TS_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_Fronius_SmartMeter_TS_Generic.ini` | `WebdynSun` | `v1.0.0` | 75 | `1345e675604f4b1d` |
| `WebdynSunPM/MET_Fronius_SmartMeter_TS_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 75 | `94109533a313a9df` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_Fronius_SmartMeter_TS_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_Fronius_SmartMeter_TS_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `Smart_Meter_Register_Map_Float.xlsx` | 16061 | `eea65f2c1d15bbae295831ae58671632b5745e21eda247f0bdc26915ff9e1fdf` |

# Provenance & Wiring Notes — Fronius Smart Meter TS (SunSpec Float Model 21x)

- **Primary Official Source**: `Smart_Meter_Register_Map_Float.xlsx` (Fronius International, archived in `sources/Fronius/Meter/SmartMeter/`).
- **Protocol**: SunSpec Modbus TCP (`Port 502`, Meter Unit ID `240` behind Fronius Datamanager / GEN24 / Tauro) or Modbus RTU (`9600 bps, 8N1`).
- **Model Layout**: SunSpec Common Model `1` (`40001..40069`) + AC-Meter Float32 Model `21x` (`40070..40195`) + End Block (`40196..40197`), `FC 03`, IEEE 754 Big-Endian `F32`.
