# Provenance & Wiring Notes — Fronius Smart Meter TS (SunSpec Float Model 21x)

- **Primary Official Source**: `Smart_Meter_Register_Map_Float.xlsx` (Fronius International, archived in `sources/Fronius/Meter/SmartMeter/`).
- **Protocol**: SunSpec Modbus TCP (`Port 502`, Meter Unit ID `240` behind Fronius Datamanager / GEN24 / Tauro) or Modbus RTU (`9600 bps, 8N1`).
- **Model Layout**: SunSpec Common Model `1` (`40001..40069`) + AC-Meter Float32 Model `21x` (`40070..40195`) + End Block (`40196..40197`), `FC 03`, IEEE 754 Big-Endian `F32`.
