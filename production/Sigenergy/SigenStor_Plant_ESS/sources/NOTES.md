# Provenance & Wiring Notes — Sigenergy SigenStor Plant / ESS (Slave ID 247)

- **Official Reference**: *Sigenergy Modbus Protocol EN V2.5–V2.9* (`https://www.sigenergy.com`).
- **Network Interface**: Ethernet `RJ45` on WebdynSunPM `LAN1` OT VLAN, **Modbus TCP Port `502`**, **Plant Slave ID `247`** (enable Modbus TCP Server in Sigen app -> Settings -> System Settings -> Modbus TCP Server Settings).
- **Register Architecture**: Plant-level telemetry uses `FC 04` (`30000..30099`), Plant EMS dispatch commands use `FC 03 / FC 06 / FC 16` (`40000..40099`). Individual inverter telemetry resides at Slave ID `1..N` (`30500+`).
