# Provenance & Wiring Notes — Eastron SDM630-Modbus V2 / SDM630MCT

- **Official Reference**: *Eastron SDM630-Modbus V2 / SDM630MCT Smart Meter Modbus Protocol* (`https://www.eastroneurope.com`).
- **Physical Wiring**: RS-485 2-wire half-duplex (`Pin 14 = A+`, `Pin 13 = B-`, `Pin 12 = GND` on SDM630MCT; `B-/A+/G` on SDM630-Modbus DIN).
- **UART Parameters**: Factory default `9600 bps, 8N1, Slave ID 1` (configurable `2400..38400 bps`, front-panel setup password `1000`).
- **Protocol Rule**: All measurement registers are **Input Registers (`FC 04`)**, IEEE 754 `Float32` Big-Endian (`ABCD`), occupying 2 registers per value (always poll even register counts).
