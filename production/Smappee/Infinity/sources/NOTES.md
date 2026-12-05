# Provenance & Wiring Notes — Smappee Infinity Modbus Energy Meter

- **Primary Official Source**: `Smappee Infinity Modbus energy meter registers.xlsx` (Smappee, 2019-09-04, archived in `sources/SMA/Meter/Smappee/`).
- **Physical Interface**: 2-wire RS-485 half-duplex, max 1,000 m, `1/8` unit load (up to 256 transceivers), 3240 VAC galvanic isolation.
- **UART Parameters**: `38400` or `115200 bps` (auto-detect), `8N1`, default Slave Address `61` (`1..247`).
- **Word Order (CRITICAL)**: Per official sheet `Encoding`, 32-bit `Float` and `Int32` values store **low 16-bit word first, high 16-bit word second** (`F32_W` / `I32_W`). Function codes: `FC 03` Read Holding, `FC 16` Write Multiple.
