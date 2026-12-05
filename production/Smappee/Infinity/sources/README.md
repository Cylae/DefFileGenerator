# Smappee - Infinity Sources

Source documentation and traceability manifest for **Smappee / Infinity**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `Smappee Infinity Modbus energy meter registers.xlsx` | 159885 | `94ef9fea4ac8461c9ab7a343f92836dde6534b216443bf20411f45b9bb92483a` | `WebdynSunPM/MET_Smappee_Infinity_Generic.csv` | `WebdynSun/MET_Smappee_Infinity_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_Smappee_Infinity_Generic.ini` | `WebdynSun` | `v1.0.0` | 207 | `d091a5d4bf4d5176` |
| `WebdynSunPM/MET_Smappee_Infinity_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 207 | `69dd18dac3fbb924` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_Smappee_Infinity_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_Smappee_Infinity_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `Smappee Infinity Modbus energy meter registers.xlsx` | 159885 | `94ef9fea4ac8461c9ab7a343f92836dde6534b216443bf20411f45b9bb92483a` |

# Provenance & Wiring Notes — Smappee Infinity Modbus Energy Meter

- **Primary Official Source**: `Smappee Infinity Modbus energy meter registers.xlsx` (Smappee, 2019-09-04, archived in `sources/SMA/Meter/Smappee/`).
- **Physical Interface**: 2-wire RS-485 half-duplex, max 1,000 m, `1/8` unit load (up to 256 transceivers), 3240 VAC galvanic isolation.
- **UART Parameters**: `38400` or `115200 bps` (auto-detect), `8N1`, default Slave Address `61` (`1..247`).
- **Word Order (CRITICAL)**: Per official sheet `Encoding`, 32-bit `Float` and `Int32` values store **low 16-bit word first, high 16-bit word second** (`F32_W` / `I32_W`). Function codes: `FC 03` Read Holding, `FC 16` Write Multiple.
