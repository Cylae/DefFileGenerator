# Provenance & Wiring Notes — Shelly Pro 3EM (Modbus TCP)

- **Official Reference**: *Shelly Gen2+ Technical Documentation — EM & EMData Modbus Components* (`https://shelly-api-docs.shelly.cloud`).
- **Network Interface**: Ethernet `RJ45` (or Wi-Fi) via WebdynSunPM `LAN1`, **Modbus TCP Port `502`**, Unit ID `1` (enable Modbus-TCP in Shelly web UI -> Settings -> Modbus).
- **Word Order (CRITICAL)**: Per Shelly official docs, 32-bit `float` and `uint32` values use **word-swapped CDAB** (`low word first`, encoded as `F32_W` / `U32_W`).
- **CT Safety**: Connect split-core CTs (`120 A` or `400 A`) to `IA/IB/IC` matching voltage references `VA/VB/VC` and `N`; verify K->L arrow orientation toward load.
