# Chint - DTSU666 Sources

Source documentation and traceability manifest for **Chint / DTSU666**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `DTSU666Manual.pdf` | 469455 | `ee99f721c5429e94b71baa6434fc57bfe00c9e03ae034dd01ec287837ede2b8d` | `WebdynSunPM/MET_Chint_DTSU666_Generic.csv` | `WebdynSun/MET_Chint_DTSU666_Generic.ini` |
| `Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf` | 399882 | `b1149f85574285634e4cb6b23c15c527b5615e3ca93cdb375fd4025fabdf6d1e` | `WebdynSunPM/MET_Chint_DTSU666_Generic.csv` | `WebdynSun/MET_Chint_DTSU666_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_Chint_DTSU666_Generic.ini` | `WebdynSun` | `v1.0.0` | 48 | `549af9b2951ce374` |
| `WebdynSunPM/MET_Chint_DTSU666_Generic.csv` | `WebdynSunPM` | `v1.0.0` | 48 | `5dfa73eea66c7852` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_Chint_DTSU666_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_Chint_DTSU666_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `DTSU666Manual.pdf` | 469455 | `ee99f721c5429e94b71baa6434fc57bfe00c9e03ae034dd01ec287837ede2b8d` |
| `Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf` | 399882 | `b1149f85574285634e4cb6b23c15c527b5615e3ca93cdb375fd4025fabdf6d1e` |

## Technical Documentation & Modbus Parameters

- **Protocol & Serial Defaults**: Modbus RTU (RS-485 2-wire), default 9600 bps, 8N1 (configurable via Holding Registers `44` `PARITY_SELECT`, `45` `BAUD_RATE`, `46` `UNIT_ID` 1..247).
- **Wiring Topology Configuration**: Supports 3-phase 4-wire (`WIRING_MODE = 0`) and 3-phase 3-wire (`WIRING_MODE = 1`) via register `3`, with programmable CT ratio (`CT_RATIO`, reg `6`) and VT ratio (`VT_RATIO`, reg `7`, factor `0.1`).
- **Telemetry Map (FC 03, Big-Endian Float32 / I16)**:
  - Energy counters (`4126..4144`): Forward/Reverse active energy per phase and total (`E_TOT`, `E_TOT_1..3`, `E_EXP`, `E_EXP_1..3`, `E_NET_FWD`, `E_NET_REV`) in `kWh`.
  - Instantaneous AC measurements (`8192..8240+`): Line-to-line voltages (`U_AC_L1L2`, `U_AC_L2L3`, `U_AC_L3L1`), phase voltages (`U_AC_1..3`), currents (`I_AC_1..3`), active/reactive powers (`P_AC`, `Q_AC`), and power factors (`PF`, `PF_1..3`).
