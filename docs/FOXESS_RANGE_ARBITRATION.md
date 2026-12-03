# FoxESS Range Arbitration & Consolidated Multi-Range Architecture

This technical specification defines the **deduplicated 9-range architecture** for **FoxESS** across all inverter, hybrid, storage (BESS/HV), meter, and sensor families (`production/FoxESS/`), maximizing multi-range coverage per file while strictly eliminating duplicates and binary register conflicts.

---

## 1. Consolidated Catalog (9 Ranges · 9 CSVs · 9 INIs — Zero Duplicates)

| # | Range Directory | Target File (`WebdynSunPM/*.csv` & `WebdynSun/*.ini`) | Covered Models & Series | Consolidation & Deduplication Rationale |
|---:|---|---|---|---|
| **1** | `H1_G1_AC1/` | `INV_FoxESS_H1_G1_AC1_Generic` | **`H1-G1`, `H1-LAN`, `AC1`, `AIO-H1`, `H1-US`** (5 series, 149 regs) | Merges Gen1 single-phase (`10xxx/11xxx` FC4 + `30xxx/31xxx/41xxx` FC3) and US split-phase `H1-US` (`5200..6010` FC4) with **0 address/slot conflict** (eliminates separate `H1_US/`). |
| **2** | `H1_G2_P1/` | `INV_FoxESS_H1_G2_P1_Generic` | **`H1-G2`, `AC1-G2`, `P1-E`** (3 series, 59 regs) | Kept distinct because `32022 U32` (`Load Energy Total`) overlaps Gen1 `32023 I16`, and `39280/39282` (`PV1/PV2 Power`) are `I16` (vs `I32` on `KH`/`H3_Smart`), with positive `CT2` sign (`+0.001`). |
| **3** | `H3/` | `INV_FoxESS_H3_Generic` | **`H3`, `AC3`, `AIO-H3`** (3 series, 58 regs) | Standard 3-phase Gen1 (`31006..31037` L1/L2/L3 layout incompatible with 1-phase `H1/KH`). |
| **4** | `P3_H3_Smart_Common/` | `INV_FoxESS_P3_H3_Smart_Common_Generic` | **`P3` (`P3-5.0..15.0-SH`), `H3 Smart`, `EVO`, `KH Series` (`KH7..KH10.5`)** (4 series, 154 regs) | Unified smart/hybrid V2 map merging `P3`, `H3_Smart`, `EVO`, `KH`, and `V1.05.05.00` `H3 Smart`/`KH` controls (`45003..45007`, `46618..46619`) with **0 slot conflicts** (eliminates redundant `P3/`, `H3_Smart/`, and `KH_Series/`). |
| **5** | `P3_H3_Pro/` | `INV_FoxESS_P3_H3_Pro_Generic` | **`P3 Pro`, `H3 Pro`** All-In-One (Inverter + `Meter1/2` + `CT1/2` + `BMS1/2` + Energy kWh + Load + `R_ISO`, 1,280 regs) | Complete `V1.05.05.00.pdf` commercial superset (`1,233` base + `47` V1.05.05.00 non-reserve registers) replacing **8 redundant artifacts**: `P3_Pro/`, `H3_Pro/`, partial splits (`_Inverter`, `_Meter`, `_Battery`), `Meter_CT/`, `Sensor_Environment/`, and `REF_*.ini`. |
| **6** | `R_Series/` | `INV_FoxESS_R_Series_Generic` | **`R75`, `R100`, `R110`** (`R-Series` SunSpec `701 + 65000` Strings 1..32, 757 regs) | Deduplicated `R-Series` map (`73` empty `reserve` placeholders stripped, `BMS1` `0.1` scaling fixed on `37609..37618`, redundant `REF_*.ini` removed). |
| **7** | `R_V_H3plus_GmaxPlus/` | `INV_FoxESS_R_V_H3plus_GmaxPlus_Generic` | **`R-Series`, `V / VL Series`, `H3 Plus`, `G-MAX Plus`** (4 series, 87 regs) | Official `R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08.pdf` unified commercial SunSpec map (kept separate from legacy `R_Series/` because `40078..40082` use dynamic SunSpec scaling factors). |
| **8** | `Battery_HV_ECS_EP_Mira/` | `BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic` | **`ECS`, `EP5/EP11`, `Energy Cube`, `Mira`, `Mini-Qube (MQ2200)`** (5 series, 62 regs) | Dedicated lightweight `BAT_` definition for standalone HV battery polling (`37002..38334`, `53412..53415`). |
| **9** | `G_MAX/` | `BAT_FoxESS_G_MAX_Generic` | **`G-MAX` (`215 kWh` C&I BESS)** (1,705 regs, `FC 02/03/04`) | Commercial C&I container BESS (EMS, PCS, BMS, HVAC, fire suppression). |

---

## 2. Why Certain Series Share Files vs. Remain Separate (Hardware Verification)

1. **`P3` + `H3 Smart` + `EVO` + `KH` (`0` Conflicts -> Unified)**:
   - Cross-slot audit confirms zero conflicting scaling, signedness, or 32-bit word overlap across all 219 slots of `H3_SMART`, `EVO`, and `KH`.
2. **`H1_G1` + `H1_LAN` + `AC1` + `AIO-H1` + `H1_US` (`0` Conflicts -> Unified)**:
   - `H1_US` (`5213..6002` FC4) occupies completely disjoint Modbus addresses from `H1_G1`/`AC1` (`10016..11026` FC4 + `30000..41011` FC3).
3. **`H1_G1` vs. `H1_G2` (`32022` Overlap -> Separate)**:
   - `H1_G2` defines `32022` as `U32` (`Load Energy Total`), occupying slots `32022..32023`, whereas Gen1 `H1_G1` defines `32023` as `I16` (`Load Energy Today`).
4. **`P3_H3_Pro` vs. `P3_H3_Smart_Common` (`12` Register Conflicts -> Separate)**:
   - Commercial `V1.05.05.00` (`P3_Pro`/`H3_Pro`) uses `U16` `ca=10.0` on `37632/38330` (`Remain Energy` Wh) and `I16` on `39123..39125`/`39139`, whereas Smart `H3_SMART` uses `U16` `ca=0.01` (`kWh`) and `U16` respectively.
5. **Standard `H3` vs. `H1` / `P3_H3_Smart` / `P3_H3_Pro` (Incompatible)**:
   - Standard `H3` places L1/L2/L3 voltages & currents across `31006..31037` where `H1` places 1-phase telemetry and frequency.
