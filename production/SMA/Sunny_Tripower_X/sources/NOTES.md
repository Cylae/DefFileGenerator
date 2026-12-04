## Technical Documentation & Source Consolidation

- **Protocol**: SMA Modbus TCP (Port 502, FC 03 / FC 04) / SunSpec profile; unified 1,431-register definition generated from official V3.16.20.R French HTML parameter list (`parameterlist_fr_V3_16_20_R.html`), `SUNNY TRIPOWER 125.pdf`, `SUNNY TRIPOWER X60 (STP 50-80 - STP 60-80).pdf`, and field baseline `WPM01DC8D_SMA_STPX_S4E.csv`.
- **HTML Parameter Parser**: Extracted via `parse_sma_parameterlist_html` in `DefFileGenerator/sma_definitions_engine.py` with CP1252-resilient fallback and pure ASCII description sanitization (`_to_clean_ascii`).
- **Key Canonical Registers**: Identification (`30005` `SERIAL`, `30053` `MODEL`, `30055` `MANUFACTURER`), rated power (`30203` `P_RATED`), isolation (`30225` `R_ISO`), cumulative/daily AC energy (`30513` `E_TOT`, `30517` `E_DAY`), and full 3-phase + cabinet temperature telemetry.
