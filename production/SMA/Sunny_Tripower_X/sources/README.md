# SMA - Sunny_Tripower_X Sources

Source documentation and traceability manifest for **SMA / Sunny_Tripower_X**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `parameterlist_fr_V3_16_20_R.html` | 408124 | `91b31d475cd52de3ed2b8585cc3e19412af0254d785492dfc2da19d4af66219a` | `WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv` | `WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini` |
| `SUNNY TRIPOWER 125.pdf` | 10931380 | `d02c88bce69281cb8ab496afdd3257297608f0faf197a69c9f16761c41bd11ba` | `WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv` | `WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini` |
| `SUNNY TRIPOWER X60 (STP 50-80 - STP 60-80).pdf` | 6266863 | `a102abf3bd4220ca106899c38724d96cbfb93ebb6ba7c0c861695ccd27141561` | `WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv` | `WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini` |
| `WPM01DC8D_SMA_STPX_S4E.csv` | 32545 | `eb07201148e18bb1940f81e7ab3108b7b9f131448fc7c1a9c49c6cc9dd6f9d84` | `WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv` | `WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini` | `WebdynSun` | `v1.0.1` | 1418 | `aea73e2f8cf6cf4c` |
| `WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv` | `WebdynSunPM` | `v1.0.2` | 1431 | `93b19d196b4d66e9` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/INV_SMA_Sunny_Tripower_X_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `parameterlist_fr_V3_16_20_R.html` | 408124 | `91b31d475cd52de3ed2b8585cc3e19412af0254d785492dfc2da19d4af66219a` |
| `SUNNY TRIPOWER 125.pdf` | 10931380 | `d02c88bce69281cb8ab496afdd3257297608f0faf197a69c9f16761c41bd11ba` |
| `SUNNY TRIPOWER X60 (STP 50-80 - STP 60-80).pdf` | 6266863 | `a102abf3bd4220ca106899c38724d96cbfb93ebb6ba7c0c861695ccd27141561` |
| `WPM01DC8D_SMA_STPX_S4E.csv` | 32545 | `eb07201148e18bb1940f81e7ab3108b7b9f131448fc7c1a9c49c6cc9dd6f9d84` |

## Technical Documentation & Source Consolidation

- **Protocol**: SMA Modbus TCP (Port 502, FC 03 / FC 04) / SunSpec profile; unified 1,431-register definition generated from official V3.16.20.R French HTML parameter list (`parameterlist_fr_V3_16_20_R.html`), `SUNNY TRIPOWER 125.pdf`, `SUNNY TRIPOWER X60 (STP 50-80 - STP 60-80).pdf`, and field baseline `WPM01DC8D_SMA_STPX_S4E.csv`.
- **HTML Parameter Parser**: Extracted via `parse_sma_parameterlist_html` in `DefFileGenerator/sma_definitions_engine.py` with CP1252-resilient fallback and pure ASCII description sanitization (`_to_clean_ascii`).
- **Key Canonical Registers**: Identification (`30005` `SERIAL`, `30053` `MODEL`, `30055` `MANUFACTURER`), rated power (`30203` `P_RATED`), isolation (`30225` `R_ISO`), cumulative/daily AC energy (`30513` `E_TOT`, `30517` `E_DAY`), and full 3-phase + cabinet temperature telemetry.
