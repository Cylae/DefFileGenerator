# ABB - M4M Sources

Source documentation and traceability manifest for **ABB / M4M**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `M4M 20_User_Manual.pdf` | 16219544 | `2bf10b6ca27395ef823f74e3d1b16576814320d661a1e81a1b22f3a33f57b963` | `WebdynSunPM/MET_ABB_M4M_Generic.csv` | `WebdynSun/MET_ABB_M4M_Generic.ini` |
| `M4M Modbus map - v.1.3N.xlsx` | 132851 | `3899f94a7084243d1ab154360fad596badcefd339910a88f5d0397d8d6646610` | `WebdynSunPM/MET_ABB_M4M_Generic.csv` | `WebdynSun/MET_ABB_M4M_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_ABB_M4M_Generic.ini` | `WebdynSun` | `v1.0.1` | 830 | `6f589bca6104700b` |
| `WebdynSunPM/MET_ABB_M4M_Generic.csv` | `WebdynSunPM` | `v1.0.1` | 830 | `e214b30e5f250657` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_ABB_M4M_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_ABB_M4M_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `M4M 20_User_Manual.pdf` | 16219544 | `2bf10b6ca27395ef823f74e3d1b16576814320d661a1e81a1b22f3a33f57b963` |
| `M4M Modbus map - v.1.3N.xlsx` | 132851 | `3899f94a7084243d1ab154360fad596badcefd339910a88f5d0397d8d6646610` |

## Production mirror

Mirrors the released pair `production/ABB/M4M/WebdynSunPM/MET_ABB_M4M_Generic.csv` and `production/ABB/M4M/WebdynSun/MET_ABB_M4M_Generic.ini` byte for byte.
The previous map is under `Definitions/ABB/Legacy_MET_ABB_M4M_Generic_BeforePromotion`.
