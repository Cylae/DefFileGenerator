# CarloGavazzi — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/CarloGavazzi/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `CarloGavazzi`
- **Sources officielles archivées** : `11` (`11` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600, 19200, 38400, 115200 bps | 8 data bits, No/Even parity, 1 stop bit | 0-based / 1-based (Holding Registers 40001..) | Word Order: Big-Endian (AB CD / MSW first)
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/CarloGavazzi/README_DOC.md`](../../production/CarloGavazzi/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-CAR-001` | [EM21 COMMUNICATION PROTOCOL_V1r2 2010.pdf](./EM21%20COMMUNICATION%20PROTOCOL_V1r2%202010.pdf) | `primary_spec` | `PDF` | 124.1 KiB | `7333c41ab946cb90...` | [`MET_CarloGavazzi_EM21_Generic.csv`](../../production/CarloGavazzi/EM21/WebdynSunPM/MET_CarloGavazzi_EM21_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM21/WebdynSun/MET_CarloGavazzi_EM21_Generic.ini)) |
| `SRC-CAR-002` | [EM210_MV - CP Ver.1 Rev.4 - 20220826.pdf](./EM210_MV%20-%20CP%20Ver.1%20Rev.4%20-%2020220826.pdf) | `primary_spec` | `PDF` | 432.5 KiB | `440574a1ede6e4a8...` | [`MET_CarloGavazzi_EM210_Generic.csv`](../../production/CarloGavazzi/EM210/WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM210/WebdynSun/MET_CarloGavazzi_EM210_Generic.ini)) |
| `SRC-CAR-003` | [EM271 CP V0R0 ENG.PDF](./EM271%20CP%20V0R0%20ENG.PDF) | `primary_spec` | `PDF` | 140.5 KiB | `9343ad00b0f290f8...` | [`MET_CarloGavazzi_EM271_Generic.csv`](../../production/CarloGavazzi/EM271/WebdynSunPM/MET_CarloGavazzi_EM271_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM271/WebdynSun/MET_CarloGavazzi_EM271_Generic.ini)) |
| `SRC-CAR-004` | [EM530_EM540_Modbus_Communication_Protocol.pdf](./EM530_EM540_Modbus_Communication_Protocol.pdf) | `primary_spec` | `PDF` | 670.1 KiB | `a8e58408f1437a82...` | [`MET_CarloGavazzi_EM530_EM540_Generic.csv`](../../production/CarloGavazzi/EM530_EM540/WebdynSunPM/MET_CarloGavazzi_EM530_EM540_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM530_EM540/WebdynSun/MET_CarloGavazzi_EM530_EM540_Generic.ini)) |
| `SRC-CAR-005` | [WM15-modbus_registers-V1-1-20192510.pdf](./WM15-modbus_registers-V1-1-20192510.pdf) | `primary_spec` | `PDF` | 789.0 KiB | `838c15f69920fced...` | [`MET_CarloGavazzi_WM15_Generic.csv`](../../production/CarloGavazzi/WM15/WebdynSunPM/MET_CarloGavazzi_WM15_Generic.csv) ([`.ini`](../../production/CarloGavazzi/WM15/WebdynSun/MET_CarloGavazzi_WM15_Generic.ini)) |
| `SRC-CAR-006` | [WM20-modbus_registers.pdf](./WM20-modbus_registers.pdf) | `primary_spec` | `PDF` | 593.4 KiB | `9a84d1cffe7f4ba3...` | [`MET_CarloGavazzi_WM20_Generic.csv`](../../production/CarloGavazzi/WM20/WebdynSunPM/MET_CarloGavazzi_WM20_Generic.csv) ([`.ini`](../../production/CarloGavazzi/WM20/WebdynSun/MET_CarloGavazzi_WM20_Generic.ini)) |
| `SRC-CAR-007` | [em111_em112_et112_cp.pdf](./em111_em112_et112_cp.pdf) | `primary_spec` | `PDF` | 500.2 KiB | `293e703256661673...` | [`MET_CarloGavazzi_EM11x_ET11x_Generic.csv`](../../production/CarloGavazzi/EM11x_ET11x/WebdynSunPM/MET_CarloGavazzi_EM11x_ET11x_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM11x_ET11x/WebdynSun/MET_CarloGavazzi_EM11x_ET11x_Generic.ini)) |
| `SRC-CAR-008` | [em210-modbus-table.pdf](./em210-modbus-table.pdf) | `primary_spec` | `PDF` | 153.6 KiB | `3d7f9d45fc7da0c9...` | [`MET_CarloGavazzi_EM210_Generic.csv`](../../production/CarloGavazzi/EM210/WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM210/WebdynSun/MET_CarloGavazzi_EM210_Generic.ini)) |
| `SRC-CAR-009` | [em24_modbus_table.pdf](./em24_modbus_table.pdf) | `primary_spec` | `PDF` | 643.5 KiB | `b0480349f67080d6...` | [`MET_CarloGavazzi_EM24_EM300_Generic.csv`](../../production/CarloGavazzi/EM24_EM300/WebdynSunPM/MET_CarloGavazzi_EM24_EM300_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM24_EM300/WebdynSun/MET_CarloGavazzi_EM24_EM300_Generic.ini)) |
| `SRC-CAR-010` | [em330_em340_et330_et340_cp.pdf](./em330_em340_et330_et340_cp.pdf) | `primary_spec` | `PDF` | 516.2 KiB | `9f5be6503aa5bb0f...` | [`MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv`](../../production/CarloGavazzi/EM3xx_ET3xx/WebdynSunPM/MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv) ([`.ini`](../../production/CarloGavazzi/EM3xx_ET3xx/WebdynSun/MET_CarloGavazzi_EM3xx_ET3xx_Generic.ini)) |
| `SRC-CAR-011` | [wm50_modbus_registers.pdf](./wm50_modbus_registers.pdf) | `primary_spec` | `PDF` | 913.0 KiB | `33bf99cec4b52118...` | [`MET_CarloGavazzi_WM50_Generic.csv`](../../production/CarloGavazzi/WM50/WebdynSunPM/MET_CarloGavazzi_WM50_Generic.csv) ([`.ini`](../../production/CarloGavazzi/WM50/WebdynSun/MET_CarloGavazzi_WM50_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_CarloGavazzi_EM11x_ET11x_Generic.csv`](../../production/CarloGavazzi/EM11x_ET11x/WebdynSunPM/MET_CarloGavazzi_EM11x_ET11x_Generic.csv) | [em111_em112_et112_cp.pdf](./em111_em112_et112_cp.pdf) |
| [`MET_CarloGavazzi_EM210_Generic.csv`](../../production/CarloGavazzi/EM210/WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv) | [EM210_MV - CP Ver.1 Rev.4 - 20220826.pdf](./EM210_MV%20-%20CP%20Ver.1%20Rev.4%20-%2020220826.pdf) |
| [`MET_CarloGavazzi_EM210_Generic.csv`](../../production/CarloGavazzi/EM210/WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv) | [em210-modbus-table.pdf](./em210-modbus-table.pdf) |
| [`MET_CarloGavazzi_EM21_Generic.csv`](../../production/CarloGavazzi/EM21/WebdynSunPM/MET_CarloGavazzi_EM21_Generic.csv) | [EM21 COMMUNICATION PROTOCOL_V1r2 2010.pdf](./EM21%20COMMUNICATION%20PROTOCOL_V1r2%202010.pdf) |
| [`MET_CarloGavazzi_EM24_EM300_Generic.csv`](../../production/CarloGavazzi/EM24_EM300/WebdynSunPM/MET_CarloGavazzi_EM24_EM300_Generic.csv) | [em24_modbus_table.pdf](./em24_modbus_table.pdf) |
| [`MET_CarloGavazzi_EM271_Generic.csv`](../../production/CarloGavazzi/EM271/WebdynSunPM/MET_CarloGavazzi_EM271_Generic.csv) | [EM271 CP V0R0 ENG.PDF](./EM271%20CP%20V0R0%20ENG.PDF) |
| [`MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv`](../../production/CarloGavazzi/EM3xx_ET3xx/WebdynSunPM/MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv) | [em330_em340_et330_et340_cp.pdf](./em330_em340_et330_et340_cp.pdf) |
| [`MET_CarloGavazzi_EM530_EM540_Generic.csv`](../../production/CarloGavazzi/EM530_EM540/WebdynSunPM/MET_CarloGavazzi_EM530_EM540_Generic.csv) | [EM530_EM540_Modbus_Communication_Protocol.pdf](./EM530_EM540_Modbus_Communication_Protocol.pdf) |
| [`MET_CarloGavazzi_WM15_Generic.csv`](../../production/CarloGavazzi/WM15/WebdynSunPM/MET_CarloGavazzi_WM15_Generic.csv) | [WM15-modbus_registers-V1-1-20192510.pdf](./WM15-modbus_registers-V1-1-20192510.pdf) |
| [`MET_CarloGavazzi_WM20_Generic.csv`](../../production/CarloGavazzi/WM20/WebdynSunPM/MET_CarloGavazzi_WM20_Generic.csv) | [WM20-modbus_registers.pdf](./WM20-modbus_registers.pdf) |
| [`MET_CarloGavazzi_WM50_Generic.csv`](../../production/CarloGavazzi/WM50/WebdynSunPM/MET_CarloGavazzi_WM50_Generic.csv) | [wm50_modbus_registers.pdf](./wm50_modbus_registers.pdf) |
