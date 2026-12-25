# Solis — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Solis/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Solis`
- **Sources officielles archivées** : `5` (`5` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based (Registers 3000.. / 33000..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Solis/README_DOC.md`](../../production/Solis/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SOL-009` | [RS485_MODBUS Solis PV Grid-Connected Inverter.pdf](./RS485_MODBUS%C2%A0Solis%20PV%C2%A0Grid-Connected%C2%A0Inverter.pdf) | `primary_spec` | `PDF` | 927.0 KiB | `e33c82d8a368edde...` | [`INV_Solis_GENERIC_GridTied_Generic.csv`](../../production/Solis/GENERIC_GridTied/WebdynSunPM/INV_Solis_GENERIC_GridTied_Generic.csv) ([`.ini`](../../production/Solis/GENERIC_GridTied/WebdynSun/INV_Solis_GENERIC_GridTied_Generic.ini))<br>[`INV_Solis_Inverter_Standard_Generic.csv`](../../production/Solis/Inverter_Standard/WebdynSunPM/INV_Solis_Inverter_Standard_Generic.csv) ([`.ini`](../../production/Solis/Inverter_Standard/WebdynSun/INV_Solis_Inverter_Standard_Generic.ini)) |
| `SRC-SOL-010` | [RS485_Solis_HybridInverters.pdf](./RS485_Solis_HybridInverters.pdf) | `primary_spec` | `PDF` | 689.3 KiB | `1a19b92441fa3047...` | [`INV_Solis_RHI_S6_Hybrid_Generic.csv`](../../production/Solis/RHI_S6_Hybrid/WebdynSunPM/INV_Solis_RHI_S6_Hybrid_Generic.csv) ([`.ini`](../../production/Solis/RHI_S6_Hybrid/WebdynSun/INV_Solis_RHI_S6_Hybrid_Generic.ini)) |
| `SRC-SOL-011` | [[Solis Grid-tied Inverters Latest Full 10.24]RS485_MODBUS Communication Protocol.pdf](./%5BSolis%20Grid-tied%20Inverters%20Latest%20Full%2010.24%5DRS485_MODBUS%20Communication%20Protocol.pdf) | `primary_spec` | `PDF` | 476.6 KiB | `e7708cb3fa0b1817...` | [`INV_Autarco_Solis_table2023_Generic.csv`](../../production/Autarco/Solis_table2023/WebdynSunPM/INV_Autarco_Solis_table2023_Generic.csv) ([`.ini`](../../production/Autarco/Solis_table2023/WebdynSun/INV_Autarco_Solis_table2023_Generic.ini))<br>[`OTH_Autarco_Modbus_Table_Generic.csv`](../../production/Autarco/Modbus_Table/WebdynSunPM/OTH_Autarco_Modbus_Table_Generic.csv) ([`.ini`](../../production/Autarco/Modbus_Table/WebdynSun/OTH_Autarco_Modbus_Table_Generic.ini)) |
| `SRC-SOL-012` | [[Without Control Grid-Tied EN 2021.5.26]RS485_MODBUS.pdf](./%5BWithout%20Control%20Grid-Tied%20EN%202021.5.26%5DRS485_MODBUS.pdf) | `primary_spec` | `PDF` | 589.7 KiB | `1f113c963a065145...` | [`INV_Solis_GENERIC_GridTied_Generic.csv`](../../production/Solis/GENERIC_GridTied/WebdynSunPM/INV_Solis_GENERIC_GridTied_Generic.csv) ([`.ini`](../../production/Solis/GENERIC_GridTied/WebdynSun/INV_Solis_GENERIC_GridTied_Generic.ini))<br>[`INV_Solis_Solis_25_66K_Controls.csv`](../../production/Solis/Solis_25_66K_Controls/WebdynSunPM/INV_Solis_Solis_25_66K_Controls.csv) ([`.ini`](../../production/Solis/Solis_25_66K_Controls/WebdynSun/INV_Solis_Solis_25_66K_Controls.ini)) |
| `SRC-SOL-013` | [sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx](./sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx) | `sunspec_pics` | `XLSX` | 33.9 KiB | `d58a97fcd0d0dfe2...` | [`INV_Solis_Solis_25_66K_Controls.csv`](../../production/Solis/Solis_25_66K_Controls/WebdynSunPM/INV_Solis_Solis_25_66K_Controls.csv) ([`.ini`](../../production/Solis/Solis_25_66K_Controls/WebdynSun/INV_Solis_Solis_25_66K_Controls.ini))<br>[`INV_Solis_Solis_25_66K_SunSpec.csv`](../../production/Solis/Solis_25_66K_SunSpec/WebdynSunPM/INV_Solis_Solis_25_66K_SunSpec.csv) ([`.ini`](../../production/Solis/Solis_25_66K_SunSpec/WebdynSun/INV_Solis_Solis_25_66K_SunSpec.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Autarco_Solis_table2023_Generic.csv`](../../production/Autarco/Solis_table2023/WebdynSunPM/INV_Autarco_Solis_table2023_Generic.csv) | [[Solis Grid-tied Inverters Latest Full 10.24]RS485_MODBUS Communication Protocol.pdf](./%5BSolis%20Grid-tied%20Inverters%20Latest%20Full%2010.24%5DRS485_MODBUS%20Communication%20Protocol.pdf) |
| [`INV_Solis_GENERIC_GridTied_Generic.csv`](../../production/Solis/GENERIC_GridTied/WebdynSunPM/INV_Solis_GENERIC_GridTied_Generic.csv) | [RS485_MODBUS Solis PV Grid-Connected Inverter.pdf](./RS485_MODBUS%C2%A0Solis%20PV%C2%A0Grid-Connected%C2%A0Inverter.pdf) |
| [`INV_Solis_GENERIC_GridTied_Generic.csv`](../../production/Solis/GENERIC_GridTied/WebdynSunPM/INV_Solis_GENERIC_GridTied_Generic.csv) | [[Without Control Grid-Tied EN 2021.5.26]RS485_MODBUS.pdf](./%5BWithout%20Control%20Grid-Tied%20EN%202021.5.26%5DRS485_MODBUS.pdf) |
| [`INV_Solis_Inverter_Standard_Generic.csv`](../../production/Solis/Inverter_Standard/WebdynSunPM/INV_Solis_Inverter_Standard_Generic.csv) | [RS485_MODBUS Solis PV Grid-Connected Inverter.pdf](./RS485_MODBUS%C2%A0Solis%20PV%C2%A0Grid-Connected%C2%A0Inverter.pdf) |
| [`INV_Solis_RHI_S6_Hybrid_Generic.csv`](../../production/Solis/RHI_S6_Hybrid/WebdynSunPM/INV_Solis_RHI_S6_Hybrid_Generic.csv) | [RS485_Solis_HybridInverters.pdf](./RS485_Solis_HybridInverters.pdf) |
| [`INV_Solis_Solis_25_66K_Controls.csv`](../../production/Solis/Solis_25_66K_Controls/WebdynSunPM/INV_Solis_Solis_25_66K_Controls.csv) | [[Without Control Grid-Tied EN 2021.5.26]RS485_MODBUS.pdf](./%5BWithout%20Control%20Grid-Tied%20EN%202021.5.26%5DRS485_MODBUS.pdf) |
| [`INV_Solis_Solis_25_66K_Controls.csv`](../../production/Solis/Solis_25_66K_Controls/WebdynSunPM/INV_Solis_Solis_25_66K_Controls.csv) | [sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx](./sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx) |
| [`INV_Solis_Solis_25_66K_SunSpec.csv`](../../production/Solis/Solis_25_66K_SunSpec/WebdynSunPM/INV_Solis_Solis_25_66K_SunSpec.csv) | [sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx](./sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx) |
| [`OTH_Autarco_Modbus_Table_Generic.csv`](../../production/Autarco/Modbus_Table/WebdynSunPM/OTH_Autarco_Modbus_Table_Generic.csv) | [[Solis Grid-tied Inverters Latest Full 10.24]RS485_MODBUS Communication Protocol.pdf](./%5BSolis%20Grid-tied%20Inverters%20Latest%20Full%2010.24%5DRS485_MODBUS%20Communication%20Protocol.pdf) |
