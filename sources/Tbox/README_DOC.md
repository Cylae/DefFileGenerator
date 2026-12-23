# Tbox — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Tbox/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Tbox`
- **Sources officielles archivées** : `1`
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Tbox/README_DOC.md`](../../production/Tbox/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-TBO-001` | [Acero_Dondish_SCADA_Gateway_Modbus_Registers.xlsx](./Acero_Dondish_SCADA_Gateway_Modbus_Registers.xlsx) | `XLSX` | 52.8 KiB | `c4abe9f537a2bef0...` | [`COM_Tbox_Acero_SCADA_Generic.csv`](../../production/Tbox/Acero_SCADA/WebdynSunPM/COM_Tbox_Acero_SCADA_Generic.csv) ([`.ini`](../../production/Tbox/Acero_SCADA/WebdynSun/COM_Tbox_Acero_SCADA_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`COM_Tbox_Acero_SCADA_Generic.csv`](../../production/Tbox/Acero_SCADA/WebdynSunPM/COM_Tbox_Acero_SCADA_Generic.csv) | [Acero_Dondish_SCADA_Gateway_Modbus_Registers.xlsx](./Acero_Dondish_SCADA_Gateway_Modbus_Registers.xlsx) |
