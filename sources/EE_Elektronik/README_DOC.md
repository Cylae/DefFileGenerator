# EE_Elektronik — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/EE_Elektronik/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `EE_Elektronik`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/EE_Elektronik/README_DOC.md`](../../production/EE_Elektronik/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-EE_-001` | [EE210_User_Manual.pdf](./EE210_User_Manual.pdf) | `primary_spec` | `PDF` | 3810.8 KiB | `8a8a48229ebf53ba...` | [`SEN_EE_Elektronik_EE210_Float32_Generic.csv`](../../production/EE_Elektronik/EE210_Float32/WebdynSunPM/SEN_EE_Elektronik_EE210_Float32_Generic.csv) ([`.ini`](../../production/EE_Elektronik/EE210_Float32/WebdynSun/SEN_EE_Elektronik_EE210_Float32_Generic.ini))<br>[`SEN_EE_Elektronik_EE210_Int16_Generic.csv`](../../production/EE_Elektronik/EE210_Int16/WebdynSunPM/SEN_EE_Elektronik_EE210_Int16_Generic.csv) ([`.ini`](../../production/EE_Elektronik/EE210_Int16/WebdynSun/SEN_EE_Elektronik_EE210_Int16_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_EE_Elektronik_EE210_Float32_Generic.csv`](../../production/EE_Elektronik/EE210_Float32/WebdynSunPM/SEN_EE_Elektronik_EE210_Float32_Generic.csv) | [EE210_User_Manual.pdf](./EE210_User_Manual.pdf) |
| [`SEN_EE_Elektronik_EE210_Int16_Generic.csv`](../../production/EE_Elektronik/EE210_Int16/WebdynSunPM/SEN_EE_Elektronik_EE210_Int16_Generic.csv) | [EE210_User_Manual.pdf](./EE210_User_Manual.pdf) |
