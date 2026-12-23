# Shelly — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Shelly/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Shelly`
- **Sources officielles archivées** : `4` (`4` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Shelly/README_DOC.md`](../../production/Shelly/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SHE-001` | [Shelly_Gen2_Cover_Official_Docs.html](./Shelly_Gen2_Cover_Official_Docs.html) | `primary_spec` | `HTML` | 248.4 KiB | `d1c00c229f72a05b...` | *Référence constructeur* |
| `SRC-SHE-002` | [Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html](./Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html) | `primary_spec` | `HTML` | 2.5 KiB | `a7beeaf79754cfd3...` | [`MET_Shelly_Pro_3EM_Generic.csv`](../../production/Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv) ([`.ini`](../../production/Shelly/Pro_3EM/WebdynSun/MET_Shelly_Pro_3EM_Generic.ini))<br>[`MET_Shelly_Pro_EM_50_Generic.csv`](../../production/Shelly/Pro_EM_50/WebdynSunPM/MET_Shelly_Pro_EM_50_Generic.csv) ([`.ini`](../../production/Shelly/Pro_EM_50/WebdynSun/MET_Shelly_Pro_EM_50_Generic.ini)) |
| `SRC-SHE-003` | [Shelly_Gen2_PM1_Official_Docs.html](./Shelly_Gen2_PM1_Official_Docs.html) | `primary_spec` | `HTML` | 147.3 KiB | `20122287fd3dded2...` | *Référence constructeur* |
| `SRC-SHE-004` | [Shelly_Gen2_Switch_Official_Docs.html](./Shelly_Gen2_Switch_Official_Docs.html) | `primary_spec` | `HTML` | 275.2 KiB | `c7d4c575b0847242...` | *Référence constructeur* |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Shelly_Pro_3EM_Generic.csv`](../../production/Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv) | [Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html](./Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html) |
| [`MET_Shelly_Pro_EM_50_Generic.csv`](../../production/Shelly/Pro_EM_50/WebdynSunPM/MET_Shelly_Pro_EM_50_Generic.csv) | [Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html](./Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html) |
