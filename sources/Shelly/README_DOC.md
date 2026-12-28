# Shelly — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Shelly/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Shelly`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Shelly/README_DOC.md`](../../production/Shelly/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SHE-001` | [Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html](./Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html) | `primary_spec` | `HTML` | 2.5 KiB | `a7beeaf79754cfd3...` | [`MET_Shelly_Pro_3EM_Generic.csv`](../../production/Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv) ([`.ini`](../../production/Shelly/Pro_3EM/WebdynSun/MET_Shelly_Pro_3EM_Generic.ini))<br>[`MET_Shelly_Pro_EM_50_Generic.csv`](../../production/Shelly/Pro_EM_50/WebdynSunPM/MET_Shelly_Pro_EM_50_Generic.csv) ([`.ini`](../../production/Shelly/Pro_EM_50/WebdynSun/MET_Shelly_Pro_EM_50_Generic.ini)) |
| `SRC-SHE-002` | [Shelly_Gen2_Switch_Official_Docs.html](./Shelly_Gen2_Switch_Official_Docs.html) | `primary_spec` | `HTML` | 275.2 KiB | `c7d4c575b0847242...` | [`OTH_Shelly_Pro_Switch_Generic.csv`](../../production/Shelly/Pro_Switch/WebdynSunPM/OTH_Shelly_Pro_Switch_Generic.csv) ([`.ini`](../../production/Shelly/Pro_Switch/WebdynSun/OTH_Shelly_Pro_Switch_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Shelly_Pro_3EM_Generic.csv`](../../production/Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv) | [Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html](./Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html) |
| [`MET_Shelly_Pro_EM_50_Generic.csv`](../../production/Shelly/Pro_EM_50/WebdynSunPM/MET_Shelly_Pro_EM_50_Generic.csv) | [Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html](./Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html) |
| [`OTH_Shelly_Pro_Switch_Generic.csv`](../../production/Shelly/Pro_Switch/WebdynSunPM/OTH_Shelly_Pro_Switch_Generic.csv) | [Shelly_Gen2_Switch_Official_Docs.html](./Shelly_Gen2_Switch_Official_Docs.html) |
