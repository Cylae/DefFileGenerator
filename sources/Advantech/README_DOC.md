# Advantech — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Advantech/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Advantech`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Advantech/README_DOC.md`](../../production/Advantech/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ADV-003` | [ADAM-6200_User_Manual_Ed.5_FINAL.pdf](./ADAM-6200_User_Manual_Ed.5_FINAL.pdf) | `primary_spec` | `PDF` | 7747.9 KiB | `c5dbd750c3cc4bf5...` | [`OTH_Advantech_6224_Generic.csv`](../../production/Advantech/6224/WebdynSunPM/OTH_Advantech_6224_Generic.csv) ([`.ini`](../../production/Advantech/6224/WebdynSun/OTH_Advantech_6224_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`OTH_Advantech_6224_Generic.csv`](../../production/Advantech/6224/WebdynSunPM/OTH_Advantech_6224_Generic.csv) | [ADAM-6200_User_Manual_Ed.5_FINAL.pdf](./ADAM-6200_User_Manual_Ed.5_FINAL.pdf) |
