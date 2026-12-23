# Acrel — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Acrel/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Acrel`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU (FC 03)
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None/Even parity, 1 stop bit | 0-based (Registers 0x0000..) | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Acrel/README_DOC.md`](../../production/Acrel/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ACR-001` | [DTSD1352-Manual.pdf](./DTSD1352-Manual.pdf) | `primary_spec` | `PDF` | 1340.6 KiB | `c625318b4b99cb9e...` | [`MET_Acrel_DTSD1352_Generic.csv`](../../production/Acrel/DTSD1352/WebdynSunPM/MET_Acrel_DTSD1352_Generic.csv) ([`.ini`](../../production/Acrel/DTSD1352/WebdynSun/MET_Acrel_DTSD1352_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Acrel_DTSD1352_Generic.csv`](../../production/Acrel/DTSD1352/WebdynSunPM/MET_Acrel_DTSD1352_Generic.csv) | [DTSD1352-Manual.pdf](./DTSD1352-Manual.pdf) |
