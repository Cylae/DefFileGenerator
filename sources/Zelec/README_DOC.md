# Zelec — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Zelec/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Zelec`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Zelec/README_DOC.md`](../../production/Zelec/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ZEL-001` | [notice-compteur-em3100purs-not015401fr.pdf](./notice-compteur-em3100purs-not015401fr.pdf) | `primary_spec` | `PDF` | 226.7 KiB | `23575c66c5f535b6...` | [`MET_Zelec_EM3100PURSM_Generic.csv`](../../production/Zelec/EM3100PURSM/WebdynSunPM/MET_Zelec_EM3100PURSM_Generic.csv) ([`.ini`](../../production/Zelec/EM3100PURSM/WebdynSun/MET_Zelec_EM3100PURSM_Generic.ini)) |
| `SRC-ZEL-002` | [notice-compteur-em35tcpurs-not015502fr.pdf](./notice-compteur-em35tcpurs-not015502fr.pdf) | `primary_spec` | `PDF` | 7359.4 KiB | `e3d5f78286046dc1...` | [`MET_Zelec_EM35TCPURS_Generic.csv`](../../production/Zelec/EM35TCPURS/WebdynSunPM/MET_Zelec_EM35TCPURS_Generic.csv) ([`.ini`](../../production/Zelec/EM35TCPURS/WebdynSun/MET_Zelec_EM35TCPURS_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Zelec_EM3100PURSM_Generic.csv`](../../production/Zelec/EM3100PURSM/WebdynSunPM/MET_Zelec_EM3100PURSM_Generic.csv) | [notice-compteur-em3100purs-not015401fr.pdf](./notice-compteur-em3100purs-not015401fr.pdf) |
| [`MET_Zelec_EM35TCPURS_Generic.csv`](../../production/Zelec/EM35TCPURS/WebdynSunPM/MET_Zelec_EM35TCPURS_Generic.csv) | [notice-compteur-em35tcpurs-not015502fr.pdf](./notice-compteur-em35tcpurs-not015502fr.pdf) |
