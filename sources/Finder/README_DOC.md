# Finder — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Finder/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Finder`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Finder/README_DOC.md`](../../production/Finder/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-FIN-001` | [Finder_7M24_7M38_Modbus.pdf](./Finder_7M24_7M38_Modbus.pdf) | `primary_spec` | `PDF` | 840.9 KiB | `7c7c1fb3c8e2f709...` | [`MET_Finder_7M24_Generic.csv`](../../production/Finder/7M24/WebdynSunPM/MET_Finder_7M24_Generic.csv) ([`.ini`](../../production/Finder/7M24/WebdynSun/MET_Finder_7M24_Generic.ini))<br>[`MET_Finder_7M38_Generic.csv`](../../production/Finder/7M38/WebdynSunPM/MET_Finder_7M38_Generic.csv) ([`.ini`](../../production/Finder/7M38/WebdynSun/MET_Finder_7M38_Generic.ini)) |
| `SRC-FIN-002` | [PRT_Modbus_7E_64_68_78_86EN.pdf](./PRT_Modbus_7E_64_68_78_86EN.pdf) | `primary_spec` | `PDF` | 1087.7 KiB | `2080406a36145d4e...` | [`MET_Finder_7E_78_86_Generic.csv`](../../production/Finder/7E_78_86/WebdynSunPM/MET_Finder_7E_78_86_Generic.csv) ([`.ini`](../../production/Finder/7E_78_86/WebdynSun/MET_Finder_7E_78_86_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Finder_7E_78_86_Generic.csv`](../../production/Finder/7E_78_86/WebdynSunPM/MET_Finder_7E_78_86_Generic.csv) | [PRT_Modbus_7E_64_68_78_86EN.pdf](./PRT_Modbus_7E_64_68_78_86EN.pdf) |
| [`MET_Finder_7M24_Generic.csv`](../../production/Finder/7M24/WebdynSunPM/MET_Finder_7M24_Generic.csv) | [Finder_7M24_7M38_Modbus.pdf](./Finder_7M24_7M38_Modbus.pdf) |
| [`MET_Finder_7M38_Generic.csv`](../../production/Finder/7M38/WebdynSunPM/MET_Finder_7M38_Generic.csv) | [Finder_7M24_7M38_Modbus.pdf](./Finder_7M24_7M38_Modbus.pdf) |
