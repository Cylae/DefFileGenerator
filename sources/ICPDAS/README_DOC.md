# ICPDAS — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/ICPDAS/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `ICPDAS`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/ICPDAS/README_DOC.md`](../../production/ICPDAS/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ICP-001` | [ICPDAS_M7000_Modbus_DIO_Manual.pdf](./ICPDAS_M7000_Modbus_DIO_Manual.pdf) | `primary_spec` | `PDF` | 488.7 KiB | `1890243e678ba400...` | [`OTH_ICPDAS_M-7000_Generic.csv`](../../production/ICPDAS/M-7000/WebdynSunPM/OTH_ICPDAS_M-7000_Generic.csv) ([`.ini`](../../production/ICPDAS/M-7000/WebdynSun/OTH_ICPDAS_M-7000_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`OTH_ICPDAS_M-7000_Generic.csv`](../../production/ICPDAS/M-7000/WebdynSunPM/OTH_ICPDAS_M-7000_Generic.csv) | [ICPDAS_M7000_Modbus_DIO_Manual.pdf](./ICPDAS_M7000_Modbus_DIO_Manual.pdf) |
