# Refusol — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Refusol/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Refusol`
- **Sources officielles archivées** : `1` (`0` spécification(s) Modbus/SunSpec, `1` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Refusol/README_DOC.md`](../../production/Refusol/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-REF-001` | [Datasheet REFU 100K.pdf](./Datasheet%20REFU%20100K.pdf) | `datasheet_reference` | `PDF` | 961.1 KiB | `267293817bab5dbd...` | [`INV_Refusol_GENERIC_Generic.csv`](../../production/Refusol/Generic/WebdynSunPM/INV_Refusol_GENERIC_Generic.csv) ([`.ini`](../../production/Refusol/Generic/WebdynSun/INV_Refusol_GENERIC_Generic.ini))<br>[`OTH_Refusol_REFU-Modbus_Protocol_Generic.csv`](../../production/Refusol/REFU-Modbus_Protocol/WebdynSunPM/OTH_Refusol_REFU-Modbus_Protocol_Generic.csv) ([`.ini`](../../production/Refusol/REFU-Modbus_Protocol/WebdynSun/OTH_Refusol_REFU-Modbus_Protocol_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Refusol_GENERIC_Generic.csv`](../../production/Refusol/Generic/WebdynSunPM/INV_Refusol_GENERIC_Generic.csv) | [Datasheet REFU 100K.pdf](./Datasheet%20REFU%20100K.pdf) |
| [`OTH_Refusol_REFU-Modbus_Protocol_Generic.csv`](../../production/Refusol/REFU-Modbus_Protocol/WebdynSunPM/OTH_Refusol_REFU-Modbus_Protocol_Generic.csv) | [Datasheet REFU 100K.pdf](./Datasheet%20REFU%20100K.pdf) |
