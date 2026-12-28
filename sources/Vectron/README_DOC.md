# Vectron — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Vectron/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Vectron`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Vectron/README_DOC.md`](../../production/Vectron/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-VEC-001` | [Modbus_Vectron.csv](./Modbus_Vectron.csv) | `primary_spec` | `CSV` | 3.9 KiB | `1c13f044f609c619...` | [`INV_Vectron_RPS450TL_Generic.csv`](../../production/Vectron/RPS450TL/WebdynSunPM/INV_Vectron_RPS450TL_Generic.csv) ([`.ini`](../../production/Vectron/RPS450TL/WebdynSun/INV_Vectron_RPS450TL_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Vectron_RPS450TL_Generic.csv`](../../production/Vectron/RPS450TL/WebdynSunPM/INV_Vectron_RPS450TL_Generic.csv) | [Modbus_Vectron.csv](./Modbus_Vectron.csv) |
