# AlphaESS — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/AlphaESS/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `AlphaESS`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/AlphaESS/README_DOC.md`](../../production/AlphaESS/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ALP-001` | [AlphaESS_SMILET30_Modbus_RTU_V123.pdf](./AlphaESS_SMILET30_Modbus_RTU_V123.pdf) | `primary_spec` | `PDF` | 1810.6 KiB | `3911c2b307bc4f1e...` | [`BAT_AlphaESS_SMILE_T30_Generic.csv`](../../production/AlphaESS/SMILE_T30/WebdynSunPM/BAT_AlphaESS_SMILE_T30_Generic.csv) ([`.ini`](../../production/AlphaESS/SMILE_T30/WebdynSun/BAT_AlphaESS_SMILE_T30_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`BAT_AlphaESS_SMILE_T30_Generic.csv`](../../production/AlphaESS/SMILE_T30/WebdynSunPM/BAT_AlphaESS_SMILE_T30_Generic.csv) | [AlphaESS_SMILET30_Modbus_RTU_V123.pdf](./AlphaESS_SMILET30_Modbus_RTU_V123.pdf) |
