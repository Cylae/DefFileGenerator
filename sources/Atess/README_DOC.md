# Atess — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Atess/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Atess`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Atess/README_DOC.md`](../../production/Atess/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-ATE-001` | [Atess_Power_HPS-XX_series_Register_List.pdf](./Atess_Power_HPS-XX_series_Register_List.pdf) | `primary_spec` | `PDF` | 964.3 KiB | `8c86526e87011492...` | [`INV_Atess_GENERIC_Generic.csv`](../../production/Atess/Generic/WebdynSunPM/INV_Atess_GENERIC_Generic.csv) ([`.ini`](../../production/Atess/Generic/WebdynSun/INV_Atess_GENERIC_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Atess_GENERIC_Generic.csv`](../../production/Atess/Generic/WebdynSunPM/INV_Atess_GENERIC_Generic.csv) | [Atess_Power_HPS-XX_series_Register_List.pdf](./Atess_Power_HPS-XX_series_Register_List.pdf) |
