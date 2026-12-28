# go-e — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/go-e/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `go-e`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/go-e/README_DOC.md`](../../production/go-e/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-GO--001` | [go-eCharger_API_v2_modbus-en.md](./go-eCharger_API_v2_modbus-en.md) | `primary_spec` | `MD` | 16.8 KiB | `6e5451840cd0ef12...` | [`OTH_go-e_go_eCharger_API_v2_Generic.csv`](../../production/go-e/go_eCharger_API_v2/WebdynSunPM/OTH_go-e_go_eCharger_API_v2_Generic.csv) ([`.ini`](../../production/go-e/go_eCharger_API_v2/WebdynSun/OTH_go-e_go_eCharger_API_v2_Generic.ini)) |
| `SRC-GO--002` | [go-eController_modbus-en.md](./go-eController_modbus-en.md) | `primary_spec` | `MD` | 31.5 KiB | `291a66cdf7859615...` | [`MET_go-e_go_eController_Generic.csv`](../../production/go-e/go_eController/WebdynSunPM/MET_go-e_go_eController_Generic.csv) ([`.ini`](../../production/go-e/go_eController/WebdynSun/MET_go-e_go_eController_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_go-e_go_eController_Generic.csv`](../../production/go-e/go_eController/WebdynSunPM/MET_go-e_go_eController_Generic.csv) | [go-eController_modbus-en.md](./go-eController_modbus-en.md) |
| [`OTH_go-e_go_eCharger_API_v2_Generic.csv`](../../production/go-e/go_eCharger_API_v2/WebdynSunPM/OTH_go-e_go_eCharger_API_v2_Generic.csv) | [go-eCharger_API_v2_modbus-en.md](./go-eCharger_API_v2_modbus-en.md) |
