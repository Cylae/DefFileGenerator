# Greenheiss — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Greenheiss/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Greenheiss`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Greenheiss/README_DOC.md`](../../production/Greenheiss/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-GRE-001` | [GH-I Style & GH-IT 2M Modbus Communication Protocol.pdf](./GH-I%20Style%20%26%20GH-IT%202M%20Modbus%C2%A0Communication%C2%A0Protocol.pdf) | `primary_spec` | `PDF` | 322.9 KiB | `f11710d8bfedc7a8...` | [`INV_Greenheiss_GH-I_Style_Generic.csv`](../../production/Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv) ([`.ini`](../../production/Greenheiss/GH-I_Style/WebdynSun/INV_Greenheiss_GH-I_Style_Generic.ini)) |
| `SRC-GRE-002` | [GH-I Style & GH-IT 2M Modbus Communication Protocol.xlsx](./GH-I%20Style%20%26%20GH-IT%202M%20Modbus%C2%A0Communication%C2%A0Protocol.xlsx) | `primary_spec` | `XLSX` | 50.3 KiB | `64b7fdcdebcae219...` | [`INV_Greenheiss_GH-I_Style_Generic.csv`](../../production/Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv) ([`.ini`](../../production/Greenheiss/GH-I_Style/WebdynSun/INV_Greenheiss_GH-I_Style_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Greenheiss_GH-I_Style_Generic.csv`](../../production/Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv) | [GH-I Style & GH-IT 2M Modbus Communication Protocol.pdf](./GH-I%20Style%20%26%20GH-IT%202M%20Modbus%C2%A0Communication%C2%A0Protocol.pdf) |
| [`INV_Greenheiss_GH-I_Style_Generic.csv`](../../production/Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv) | [GH-I Style & GH-IT 2M Modbus Communication Protocol.xlsx](./GH-I%20Style%20%26%20GH-IT%202M%20Modbus%C2%A0Communication%C2%A0Protocol.xlsx) |
