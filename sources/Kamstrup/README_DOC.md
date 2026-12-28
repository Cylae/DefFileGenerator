# Kamstrup — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Kamstrup/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Kamstrup`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Kamstrup/README_DOC.md`](../../production/Kamstrup/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-KAM-001` | [Kamstrup_MULTICAL_Modbus_Datagrams.pdf](./Kamstrup_MULTICAL_Modbus_Datagrams.pdf) | `primary_spec` | `PDF` | 3072.3 KiB | `cae0674c5e956f73...` | [`MET_Kamstrup_MULTICAL_403_603_803_Generic.csv`](../../production/Kamstrup/MULTICAL_403_603_803/WebdynSunPM/MET_Kamstrup_MULTICAL_403_603_803_Generic.csv) ([`.ini`](../../production/Kamstrup/MULTICAL_403_603_803/WebdynSun/MET_Kamstrup_MULTICAL_403_603_803_Generic.ini))<br>[`MET_Kamstrup_MULTICAL_803_Extended_Generic.csv`](../../production/Kamstrup/MULTICAL_803_Extended/WebdynSunPM/MET_Kamstrup_MULTICAL_803_Extended_Generic.csv) ([`.ini`](../../production/Kamstrup/MULTICAL_803_Extended/WebdynSun/MET_Kamstrup_MULTICAL_803_Extended_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Kamstrup_MULTICAL_403_603_803_Generic.csv`](../../production/Kamstrup/MULTICAL_403_603_803/WebdynSunPM/MET_Kamstrup_MULTICAL_403_603_803_Generic.csv) | [Kamstrup_MULTICAL_Modbus_Datagrams.pdf](./Kamstrup_MULTICAL_Modbus_Datagrams.pdf) |
| [`MET_Kamstrup_MULTICAL_803_Extended_Generic.csv`](../../production/Kamstrup/MULTICAL_803_Extended/WebdynSunPM/MET_Kamstrup_MULTICAL_803_Extended_Generic.csv) | [Kamstrup_MULTICAL_Modbus_Datagrams.pdf](./Kamstrup_MULTICAL_Modbus_Datagrams.pdf) |
