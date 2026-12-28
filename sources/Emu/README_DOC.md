# Emu — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Emu/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Emu`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Emu/README_DOC.md`](../../production/Emu/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-EMU-001` | [1485_Manual_Modbus-Interface_Professional-II_EN.pdf](./1485_Manual_Modbus-Interface_Professional-II_EN.pdf) | `primary_spec` | `PDF` | 223.4 KiB | `21ef64683f654218...` | [`MET_Emu_PROFESIONNAL-II_Generic.csv`](../../production/Emu/PROFESIONNAL-II/WebdynSunPM/MET_Emu_PROFESIONNAL-II_Generic.csv) ([`.ini`](../../production/Emu/PROFESIONNAL-II/WebdynSun/MET_Emu_PROFESIONNAL-II_Generic.ini)) |
| `SRC-EMU-002` | [Manual_Modbus-TCP-Interface_Professional_EN.pdf](./Manual_Modbus-TCP-Interface_Professional_EN.pdf) | `primary_spec` | `PDF` | 241.7 KiB | `508b53dc3c6e1da7...` | [`MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv`](../../production/Emu/EMUELECTRONIC_EMUPROFESSIONAL/WebdynSunPM/MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv) ([`.ini`](../../production/Emu/EMUELECTRONIC_EMUPROFESSIONAL/WebdynSun/MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv`](../../production/Emu/EMUELECTRONIC_EMUPROFESSIONAL/WebdynSunPM/MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv) | [Manual_Modbus-TCP-Interface_Professional_EN.pdf](./Manual_Modbus-TCP-Interface_Professional_EN.pdf) |
| [`MET_Emu_PROFESIONNAL-II_Generic.csv`](../../production/Emu/PROFESIONNAL-II/WebdynSunPM/MET_Emu_PROFESIONNAL-II_Generic.csv) | [1485_Manual_Modbus-Interface_Professional-II_EN.pdf](./1485_Manual_Modbus-Interface_Professional-II_EN.pdf) |
