# Thies — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Thies/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Thies`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Thies/README_DOC.md`](../../production/Thies/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-THI-001` | [4.3352.x0.400-401_wind_transmitter_firstclass-advanced-x_eng.pdf](./4.3352.x0.400-401_wind_transmitter_firstclass-advanced-x_eng.pdf) | `primary_spec` | `PDF` | 4382.6 KiB | `1a0f38d54c345d04...` | [`SEN_Thies_Wind_Transmitter_Generic.csv`](../../production/Thies/Wind_Transmitter/WebdynSunPM/SEN_Thies_Wind_Transmitter_Generic.csv) ([`.ini`](../../production/Thies/Wind_Transmitter/WebdynSun/SEN_Thies_Wind_Transmitter_Generic.ini)) |
| `SRC-THI-002` | [4.92xx.x0.xxx_clima_sensor_us_e.pdf](./4.92xx.x0.xxx_clima_sensor_us_e.pdf) | `primary_spec` | `PDF` | 5168.9 KiB | `544a0f640ea959ad...` | [`SEN_Thies_CLIMA_Generic.csv`](../../production/Thies/CLIMA/WebdynSunPM/SEN_Thies_CLIMA_Generic.csv) ([`.ini`](../../production/Thies/CLIMA/WebdynSun/SEN_Thies_CLIMA_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_Thies_CLIMA_Generic.csv`](../../production/Thies/CLIMA/WebdynSunPM/SEN_Thies_CLIMA_Generic.csv) | [4.92xx.x0.xxx_clima_sensor_us_e.pdf](./4.92xx.x0.xxx_clima_sensor_us_e.pdf) |
| [`SEN_Thies_Wind_Transmitter_Generic.csv`](../../production/Thies/Wind_Transmitter/WebdynSunPM/SEN_Thies_Wind_Transmitter_Generic.csv) | [4.3352.x0.400-401_wind_transmitter_firstclass-advanced-x_eng.pdf](./4.3352.x0.400-401_wind_transmitter_firstclass-advanced-x_eng.pdf) |
