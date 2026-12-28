# Seven — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Seven/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Seven`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Seven/README_DOC.md`](../../production/Seven/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-SEV-001` | [3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf](./3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf) | `primary_spec` | `PDF` | 239.4 KiB | `6ed2de5368e2cf3d...` | [`SEN_Seven_3S-IS_8.0_Generic.csv`](../../production/Seven/3S-IS_8.0/WebdynSunPM/SEN_Seven_3S-IS_8.0_Generic.csv) ([`.ini`](../../production/Seven/3S-IS_8.0/WebdynSun/SEN_Seven_3S-IS_8.0_Generic.ini))<br>[`SEN_Seven_3S-IS_8_Generic.csv`](../../production/Seven/3S-IS_8/WebdynSunPM/SEN_Seven_3S-IS_8_Generic.csv) ([`.ini`](../../production/Seven/3S-IS_8/WebdynSun/SEN_Seven_3S-IS_8_Generic.ini))<br>[`SEN_Seven_3S-IS_Generic.csv`](../../production/Seven/3S-IS/WebdynSunPM/SEN_Seven_3S-IS_Generic.csv) ([`.ini`](../../production/Seven/3S-IS/WebdynSun/SEN_Seven_3S-IS_Generic.ini))<br>[`SEN_Seven_SEVENSENSORSOLUTION_3SIS_Generic.csv`](../../production/Seven/SEVENSENSORSOLUTION_3SIS/WebdynSunPM/SEN_Seven_SEVENSENSORSOLUTION_3SIS_Generic.csv) ([`.ini`](../../production/Seven/SEVENSENSORSOLUTION_3SIS/WebdynSun/SEN_Seven_SEVENSENSORSOLUTION_3SIS_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`SEN_Seven_3S-IS_8.0_Generic.csv`](../../production/Seven/3S-IS_8.0/WebdynSunPM/SEN_Seven_3S-IS_8.0_Generic.csv) | [3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf](./3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf) |
| [`SEN_Seven_3S-IS_8_Generic.csv`](../../production/Seven/3S-IS_8/WebdynSunPM/SEN_Seven_3S-IS_8_Generic.csv) | [3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf](./3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf) |
| [`SEN_Seven_3S-IS_Generic.csv`](../../production/Seven/3S-IS/WebdynSunPM/SEN_Seven_3S-IS_Generic.csv) | [3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf](./3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf) |
| [`SEN_Seven_SEVENSENSORSOLUTION_3SIS_Generic.csv`](../../production/Seven/SEVENSENSORSOLUTION_3SIS/WebdynSunPM/SEN_Seven_SEVENSENSORSOLUTION_3SIS_Generic.csv) | [3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf](./3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf) |
