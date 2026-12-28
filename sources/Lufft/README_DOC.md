# Lufft — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Lufft/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Lufft`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Lufft/README_DOC.md`](../../production/Lufft/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-LUF-001` | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) | `primary_spec` | `PDF` | 4636.4 KiB | `43f8504f76014f8a...` | [`MET_Lufft_WS600_Generic.csv`](../../production/Lufft/WS600/WebdynSunPM/MET_Lufft_WS600_Generic.csv) ([`.ini`](../../production/Lufft/WS600/WebdynSun/MET_Lufft_WS600_Generic.ini))<br>[`SEN_Lufft_WS100_UMB_Generic.csv`](../../production/Lufft/WS100_UMB/WebdynSunPM/SEN_Lufft_WS100_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS100_UMB/WebdynSun/SEN_Lufft_WS100_UMB_Generic.ini))<br>[`SEN_Lufft_WS200_UMB_Generic.csv`](../../production/Lufft/WS200_UMB/WebdynSunPM/SEN_Lufft_WS200_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS200_UMB/WebdynSun/SEN_Lufft_WS200_UMB_Generic.ini))<br>[`SEN_Lufft_WS300_UMB_Generic.csv`](../../production/Lufft/WS300_UMB/WebdynSunPM/SEN_Lufft_WS300_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS300_UMB/WebdynSun/SEN_Lufft_WS300_UMB_Generic.ini))<br>[`SEN_Lufft_WS301_UMB_Generic.csv`](../../production/Lufft/WS301_UMB/WebdynSunPM/SEN_Lufft_WS301_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS301_UMB/WebdynSun/SEN_Lufft_WS301_UMB_Generic.ini))<br>[`SEN_Lufft_WS400_UMB_Generic.csv`](../../production/Lufft/WS400_UMB/WebdynSunPM/SEN_Lufft_WS400_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS400_UMB/WebdynSun/SEN_Lufft_WS400_UMB_Generic.ini))<br>[`SEN_Lufft_WS401_UMB_Generic.csv`](../../production/Lufft/WS401_UMB/WebdynSunPM/SEN_Lufft_WS401_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS401_UMB/WebdynSun/SEN_Lufft_WS401_UMB_Generic.ini))<br>[`SEN_Lufft_WS500_UMB_Generic.csv`](../../production/Lufft/WS500_UMB/WebdynSunPM/SEN_Lufft_WS500_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS500_UMB/WebdynSun/SEN_Lufft_WS500_UMB_Generic.ini))<br>[`SEN_Lufft_WS501_UMB_Generic.csv`](../../production/Lufft/WS501_UMB/WebdynSunPM/SEN_Lufft_WS501_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS501_UMB/WebdynSun/SEN_Lufft_WS501_UMB_Generic.ini))<br>[`SEN_Lufft_WS601_UMB_Generic.csv`](../../production/Lufft/WS601_UMB/WebdynSunPM/SEN_Lufft_WS601_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS601_UMB/WebdynSun/SEN_Lufft_WS601_UMB_Generic.ini))<br>[`SEN_Lufft_WS700_UMB_Generic.csv`](../../production/Lufft/WS700_UMB/WebdynSunPM/SEN_Lufft_WS700_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS700_UMB/WebdynSun/SEN_Lufft_WS700_UMB_Generic.ini))<br>[`SEN_Lufft_WS800_UMB_Generic.csv`](../../production/Lufft/WS800_UMB/WebdynSunPM/SEN_Lufft_WS800_UMB_Generic.csv) ([`.ini`](../../production/Lufft/WS800_UMB/WebdynSun/SEN_Lufft_WS800_UMB_Generic.ini)) |
| `SRC-LUF-002` | [Manual_WS10_FR.pdf](./Manual_WS10_FR.pdf) | `primary_spec` | `PDF` | 1397.4 KiB | `4bc233e2f52aa95b...` | [`SEN_Lufft_WS10_Generic.csv`](../../production/Lufft/WS10/WebdynSunPM/SEN_Lufft_WS10_Generic.csv) ([`.ini`](../../production/Lufft/WS10/WebdynSun/SEN_Lufft_WS10_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`MET_Lufft_WS600_Generic.csv`](../../production/Lufft/WS600/WebdynSunPM/MET_Lufft_WS600_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS100_UMB_Generic.csv`](../../production/Lufft/WS100_UMB/WebdynSunPM/SEN_Lufft_WS100_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS10_Generic.csv`](../../production/Lufft/WS10/WebdynSunPM/SEN_Lufft_WS10_Generic.csv) | [Manual_WS10_FR.pdf](./Manual_WS10_FR.pdf) |
| [`SEN_Lufft_WS200_UMB_Generic.csv`](../../production/Lufft/WS200_UMB/WebdynSunPM/SEN_Lufft_WS200_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS300_UMB_Generic.csv`](../../production/Lufft/WS300_UMB/WebdynSunPM/SEN_Lufft_WS300_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS301_UMB_Generic.csv`](../../production/Lufft/WS301_UMB/WebdynSunPM/SEN_Lufft_WS301_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS400_UMB_Generic.csv`](../../production/Lufft/WS400_UMB/WebdynSunPM/SEN_Lufft_WS400_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS401_UMB_Generic.csv`](../../production/Lufft/WS401_UMB/WebdynSunPM/SEN_Lufft_WS401_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS500_UMB_Generic.csv`](../../production/Lufft/WS500_UMB/WebdynSunPM/SEN_Lufft_WS500_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS501_UMB_Generic.csv`](../../production/Lufft/WS501_UMB/WebdynSunPM/SEN_Lufft_WS501_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS601_UMB_Generic.csv`](../../production/Lufft/WS601_UMB/WebdynSunPM/SEN_Lufft_WS601_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS700_UMB_Generic.csv`](../../production/Lufft/WS700_UMB/WebdynSunPM/SEN_Lufft_WS700_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
| [`SEN_Lufft_WS800_UMB_Generic.csv`](../../production/Lufft/WS800_UMB/WebdynSunPM/SEN_Lufft_WS800_UMB_Generic.csv) | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](./Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) |
