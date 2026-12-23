# Efacec — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Efacec/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Efacec`
- **Sources officielles archivées** : `4`
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Efacec/README_DOC.md`](../../production/Efacec/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-EFA-001` | [Exemplo de Mapeamento PV500 Reflexos.xlsx](./Exemplo%20de%20Mapeamento%20PV500%20Reflexos.xlsx) | `XLSX` | 13.5 KiB | `248a6311d1845b16...` | [`OTH_Efacec_Exemplo_de_Generic.csv`](../../production/Efacec/Exemplo_de/WebdynSunPM/OTH_Efacec_Exemplo_de_Generic.csv) ([`.ini`](../../production/Efacec/Exemplo_de/WebdynSun/OTH_Efacec_Exemplo_de_Generic.ini))<br>[`OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv`](../../production/Efacec/ntu-pv500.mbmap-0.2.3/WebdynSunPM/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv) ([`.ini`](../../production/Efacec/ntu-pv500.mbmap-0.2.3/WebdynSun/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.ini)) |
| `SRC-EFA-002` | [PV250HE_PV375HE_PV500HE -  Communication Protocol_Mod. ESER 100-10-09_20101028.pdf](./PV250HE_PV375HE_PV500HE%20-%20%20Communication%20Protocol_Mod.%20ESER%20100-10-09_20101028.pdf) | `PDF` | 164.5 KiB | `aee8b171990949f6...` | [`INV_Efacec_PV250HE_PV375HE_Generic.csv`](../../production/Efacec/PV250HE_PV375HE/WebdynSunPM/INV_Efacec_PV250HE_PV375HE_Generic.csv) ([`.ini`](../../production/Efacec/PV250HE_PV375HE/WebdynSun/INV_Efacec_PV250HE_PV375HE_Generic.ini)) |
| `SRC-EFA-003` | [PV250HE_PV375HE_PV500HE_Operating Manual_Mod. ESER 99-10-08.pdf](./PV250HE_PV375HE_PV500HE_Operating%20Manual_Mod.%20ESER%2099-10-08.pdf) | `PDF` | 935.6 KiB | `070c0019afda9acf...` | [`INV_Efacec_PV250HE_PV375HE_Generic.csv`](../../production/Efacec/PV250HE_PV375HE/WebdynSunPM/INV_Efacec_PV250HE_PV375HE_Generic.csv) ([`.ini`](../../production/Efacec/PV250HE_PV375HE/WebdynSun/INV_Efacec_PV250HE_PV375HE_Generic.ini)) |
| `SRC-EFA-004` | [ntu-pv500.mbmap-0.2.3.xlsx](./ntu-pv500.mbmap-0.2.3.xlsx) | `XLSX` | 30.1 KiB | `e7af2a4c6ee74a44...` | [`OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv`](../../production/Efacec/ntu-pv500.mbmap-0.2.3/WebdynSunPM/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv) ([`.ini`](../../production/Efacec/ntu-pv500.mbmap-0.2.3/WebdynSun/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Efacec_PV250HE_PV375HE_Generic.csv`](../../production/Efacec/PV250HE_PV375HE/WebdynSunPM/INV_Efacec_PV250HE_PV375HE_Generic.csv) | [PV250HE_PV375HE_PV500HE -  Communication Protocol_Mod. ESER 100-10-09_20101028.pdf](./PV250HE_PV375HE_PV500HE%20-%20%20Communication%20Protocol_Mod.%20ESER%20100-10-09_20101028.pdf) |
| [`INV_Efacec_PV250HE_PV375HE_Generic.csv`](../../production/Efacec/PV250HE_PV375HE/WebdynSunPM/INV_Efacec_PV250HE_PV375HE_Generic.csv) | [PV250HE_PV375HE_PV500HE_Operating Manual_Mod. ESER 99-10-08.pdf](./PV250HE_PV375HE_PV500HE_Operating%20Manual_Mod.%20ESER%2099-10-08.pdf) |
| [`OTH_Efacec_Exemplo_de_Generic.csv`](../../production/Efacec/Exemplo_de/WebdynSunPM/OTH_Efacec_Exemplo_de_Generic.csv) | [Exemplo de Mapeamento PV500 Reflexos.xlsx](./Exemplo%20de%20Mapeamento%20PV500%20Reflexos.xlsx) |
| [`OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv`](../../production/Efacec/ntu-pv500.mbmap-0.2.3/WebdynSunPM/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv) | [Exemplo de Mapeamento PV500 Reflexos.xlsx](./Exemplo%20de%20Mapeamento%20PV500%20Reflexos.xlsx) |
| [`OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv`](../../production/Efacec/ntu-pv500.mbmap-0.2.3/WebdynSunPM/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv) | [ntu-pv500.mbmap-0.2.3.xlsx](./ntu-pv500.mbmap-0.2.3.xlsx) |
