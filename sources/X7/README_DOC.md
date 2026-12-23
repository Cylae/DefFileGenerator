# X7 — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/X7/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `X7`
- **Sources officielles archivées** : `1` (`1` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus TCP (FC 03, 04, 06, 16)
- **Paramètres série / réseau** : TCP Port 502 | Modbus TCP encapsulation | 0-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/X7/README_DOC.md`](../../production/X7/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-X7-001` | [X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx](./X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx) | `primary_spec` | `XLSX` | 55.7 KiB | `17630570efc930b4...` | [`BAT_X7_X7_BESS_Generic.csv`](../../production/X7/X7_BESS/WebdynSunPM/BAT_X7_X7_BESS_Generic.csv) ([`.ini`](../../production/X7/X7_BESS/WebdynSun/BAT_X7_X7_BESS_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`BAT_X7_X7_BESS_Generic.csv`](../../production/X7/X7_BESS/WebdynSunPM/BAT_X7_X7_BESS_Generic.csv) | [X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx](./X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx) |
