# Teltonika — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Teltonika/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Teltonika`
- **Sources officielles archivées** : `4` (`4` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Teltonika/README_DOC.md`](../../production/Teltonika/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-TEL-001` | [Teltonika_RUT241_Monitoring_via_Modbus.html](./Teltonika_RUT241_Monitoring_via_Modbus.html) | `primary_spec` | `HTML` | 105.1 KiB | `4dcbd3319e158444...` | [`COM_Teltonika_RUT241_Generic.csv`](../../production/Teltonika/RUT241/WebdynSunPM/COM_Teltonika_RUT241_Generic.csv) ([`.ini`](../../production/Teltonika/RUT241/WebdynSun/COM_Teltonika_RUT241_Generic.ini)) |
| `SRC-TEL-002` | [Teltonika_RUT956_Monitoring_via_Modbus.html](./Teltonika_RUT956_Monitoring_via_Modbus.html) | `primary_spec` | `HTML` | 112.9 KiB | `e2c02830f823c7fc...` | [`COM_Teltonika_RUT956_Generic.csv`](../../production/Teltonika/RUT956/WebdynSunPM/COM_Teltonika_RUT956_Generic.csv) ([`.ini`](../../production/Teltonika/RUT956/WebdynSun/COM_Teltonika_RUT956_Generic.ini)) |
| `SRC-TEL-003` | [Teltonika_RUTX11_Monitoring_via_Modbus.html](./Teltonika_RUTX11_Monitoring_via_Modbus.html) | `primary_spec` | `HTML` | 98.2 KiB | `04153dc7a8033c5c...` | [`COM_Teltonika_RUTX11_Generic.csv`](../../production/Teltonika/RUTX11/WebdynSunPM/COM_Teltonika_RUTX11_Generic.csv) ([`.ini`](../../production/Teltonika/RUTX11/WebdynSun/COM_Teltonika_RUTX11_Generic.ini)) |
| `SRC-TEL-004` | [Teltonika_TRB145_Monitoring_via_Modbus.html](./Teltonika_TRB145_Monitoring_via_Modbus.html) | `primary_spec` | `HTML` | 104.5 KiB | `2ea6577659928955...` | [`COM_Teltonika_TRB145_Generic.csv`](../../production/Teltonika/TRB145/WebdynSunPM/COM_Teltonika_TRB145_Generic.csv) ([`.ini`](../../production/Teltonika/TRB145/WebdynSun/COM_Teltonika_TRB145_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`COM_Teltonika_RUT241_Generic.csv`](../../production/Teltonika/RUT241/WebdynSunPM/COM_Teltonika_RUT241_Generic.csv) | [Teltonika_RUT241_Monitoring_via_Modbus.html](./Teltonika_RUT241_Monitoring_via_Modbus.html) |
| [`COM_Teltonika_RUT956_Generic.csv`](../../production/Teltonika/RUT956/WebdynSunPM/COM_Teltonika_RUT956_Generic.csv) | [Teltonika_RUT956_Monitoring_via_Modbus.html](./Teltonika_RUT956_Monitoring_via_Modbus.html) |
| [`COM_Teltonika_RUTX11_Generic.csv`](../../production/Teltonika/RUTX11/WebdynSunPM/COM_Teltonika_RUTX11_Generic.csv) | [Teltonika_RUTX11_Monitoring_via_Modbus.html](./Teltonika_RUTX11_Monitoring_via_Modbus.html) |
| [`COM_Teltonika_TRB145_Generic.csv`](../../production/Teltonika/TRB145/WebdynSunPM/COM_Teltonika_TRB145_Generic.csv) | [Teltonika_TRB145_Monitoring_via_Modbus.html](./Teltonika_TRB145_Monitoring_via_Modbus.html) |
