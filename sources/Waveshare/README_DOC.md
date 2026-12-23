# Waveshare — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Waveshare/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Waveshare`
- **Sources officielles archivées** : `5` (`5` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Waveshare/README_DOC.md`](../../production/Waveshare/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-WAV-001` | [Waveshare_Modbus_RTU_Analog_Input_8CH.html](./Waveshare_Modbus_RTU_Analog_Input_8CH.html) | `primary_spec` | `HTML` | 70.3 KiB | `09b457da7d52009c...` | [`SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Analog_Input_8CH/WebdynSunPM/SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv) ([`.ini`](../../production/Waveshare/Modbus_RTU_Analog_Input_8CH/WebdynSun/SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.ini)) |
| `SRC-WAV-002` | [Waveshare_Modbus_RTU_IO_8CH.html](./Waveshare_Modbus_RTU_IO_8CH.html) | `primary_spec` | `HTML` | 93.6 KiB | `a6dbc0dcc9cf0d0e...` | [`OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_IO_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv) ([`.ini`](../../production/Waveshare/Modbus_RTU_IO_8CH/WebdynSun/OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.ini)) |
| `SRC-WAV-003` | [Waveshare_Modbus_RTU_Relay.html](./Waveshare_Modbus_RTU_Relay.html) | `primary_spec` | `HTML` | 81.0 KiB | `0583e2cc19f00c92...` | [`OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Relay_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv) ([`.ini`](../../production/Waveshare/Modbus_RTU_Relay_8CH/WebdynSun/OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.ini)) |
| `SRC-WAV-004` | [Waveshare_Modbus_RTU_Relay_16CH.html](./Waveshare_Modbus_RTU_Relay_16CH.html) | `primary_spec` | `HTML` | 77.9 KiB | `8dcb88f4ef002d72...` | [`OTH_Waveshare_Modbus_RTU_Relay_16CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Relay_16CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_16CH_Generic.csv) ([`.ini`](../../production/Waveshare/Modbus_RTU_Relay_16CH/WebdynSun/OTH_Waveshare_Modbus_RTU_Relay_16CH_Generic.ini)) |
| `SRC-WAV-005` | [Waveshare_Modbus_RTU_Relay_32CH.html](./Waveshare_Modbus_RTU_Relay_32CH.html) | `primary_spec` | `HTML` | 78.2 KiB | `95ddce838f9a88cc...` | [`OTH_Waveshare_Modbus_RTU_Relay_32CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Relay_32CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_32CH_Generic.csv) ([`.ini`](../../production/Waveshare/Modbus_RTU_Relay_32CH/WebdynSun/OTH_Waveshare_Modbus_RTU_Relay_32CH_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_IO_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv) | [Waveshare_Modbus_RTU_IO_8CH.html](./Waveshare_Modbus_RTU_IO_8CH.html) |
| [`OTH_Waveshare_Modbus_RTU_Relay_16CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Relay_16CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_16CH_Generic.csv) | [Waveshare_Modbus_RTU_Relay_16CH.html](./Waveshare_Modbus_RTU_Relay_16CH.html) |
| [`OTH_Waveshare_Modbus_RTU_Relay_32CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Relay_32CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_32CH_Generic.csv) | [Waveshare_Modbus_RTU_Relay_32CH.html](./Waveshare_Modbus_RTU_Relay_32CH.html) |
| [`OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Relay_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv) | [Waveshare_Modbus_RTU_Relay.html](./Waveshare_Modbus_RTU_Relay.html) |
| [`SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv`](../../production/Waveshare/Modbus_RTU_Analog_Input_8CH/WebdynSunPM/SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv) | [Waveshare_Modbus_RTU_Analog_Input_8CH.html](./Waveshare_Modbus_RTU_Analog_Input_8CH.html) |
