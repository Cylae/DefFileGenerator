# Jema — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Jema/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Jema`
- **Sources officielles archivées** : `2` (`2` spécification(s) Modbus/SunSpec, `0` document(s) complémentaire(s))
- **Protocole standard** : See model manual
- **Paramètres série / réseau** : Check device configuration | See model manual | Check register table | Word Order: Check model manual
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Jema/README_DOC.md`](../../production/Jema/README_DOC.md)

---

## 1. Spécifications Modbus / SunSpec → Fichiers de définition générés

| ID Source | Document source officiel | Rôle | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|:---:|---:|:---:|---|
| `SRC-JEM-001` | [(Pour des onduleurs IFX1050 et IFX 700) JAE7151-IFX1050-JAE7153-IFX700 communications protocol EN RevG.pdf](./%28Pour%20des%20onduleurs%20IFX1050%20et%20IFX%20700%29%20JAE7151-IFX1050-JAE7153-IFX700%20communications%20protocol%20EN%20RevG.pdf) | `primary_spec` | `PDF` | 659.3 KiB | `4baeb85928f5fbc6...` | [`INV_Jema_Generic_revG_Generic.csv`](../../production/Jema/Generic_revG/WebdynSunPM/INV_Jema_Generic_revG_Generic.csv) ([`.ini`](../../production/Jema/Generic_revG/WebdynSun/INV_Jema_Generic_revG_Generic.ini)) |
| `SRC-JEM-002` | [(Pour des onduleurs IFX3 1050) JAE7151-IFX1050 table de communication FR RevD.pdf](./%28Pour%20des%20onduleurs%20IFX3%201050%29%20JAE7151-IFX1050%20table%20de%20communication%20FR%20RevD.pdf) | `primary_spec` | `PDF` | 268.2 KiB | `31dc5651946ed4cd...` | [`INV_Jema_IFX3_1050_Generic.csv`](../../production/Jema/IFX3_1050/WebdynSunPM/INV_Jema_IFX3_1050_Generic.csv) ([`.ini`](../../production/Jema/IFX3_1050/WebdynSun/INV_Jema_IFX3_1050_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Jema_Generic_revG_Generic.csv`](../../production/Jema/Generic_revG/WebdynSunPM/INV_Jema_Generic_revG_Generic.csv) | [(Pour des onduleurs IFX1050 et IFX 700) JAE7151-IFX1050-JAE7153-IFX700 communications protocol EN RevG.pdf](./%28Pour%20des%20onduleurs%20IFX1050%20et%20IFX%20700%29%20JAE7151-IFX1050-JAE7153-IFX700%20communications%20protocol%20EN%20RevG.pdf) |
| [`INV_Jema_IFX3_1050_Generic.csv`](../../production/Jema/IFX3_1050/WebdynSunPM/INV_Jema_IFX3_1050_Generic.csv) | [(Pour des onduleurs IFX3 1050) JAE7151-IFX1050 table de communication FR RevD.pdf](./%28Pour%20des%20onduleurs%20IFX3%201050%29%20JAE7151-IFX1050%20table%20de%20communication%20FR%20RevD.pdf) |
