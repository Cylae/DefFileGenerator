# Siel — Documentation Sources & Traçabilité (`README_DOC.md`)

Ce fichier recense toutes les documentations officielles archivées sous [`sources/Siel/`](./) et indique exactement quels fichiers de définition WebdynSunPM / WebdynSun ont été générés à partir de chaque source.

- **Équipementier** : `Siel`
- **Sources officielles archivées** : `1`
- **Protocole standard** : Modbus RTU / TCP
- **Paramètres série / réseau** : 9600 bps | 8 data bits, None parity, 1 stop bit | 0-based / 1-based | Word Order: Big-Endian
- **Index global des sources** : [`sources/README.md`](../README.md) · [`sources/MANIFEST.json`](../MANIFEST.json)
- **Catalogue de production** : [`production/Siel/README_DOC.md`](../../production/Siel/README_DOC.md)

---

## 1. Sources archivées → Fichiers de définition créés

| ID Source | Document source officiel | Format | Taille | SHA-256 | Définitions générées (WebdynSunPM `.csv` & WebdynSun `.ini`) |
|---|---|:---:|---:|:---:|---|
| `SRC-SIE-001` | [IV346E REV10 D Instruction Manual SOLEIL DSPX.pdf](./IV346E%20REV10%20D%20Instruction%20Manual%20SOLEIL%20DSPX.pdf) | `PDF` | 4216.9 KiB | `18e5c02770225bb5...` | [`INV_Siel_DSP-DSPX_Generic.csv`](../../production/Siel/DSP-DSPX/WebdynSunPM/INV_Siel_DSP-DSPX_Generic.csv) ([`.ini`](../../production/Siel/DSP-DSPX/WebdynSun/INV_Siel_DSP-DSPX_Generic.ini))<br>[`INV_Siel_DSPX_Generic.csv`](../../production/Siel/DSPX/WebdynSunPM/INV_Siel_DSPX_Generic.csv) ([`.ini`](../../production/Siel/DSPX/WebdynSun/INV_Siel_DSPX_Generic.ini)) |

## 2. Index inverse : Fichier de définition → Source officielle

| Fichier de définition | Source officielle utilisée |
|---|---|
| [`INV_Siel_DSP-DSPX_Generic.csv`](../../production/Siel/DSP-DSPX/WebdynSunPM/INV_Siel_DSP-DSPX_Generic.csv) | [IV346E REV10 D Instruction Manual SOLEIL DSPX.pdf](./IV346E%20REV10%20D%20Instruction%20Manual%20SOLEIL%20DSPX.pdf) |
| [`INV_Siel_DSPX_Generic.csv`](../../production/Siel/DSPX/WebdynSunPM/INV_Siel_DSPX_Generic.csv) | [IV346E REV10 D Instruction Manual SOLEIL DSPX.pdf](./IV346E%20REV10%20D%20Instruction%20Manual%20SOLEIL%20DSPX.pdf) |
