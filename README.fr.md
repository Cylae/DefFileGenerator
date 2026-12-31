# DefFileGenerator — WebdynSunPM & WebdynSun Classic

[English](README.md) · [Documentation bilingue](docs/index.md) · [Catalogue production (1 000 / 176)](production/README.md) · [Audit du catalogue](docs/catalog-audit.md)

<p align="center">
  <img src="https://img.shields.io/badge/Catalogue-1%20000%20Couples%20%7C%20176%20Fabricants-0F766E?style=for-the-badge" alt="1 000 Couples / 176 Fabricants" />
  <img src="https://img.shields.io/badge/Sources-633%20Docs%20Vérifiés%20(135%20Fabricants)-1D4ED8?style=for-the-badge" alt="633 Sources Vérifiées" />
  <img src="https://img.shields.io/badge/Python-3.11%2B-3776AB?style=for-the-badge&logo=python&logoColor=white" alt="Python 3.11+" />
  <img src="https://img.shields.io/badge/Version-0.5.0-blue?style=for-the-badge" alt="Version 0.5.0" />
  <img src="https://img.shields.io/badge/Licence-MIT-green?style=for-the-badge" alt="Licence MIT" />
</p>

> **Convertisseur universel de tables Modbus et catalogue certifié Webdyn.**  
> Extrait les tables de registres depuis la documentation constructeur officielle (**PDF, Excel XLSX/XLSM, CSV, XML, JSON, Markdown**) et génère des définitions **WebdynSunPM (`.csv`)** et **WebdynSun Classic (`.ini`)** validées selon les 5 Piliers, avec découpage 64 bits déterministe et traçabilité complète des sources.

---

## 📊 Vue d'ensemble du catalogue vérifié

| Indicateur | Valeur vérifiée | Où consulter |
|---|---|---|
| **Définitions de production certifiées** | **1 000** couples CSV/INI (**2 000** fichiers · **223 307** lignes de données CSV) | [`production/README.md`](production/README.md) · [`production/CATALOG.json`](production/CATALOG.json) |
| **Équipementiers couverts** | **176** fabricants | [`production/`](production/) |
| **Sources constructeurs archivées** | **633** documents vérifiés SHA-256 sur **135** fabricants | [`sources/README.md`](sources/README.md) · [`sources/MANIFEST.json`](sources/MANIFEST.json) |
| **Guides de traçabilité par fabricant** | **311** fichiers `README_DOC.md` (`135` dans `sources/` + `176` dans `production/`) | [`production/SOURCES.md`](production/SOURCES.md) |
| **Catalogue complémentaire (`catalog/`)** | **24** couples vérifiés (`Gill` + `IMT`) → **1 024** CSV / **1 017** INI / **130** variantes split-64 | [`catalog/README.md`](catalog/README.md) · [`scripts/rebuild_definitions.py`](scripts/rebuild_definitions.py) |
| **Illustrations de câblage terrain** | **21** planches CAD HD (`docs/images/`) + **1 024** PNG uniques par référence (`1 000` `production/` + `24` `catalog/`) | [`docs/wiring-guide.md`](docs/wiring-guide.md) · [`docs/wiring-guide.en.md`](docs/wiring-guide.en.md) |

---

## 🧭 Accès rapide par besoin

| Besoin | Ressource | Détails |
|---|---|---|
| **Trouver une définition prête à l'emploi** | [`production/README.md`](production/README.md) ou `deffilegen catalog search` | Recherche par fabricant, gamme ou préfixe (`INV`, `MET`, `BAT`, `SEN`, `COM`, `OTH`) |
| **Savoir quelle source a généré un fichier** | `sources/<Fabricant>/README_DOC.md` · `production/<Fabricant>/README_DOC.md` | Index bidirectionnel Source ↔ CSV/INI avec empreinte SHA-256 |
| **Câbler un onduleur, compteur, borne ou capteur** | [`docs/wiring-guide.md`](docs/wiring-guide.md) | RS-485 2/4 fils, Modbus TCP `:502`, terminaison, PNG unique par modèle (`refresh-wiring`) |
| **Convertir un nouveau manuel constructeur** | [Démarrage rapide en 3 étapes](#-démarrage-rapide-en-3-étapes) | Web Studio (`deffilegen web`), CLI (`deffilegen run`), ou GUI (`deffilegen gui`) |
| **Modifier le classement par gamme** | [Règles de classement](docs/fr/development.md#classement-par-gamme) | Vérifier les alias, l’ordre des règles et le dossier obtenu avant consolidation |
| **Manuels techniques, sécurité & codes d'erreur** | [`docs/index.md`](docs/index.md) · [`docs/error-codes.md`](docs/error-codes.md) · [`docs/fr/security.md`](docs/fr/security.md) | Documentation complète FR / EN |

---

## 🏭 Familles d'équipements couvertes (`1 000` définitions)

| Préfixe | Nombre | Familles & fabricants phares |
|---|:---:|---|
| **`INV`** (Onduleurs & Hybrides) | **437** | **SMA**, **Fronius**, **Huawei**, **Sungrow**, **ABB**, **Delta**, **SolarEdge**, **GoodWe**, **Solis**, **Growatt**, **Kaco**, **FoxESS**, **SolaX**, **Chint CPS**, **Ingeteam**, **Deye**, **Victron**, **SAJ**, **Kostal**, **SunSpec** |
| **`MET`** (Compteurs & Analyseurs) | **208** | **Socomec** (`DIRIS A20/A30/A40`, `Digiware`), **Schneider**, **Carlo Gavazzi**, **Janitza**, **ABB**, **Legrand**, **Eastron** (`SDM630MCT`), **Bender** (`iso685`), **IME** (`Nemo 96HD`), **Hager**, **Kamstrup** (`MULTICAL 403/603/803`), **DENT**, **ORNO**, **Phoenix Contact**, **Shelly**, **Circutor**, **Siemens**, **Finder**, **go-e**, **Accuenergy**, **ChauvinArnoux**, **Measurlogic**, **Rayleigh Instruments**, **Veris**, **WattNode** |
| **`OTH`** (Bornes IRVE, PAC, Variateurs & E/S) | **163** | Bornes de recharge (**KEBA P30**, **go-eCharger**, **Ingeteam Rapid Fusion**, **ABB Terra AC**), Pompes à chaleur & ventilation (**Stiebel Eltron**, **NIBE**, **Systemair**), Variateurs (**ABB ACS580**, **Danfoss VLT**, **Mitsubishi FR-E800**), Régulateurs (**Morningstar**), Relais & E/S (**Advantech ADAM**, **Moxa ioLogik**, **Wago 750-362**, **Waveshare**) |
| **`SEN`** (Capteurs & Météo) | **102** | Pyranomètres, stations météo & capteurs : **Kipp & Zonen** (`SMP10`, `RT1`, `DustIQ`), **Lufft** (`WS501_UMB`), **Vaisala** (`WXT530`), **Lambrecht** (`uSonic`), **E+E Elektronik** (`EE071`–`EE872`), **Apogee Instruments**, **Campbell Scientific**, **Comet**, **Elsner**, **Advantech** (`ADAM-6217`), **Hukseflux**, **DeltaOHM**, **Webdyn** |
| **`COM`** (Passerelles & Contrôleurs) | **51** | Routeurs & passerelles : **Teltonika** (`RUT200`–`RUTX50`, `TRB140`–`TRB245`), **Victron GX**, **Sinapsi**, **Tbox**, **Siel** |
| **`BAT`** (Stockage BESS) | **39** | Systèmes BESS C&I et utilitaires : **AlphaESS** (`SMILE T30`), **Dyness** (`DH100F`/`DH200F`/`DH200Y`), **Sigenergy** (`SigenStor`), **Mars Renewable**, **X7**, **Pixii** (`PowerShaper`), **Huawei LUNA**, **SunSpec Storage** |

---

## ⚡ Démarrage rapide en 3 étapes

```sh
# 1. Installer les dépendances (Python 3.11+ et uv)
uv sync --locked --extra web --extra dev --extra build

# 2. Convertir une table de registres et exécuter la validation stricte
uv run --no-sync deffilegen run tests/fixtures/chint_dtsu666_sample.json --manufacturer CHINT --model DTSU666 --category Meter -o meter.csv --diagnostics events.json
uv run --no-sync deffilegen validate meter.csv

# 3. Lancer Web Studio (http://127.0.0.1:8000) ou l'interface bureau Windows
uv run --no-sync deffilegen web --host 127.0.0.1 --port 8000
# Interface bureau : uv run --no-sync deffilegen gui
```

<details>
<summary><b>📦 Autres méthodes d'installation & reconstruction complète du pack</b></summary>

- **Exécutable Windows autonome** : Télécharger `DefFileGenerator-vX.X.X-windows-x64.zip` depuis [GitHub Releases](https://github.com/Cylae/DefFileGenerator/releases), extraire l'archive et lancer `DefFileGenerator-GUI.exe` (ou `deffilegen.exe` en ligne de commande).
- **Lanceur Windows rapide** : `scripts/launch_gui.bat` ou `python scripts/run_web.py --open`.
- **Reconstruction déterministe du pack complet** (`1 024 CSV | 1 017 INI | 130 split64` dans `generated_definitions/webdyn-definitions.zip`) :
  ```sh
  python scripts/rebuild_definitions.py
  ```

</details>

---

## 📚 Provenance & Documentation par Équipementier (`README_DOC.md`)

Chaque manuel constructeur archivé sous [`sources/`](sources/README.md) est scellé par empreinte SHA-256 dans [`sources/MANIFEST.json`](sources/MANIFEST.json) avec son rôle (`primary_spec`, `sunspec_pics`, `datasheet_reference`, `telemetry`).

Chaque dossier fabricant dispose de son propre **`README_DOC.md`** :
- `sources/<Fabricant>/README_DOC.md` : relie chaque documentation officielle archivée aux définitions WebdynSunPM `.csv` et `.ini` générées (avec index inverse).
- `production/<Fabricant>/README_DOC.md` : recense chaque gamme, catégorie, nombre exact de registres, `.csv`, `.ini` et lien SHA-256 vers la source officielle.

---

## 🔧 Choisir et vérifier la sortie

- **WebdynSunPM (`.csv`)** : 11 champs séparés par `;`, UTF-8 sans BOM, fins de ligne CRLF (`\r\n`). Ne jamais réenregistrer dans Excel.
- **WebdynSun Classic (`.ini`)** : tables `[Modbus_RequestsTables]` & `[Modbus_VariablesTables]`, régénération déterministe vérifiée octet par octet (`deffilegen catalog regenerate-ini --check`). Les registres 64 bits peuvent être exportés en paires 32 bits sans perte via `python -m DefFileGenerator.webdynsun_ini meter.csv meter-paired.ini`.
- **Contrôles qualité** : exécutez `python .agent/skills/verification-and-e2e/scripts/verify_all.py --full`, `deffilegen catalog verify --json`, `python scripts/dev_actions.py docs-audit` et `python scripts/dev_actions.py governance-audit`.

---

## 📂 Organisation du dépôt & Licence

- `DefFileGenerator/` — moteur principal, 28 moteurs fabricants, SunSpec, découverte, CLI, GUI & laboratoire virtuel (`virtual_lab`)
- `web/` — serveur FastAPI Web Studio et interface statique (`web/static/`)
- `production/` — **1 000** couples CSV/INI certifiés sur **176** fabricants + `README_DOC.md`
- `sources/` — **633** documentations constructeurs archivées SHA-256 sur **135** fabricants + `README_DOC.md`
- `catalog/` — **24** couples complémentaires (`Gill` + `IMT`)
- `scripts/` & `tests/` — outillage CI/catalogue/câblage et plus de **5 330** tests automatisés
- `docs/` — guides bilingues EN/FR et **21** planches CAD HD (`docs/images/`)

Distribué sous licence **MIT**. Consultez [`docs/index.md`](docs/index.md), [`CONTRIBUTING.fr.md`](CONTRIBUTING.fr.md) pour proposer une modification, [`SECURITY.md`](SECURITY.md) pour un signalement privé, et [`CHANGELOG.md`](CHANGELOG.md).
