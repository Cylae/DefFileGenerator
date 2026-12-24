# WebdynSunPM — Guide Complet de Câblage Terrain, Architecture & Déploiement

> **Manuel d'ingénierie de référence** pour le raccordement matériel (RS-485, Ethernet Modbus TCP, I/O), l'intégration des capteurs météo / compteurs / onduleurs / BESS et le déploiement des fichiers de définition certifiés **DefFileGenerator** sur passerelle **WebdynSunPM** (`.csv`) et **WebdynSun Classic** (`.ini`).

---

## 1. Vue d'Ensemble de la Passerelle WebdynSunPM

![Architecture PV & BESS WebdynSunPM](images/webdynsunpm_pv_plant_architecture.png)

### Spécifications Matérielles Officielles
| Paramètre | Spécification WebdynSunPM | Remarque Terrain |
|---|---|---|
| **Format mécanique** | Boîtier rail **DIN 35 mm** (`157 × 108 × 59 mm`, ~`340 g`, `IP20`) | Montage en coffret TGBT ou armoire AC/DC |
| **Alimentation** | **`+12 à +24 VDC`** via bornier débrochable | Prévoir alimentation DIN stabilisée dédiée |
| **Ports Série (RS-485/422)** | **3 ports** : `Serial 1`, `Serial 2`, `Serial 3` | Borniers 5 broches `Tx- \| Tx+ \| Rx- \| Rx+ \| Ω` |
| **Ports Ethernet** | **2 ports RJ45** (`LAN1`, `LAN2`, `10/100 Base-T`) | Sous-réseaux distincts Modbus TCP Port `502` & WAN |
| **Modem Cellulaire** | **4G LTE** (connecteur antenne **SMA-F**, slot **Mini-SIM 2FF**) | Télé-relève SCADA / Web supervision |
| **Entrées / Sorties (I/O)** | `4× AI` (`0–10 V` / `4–20 mA`), `3× DI` (contact sec / `S0`), `1× DO` (`24 V / 1 A`) | Capteurs analogiques, compteurs d'impulsions, relais |
| **Stockage local** | Slot **Micro-SD** (jusqu'à `32 Go`) + port **USB** | Rétention *Store & Forward* en cas de perte 4G |

---

## 2. Bornier Série RS-485 (`Serial 1 / 2 / 3`) & Règles de Câblage

![Bornier WebdynSunPM RS-485 2 fils](images/wiring_webdynsunpm_rs485_pinout.png)

### 2.1 Brochage Exact du Bornier 5 Points
Chaque connecteur série débrochable de la WebdynSunPM présente, de gauche à droite, les 5 bornes suivantes :

| Borne | Mode **2 fils Half-Duplex** (Modbus RTU standard) | Mode **4 fils Full-Duplex** (RS-422 / RS-485) |
|---|---|---|
| **`Tx-`** | Ponté vers `Rx-` → **Ligne `Data −` (`A− / D−`)** | Émission différentielle `TX (−)` |
| **`Tx+`** | Ponté vers `Rx+` → **Ligne `Data +` (`B+ / D+`)** | Émission différentielle `TX (+)` |
| **`Rx-`** | Ponté vers `Tx-` → **Ligne `Data −` (`A− / D−`)** | Réception différentielle `RX (−)` |
| **`Rx+`** | Ponté vers `Tx+` → **Ligne `Data +` (`B+ / D+`)** | Réception différentielle `RX (+)` |
| **`Ω`** | Résistance interne **`120 Ω`** *(à ponter sur `Tx+/Rx+` uniquement en fin de ligne)* | Résistance interne **`120 Ω`** *(extrémité de bus)* |

### 2.2 Règles Impératives de Terrain
1. **Pontages Half-Duplex obligatoires** : en Modbus RTU 2 fils, vous devez impérativement réaliser deux ponts physiques courts sur le bornier WebdynSunPM : **`Tx+ ↔ Rx+`** et **`Tx- ↔ Rx-`**. Sans ces ponts, aucune trame Modbus n'est reçue ou émise.
2. **Topologie en chaînage (*Daisy-Chain*) stricte** : raccordez les équipements en série d'un équipement au suivant. **Les raccordements en étoile (*Star*) sont strictement proscrits** (réflexions de signal et erreurs CRC).
3. **Résistance de fin de ligne (`120 Ω`)** : activez la résistance `120 Ω` uniquement aux **deux extrémités physiques** du bus (sur la WebdynSunPM via la borne `Ω` si elle est en bout de chaîne, et sur le dernier esclave du bus). Laissez `Ω` ouvert si la passerelle est en milieu de bus.
4. **Câble & Blindage unilatéral** : utilisez un câble à paire torsadée blindée (`≥ 0,34 mm²`, impédance `120 Ω`). Raccordez la tresse de blindage à la **terre châssis d'un seul côté uniquement** (côté concentrateur WebdynSunPM) ; ne la reliez jamais au `0 V` ni aux deux extrémités.
5. **Polarisation (*Fail-Safe Bias*)** : sur de longs bus sensibles au bruit, des résistances de polarisation `650–850 Ω` sont recommandées si la ligne au repos flotte.

### 2.3 Correspondance de Polarité selon Constructeur
Les conventions de nommage `A / B` variant d'un constructeur à l'autre, respectez toujours la polarité électrique réelle **Data `(+)`** vs **Data `(−)`** :

| Constructeur / Équipement | Borne **Data `(+)`** (`→ Tx+/Rx+`) | Borne **Data `(−)`** (`→ Tx-/Rx-`) | Référence Commune / GND | Paramètres Série Défaut |
|---|---|---|---|---|
| **Kipp & Zonen (`SMP10`, `RT1`, `DustIQ`)** | **`B / B' / +`** *(fil Jaune Pin 4)* | **`A / A' / −`** *(fil Gris Pin 5)* | `Pin 2 Bleu` / `Pin 8 Noir` | `19200 baud, 8E1, ID 1` |
| **Chint (`DTSU666`)** | **`A+`** *(Connecteur 2)* | **`B−`** *(Connecteur 1)* | Blindage (`Connecteur 3`) | `9600 baud, 8N1, ID 1` |
| **Onduleurs RS-485 standard** | `D+ / RS485+` | `D− / RS485−` | `GND / Shield` | Généralement `9600 baud, 8N1` |

---

## 3. Architecture Multi-Bus & Séparation des Ports Série

![Architecture Dual RS-485 et Modbus TCP sur WebdynSunPM](images/wiring_webdynsunpm_daisy_chain_bus.png)

> [!IMPORTANT]
> **Règle d'or UART** : Un port série RS-485 (`Serial 1`, `Serial 2`, `Serial 3`) partage une configuration **baudrate + parité + stop bits** unique. Ne mélangez jamais des capteurs `19200 baud, 8E1` (Kipp & Zonen) avec un compteur `9600 baud, 8N1` (Chint DTSU666) sur le même port — sauf après reprogrammation uniforme des esclaves, séparez-les sur **`Serial 1`** et **`Serial 2`**.

### Exemple d'Attribution Standard Centrale PV + Stockage
- **`Serial 1` (`19200 baud, 8E1`) — Bus Capteurs Environnementaux** :
  - `SMP10 (ID 1)` → `RT1 (ID 2)` → `DustIQ (ID 3)` *(ID uniques assignés au préalable via **SmartExplorer** / **DustExplorer** avec un adaptateur USB-RS485 isolé)*.
  - Fichiers : `SEN_KippZonen_SMP10_Generic.csv`, `SEN_KippZonen_RT1_Generic.csv`, `SEN_KippZonen_DustIQ_Generic.csv`.
- **`Serial 2` (`9600 baud, 8N1`) — Bus Compteurs & Onduleurs RS-485** :
  - **Chint DTSU666 (`ID 1`)** : bornes RS-485 **`2 (A+)`** et **`1 (B-)`** (`3×220/380 V`, mode `3P4W`/`3P3W`, `CT_RATIO` et `VT_RATIO`, code d'accès réglage `701`).
  - Fichier : `MET_Chint_DTSU666_Generic.csv` (48 registres).
- **`LAN1 / LAN2` (`Modbus TCP Port 502`) — Équipements Haute Densité** :
  - **SMA Sunny Tripower X (`STP 50-80 / 60-80 / 125-70`)** : `INV_SMA_Sunny_Tripower_X_Generic.csv` (`1 430` registres, `FC 03/04`).
  - **FoxESS `P3 Pro` / `H3 Pro`** : fichier unifié tout-en-un [`INV_FoxESS_P3_H3_Pro_Generic.csv`](../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) (`1 280` reg. : onduleur 24 MPPT + Meter1/2 + CT1/2 + BMS1/2 + compteurs kWh).
  - **FoxESS `P3` / `H3 Smart` / `EVO` / `KH`** : fichier unifié [`INV_FoxESS_P3_H3_Smart_Common_Generic.csv`](../production/FoxESS/P3_H3_Smart_Common/WebdynSunPM/INV_FoxESS_P3_H3_Smart_Common_Generic.csv).
  - **Stockage C&I BESS** : `BAT_X7_X7_BESS_Generic.csv` (`794` reg., Port 502 `ID 1`, FC 02/03/04) et `BAT_Dyness_DH_Series_Generic.csv` (`1 019` reg.).

---

## 4. Câblage Détaillé des Capteurs Kipp & Zonen

### 4.1 Pyranomètre Smart `SMP10` (`SMP10-X30-1260`)
![Câblage WebdynSunPM Kipp & Zonen SMP10](images/webdynsunpm_kippzonen_smp10_wiring.png)

### 4.2 Cellule de Référence `RT1` + Sonde NTC `10 kΩ` Module PV
![Câblage WebdynSunPM Kipp & Zonen RT1 et NTC](images/wiring_webdynsunpm_kippzonen_rt1.png)

Pour les conventions RS-485 et tables de registres Kipp & Zonen (`SMP10`, `RT1`, `DustIQ`), consulter les définitions certifiées dans [`production/KippZonen/`](../production/KippZonen/) et le dictionnaire [`docs/tags-reference.md`](tags-reference.md).

> [!TIP]
> **Atlas complet multi-fabricants (21 planches CAD HD dans [`docs/images/`](images/))** : Pour les brochages exacts de **164 fabricants** (Chint, Huawei, ABB, Carlo Gavazzi, Janitza, Socomec, Legrand, Eastron, Shelly, Smappee, KEBA, Sigenergy, Polier, Lettel, SolaX, FoxESS, Jema, Kostal, Fronius, Siel, Deye, Delta, SMA, Sungrow, SolarEdge, Growatt, KACO, CyberPower, Dyness, X7, MarsRenewable, Finder, Vaisala, Circutor, Kipp & Zonen DustIQ, Hukseflux, Lufft, Blet, Kamstrup, Hager, Stiebel Eltron, NIBE, Systemair, Danfoss, Mitsubishi, Waveshare, go-e...), consultez l'inventaire [`production/README.md`](../production/README.md) et la matrice maîtresse [`wiring_webdynsunpm_commissioning_master_matrix.png`](images/wiring_webdynsunpm_commissioning_master_matrix.png).

### Deux couches d'illustrations de câblage

1. **21 planches CAD HD génériques** (`docs/images/`) : brochage de référence par famille (RS-485 2 fils, 4 fils, Ethernet/Modbus TCP, terminaison 120 Ω, mise en service WebdynSunPM).
2. **888 illustrations uniques par matériel / référence** (1 PNG unique par équipement : **864** `production/` + **24** `catalog/` sur **164+ fabricants**, identifié par un préfixe `SHA-1` de 10 caractères du chemin relatif ; le digest du contenu CSV+INI est stocké dans les métadonnées PNG `WebdynProfile`) : générées localement via `python scripts/dev_actions.py refresh-wiring` (dans `docs/images/ranges/`, ignoré par Git) ou rendues à la demande dans **Web Studio** (`web/wiring_bundle.py`).

Web Studio et `refresh-wiring` utilisent le [même moteur de rendu](../DefFileGenerator/wiring_illustrations.py). Pour Gill et IMT, l’index du catalogue identifie le fichier INI associé, même quand plusieurs modèles le partagent. Web Studio sépare les schémas de chaque bibliothèque et actualise le PNG si le CSV change ou si son INI apparaît ou disparaît. Le paquet Python contient le moteur de rendu. Les catalogues et les planches HD sont fournis séparément.

### Aide-mémoire de mise en service (gammes récentes & vérifiées)

| Équipement / Gamme | Bus | Paramètres par défaut / Notes de câblage |
| --- | --- | --- |
| **Lovato DMG Series** | RS-485 | Modbus RTU (`9600`/`19200` bauds, `8N1`/`8E1` selon module EXP) — câblage A+/B- et référence GND |
| **Lambrecht uSonic Modbus** | RS-485 | Capteur météo ultrasonique — Modbus RTU (`19200` bauds, `8E1`, adresse usine `1`) |
| **Moxa ioLogik E1242** | Ethernet / TCP | Modbus TCP port `502` — raccordement RJ45 sur switch/LAN passerelle, IP statique recommandée |
| **Teltonika RUTX11** | Ethernet / TCP | Modbus TCP port `502` — activer *Modbus TCP Server* dans l'interface RutOS |
| **Shelly Pro 3EM / Pro EM-50** | Ethernet / TCP | Modbus TCP port `502` — activer Modbus dans les paramètres réseau/RPC |
| **Eastron SDM120 / SDM230 / SDM72D-M / SDM630** | RS-485 | Modbus RTU (`9600` bauds, `8N1`, adresse `1`) — bornes `A+` / `B-` |

---

## 5. Workflow Logiciel & Déploiement des Définitions Certifiées

![Pipeline DefFileGenerator vers WebdynSunPM](images/webdynsunpm_deffilegenerator_pipeline.png)

1. **Génération & Validation** : chaque définition dans [`production/`](../production/) obéit aux **5 Piliers Apollo** (`11 colonnes`, `UTF-8 sans BOM + CRLF`, `Index séquentiel 1..N`, `FC {1..4} & bornes 0..65535`, `tags SunPM uniques`).
2. **Double Cible (`WebdynSunPM/` vs `WebdynSun/`)** :
   - Importer `<PREFIX>_<Fabricant>_<Gamme>_Generic.csv` depuis `WebdynSunPM/` sur les passerelles **WebdynSunPM**.
   - Importer le compagnon `.ini` depuis `WebdynSun/` sur les passerelles **WebdynSun Classic** (requêtes regroupées `≤ 32 registres`, écritures FC 5/6/16).
3. **Vérification pré-déploiement** :
   ```powershell
   .\.venv\Scripts\python.exe scripts/validate_production.py
   ```

---

## 6. Checklist de Diagnostic & Dépannage Terrain

| Symptôme | Cause probable | Action corrective |
|---|---|---|
| **Zéro trame RX (`Timeout` Modbus sur tous les esclaves)** | Ponts `Tx+↔Rx+` et `Tx-↔Rx-` manquants sur le bornier WebdynSunPM, ou polarité `A/B` inversée | Vérifier la présence des 2 ponts sur `Serial x` et inverser le cas échéant `Data+` / `Data−` |
| **Erreurs CRC intermittentes ou valeurs erratiques** | Topologie en étoile, terminaison `120 Ω` absente ou présente > 2 fois, blindage relié des 2 côtés | Revenir en chaînage linéaire, vérifier `120 Ω` uniquement aux 2 bouts, déconnecter la terre blindage côté capteurs |
| **Un seul capteur répond, le deuxième entre en collision** | Deux capteurs Kipp & Zonen laissés à l'adresse usine `Slave ID = 1` | Connecter un capteur à la fois via **SmartExplorer** et assigner `ID 2`, `ID 3`, etc. |
| **Compteur Chint DTSU666 muet sur le bus capteur** | Port série configuré en `19200 8E1` alors que le DTSU666 est par défaut en `9600 8N1` | Déplacer le compteur sur `Serial 2 (9600 8N1)` ou harmoniser sa config via le menu façade (code `701`) |
| **Température module `RT1` à `-999` ou absente** | Câble NTC 2 broches (`5 m`) débranché ou non collé sur le dos du module PV | Vérifier le connecteur 2 broches sous le boîtier RT1 et contrôler `PanelTemp` (registre `9`, `I16`, `×0.1 degC`) |
