# 🔌 Atlas Complet des Schémas de Câblage WebdynSunPM (`docs/WIRING_DIAGRAMS_CATALOG.md`)

> **Référence technique multi-fabricants certifiée** — Chaque brochage, code couleur de câble, paramètre UART (`baudrate / framing / ID`), résistance de terminaison (`120 Ω`) et port Modbus TCP (`:502`) figurant dans cet atlas provient **directement** des manuels officiels constructeurs archivés dans [`production/*/sources/`](../production/) et du guide matériel WebdynSunPM ([`docs/WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md`](WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md)).

---

## 🧩 Une illustration par gamme

Le générateur [`scripts/generate_wiring_illustrations.py`](../scripts/generate_wiring_illustrations.py) produit une vue de câblage cataloguée pour chaque définition de `production/` (**1 244** définitions, distinguant **Modbus TCP `:502`**, **Modbus RTU RS-485** et **Capteurs RS-485 + Alim DC**). Les fichiers sont indexés dans [`images/ranges/README.md`](images/ranges/README.md). Ces vues sont des aides de repérage et ne remplacent jamais le brochage constructeur.

## 🧭 Sommaire Rapide des 21 Planches Illustrées (HD 2800×1640)

| # | Planche Illustrée | Famille / Fabricants Couverts | Fichier Image |
|---:|---|---|---|
| **1** | **Architecture Centrale PV WebdynSunPM** | Ports `Serial 1..3`, `LAN1/LAN2`, `DI/AI`, Chaînage & Cloud | [`webdynsunpm_pv_plant_architecture.png`](images/webdynsunpm_pv_plant_architecture.png) |
| **2** | **Bornier RS-485 & Ponts Half-Duplex WebdynSunPM** | Ponts `Tx+↔Rx+` / `Tx−↔Rx−`, Switch `Ω` (`120 Ω`), Polarités | [`wiring_webdynsunpm_rs485_pinout.png`](images/wiring_webdynsunpm_rs485_pinout.png) |
| **3** | **Pyranomètre Kipp & Zonen `SMP10-X30-1260`** | Câble 8 broches (Jaune/Gris/Blanc/Marron), `19200 8E1`, FC `04` | [`webdynsunpm_kippzonen_smp10_wiring.png`](images/webdynsunpm_kippzonen_smp10_wiring.png) |
| **4** | **Cellule de Référence `RT1` & Sonde NTC `10 kΩ`** | M12 8 broches + connecteur NTC 2 broches module PV | [`wiring_webdynsunpm_kippzonen_rt1.png`](images/wiring_webdynsunpm_kippzonen_rt1.png) |
| **5** | **Topologie Multi-Bus Daisy-Chain & Règles EIA-485** | Séparation des débits (`Serial 1/2/3`), interdiction étoile | [`wiring_webdynsunpm_daisy_chain_bus.png`](images/wiring_webdynsunpm_daisy_chain_bus.png) |
| **—** | **Pipeline Logiciel `DefFileGenerator`** | Sources PDF/XLSX → Engine → Tags SunPM → CSV / INI → Webdyn | [`webdynsunpm_deffilegenerator_pipeline.png`](images/webdynsunpm_deffilegenerator_pipeline.png) |
| **6** | **Compteurs Smart Meters I** | **Chint DTSU666**, **Huawei DTSU666-H**, **ABB B21/B23/B24**, **ABB M4M 20** | [`wiring_meters_chint_huawei_abb.png`](images/wiring_meters_chint_huawei_abb.png) |
| **7** | **Sous-Compteurs Industriels Europe II** | **Circutor CVM-E3-MINI**, **Panasonic AKW8115**, **Inepro PRO380**, **Schneider iEM2050** | [`wiring_meters_industrial_europe.png`](images/wiring_meters_industrial_europe.png) |
| **8** | **Analyseurs de Réseau & Disjoncteurs** | **Carlo Gavazzi EM530/540/210/271**, **Janitza UMG604-PRO**, **Socomec DIRIS B-30/Countis**, **Acrel DTSD1352**, **Chint NM8N**, **Enerfox FXM-210** | [`wiring_meters_analyzers_gavazzi_janitza_socomec_acrel.png`](images/wiring_meters_analyzers_gavazzi_janitza_socomec_acrel.png) |
| **9** | **Capteurs Météo & Pyranomètres Multi-Marques** | **Hukseflux SR30 / SR20-D2**, **Blet ANEH5-US4MBP**, **Lufft WS10**, **Ingenieurbüro Si-RS485**, **DeltaOhm HD52.3D** | [`wiring_sensors_hukseflux_blet_lufft_deltaohm.png`](images/wiring_sensors_hukseflux_blet_lufft_deltaohm.png) |
| **10** | **Brochage Précis Onduleurs & Batteries HV** | **SolaX X3-FORTH/MEGA** (16 pins IN/OUT/DRM), **FoxESS V/VL & MQ2200**, **Jema IFX3**, **Kostal PIKO CI (`8N2`)** | [`wiring_inverters_solax_foxess_jema_kostal.png`](images/wiring_inverters_solax_foxess_jema_kostal.png) |
| **11** | **Onduleurs String & Centraux (Profils RS-485)** | **Huawei SUN2000**, **Schneider Conext CL125**, **ABB TRIO/ULTRA**, **SofarSolar**, **Solis (`>300ms`)**, **Kehua**, **Kstar**, **Hyxi (`115200`)**, **GoodWe**, **Solplanet ASW** | [`wiring_inverters_huawei_abb_schneider_sofar_solis.png`](images/wiring_inverters_huawei_abb_schneider_sofar_solis.png) |
| **12** | **Passerelles Ethernet TCP (`:502`) & Stockage BESS** | **Sungrow Logger1000/3000**, **Solplanet Ai-Logger**, **SMA STP-X/Core1/WebBox**, **Huawei SmartLogger**, **ABB Terra AC**, **X7**, **Dyness DH**, **MarsEnergy LC**, **FoxESS P3/H3 Pro** | [`wiring_tcp_gateways_bess_lan.png`](images/wiring_tcp_gateways_bess_lan.png) |
| **13** | **Sous-Compteurs EU, Protection & Coffrets DC** | **Eastron SDM630MCT / V2**, **Legrand Trimod CS141M & EMDX³**, **Socomec DIRIS A-40 & Digiware M-50/M-70**, **Lettel MAP4/MCX**, **Polier MTR5LMOD**, **Siemens Monichek** | [`wiring_meters_protection_eu_suite.png`](images/wiring_meters_protection_eu_suite.png) |
| **14** | **Onduleurs Étendus, Boîtes de Jonction & WM-Bus** | **Fronius Tauro/Symo/Gen24**, **Siel DSPX**, **Deye SUN 30-60K**, **Delta RPI-M**, **GoodWe EzLogger Pro**, **Cefem TrioSun**, **Greenheiss GH-I**, **Siemens Gamesa Proteus**, **Refusol 100K**, **Sungrow Combiner**, **Webdyn Sens'RF** | [`wiring_inverters_eu_asia_wmbus.png`](images/wiring_inverters_eu_asia_wmbus.png) |
| **15** | **Stockage BESS C&I et Utility (`LAN1` OT VLAN)** | **Dyness DH100F/200F/200Y**, **MarsEnergy LC V7.0** (`ID 1/247/N+1`), **X7 BESS** (`794` regs), **FoxESS G-MAX & P3/H3 Pro**, **Sigenergy SigenStor Plant (`ID 247`)** | [`wiring_bess_dyness_mars_x7_foxess.png`](images/wiring_bess_dyness_mars_x7_foxess.png) |
| **16** | **Centrales PV SMA & Sungrow (TCP & RS-485)** | **SMA STP-X / Core1 / Core2 / Data Manager M / Cluster Controller** (`ID 1/2/3/126`), **Sungrow Logger1000/3000 (`ID 247`) & SG/SH/LC300** | [`wiring_inverters_sma_sungrow_plant.png`](images/wiring_inverters_sma_sungrow_plant.png) |
| **17** | **Onduleurs String : SolarEdge, Growatt, KACO, CyberPower** | **SolarEdge** (`115200 8N1` / SunSpec TCP), **Growatt MAX/MOD**, **KACO blueplanet** (SunSpec `L=66`), **CyberPower CPSPV** (`1/8 UL`) | [`wiring_inverters_solaredge_growatt_kaco_cyberpower.png`](images/wiring_inverters_solaredge_growatt_kaco_cyberpower.png) |
| **18** | **Bus Météo & Encrassement Kipp & Zonen Complet** | **SMP10 (`ID 1`)**, **SMP12 (`ID 2`)**, **RT1+NTC (`ID 3`)**, **DustIQ (`ID 4`, câble 8 broches, fusible `500 mA`, FC `04`)** | [`wiring_sensors_kippzonen_dustiq_weather_bus.png`](images/wiring_sensors_kippzonen_dustiq_weather_bus.png) |
| **19** | **Bornes IRVE, Compteurs Modernes, I/O & Sécurité TI** | **ABB Terra AC**, **KEBA P30 (`DSW1.3`, `ID 255`)**, **Alpitronic HYC**, **Eastron SDM630 V2**, **Shelly Pro 3EM (`CDAB`)**, **Smappee Infinity (`F32_W`)**, **Fronius SmartMeter TS**, **I/O & Sécurité CT** | [`wiring_evse_smartmeters_io_ct_safety.png`](images/wiring_evse_smartmeters_io_ct_safety.png) |
| **20** | **Matrice Maîtresse Multi-Bus & Top 12 Pièges Terrain** | Attribution complète `Serial 1 / 2 / 3` + `LAN1 / LAN2 / 4G` + Top 12 pièges UART / Endianness / Brochage (**137** fabricants, **1 244** gammes) | [`wiring_webdynsunpm_commissioning_master_matrix.png`](images/wiring_webdynsunpm_commissioning_master_matrix.png) |

---

## 0. Socle Matériel WebdynSunPM & Écosystème Kipp & Zonen

Les bases matérielles (ponts `Tx+↔Rx+` et `Tx−↔Rx−`, activation terminaison `Ω`, séparation des bus UART sur `Serial 1 / 2 / 3`, câblage `SMP10` / `RT1`) sont détaillées dans [`WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md`](WEBDYNSUNPM_WIRING_AND_DEPLOYMENT_GUIDE.md) et [`KIPP_ZONEN_ECOSYSTEM_GUIDE.md`](KIPP_ZONEN_ECOSYSTEM_GUIDE.md).

````carousel
![Architecture Centrale PV WebdynSunPM](images/webdynsunpm_pv_plant_architecture.png)
<!-- slide -->
![Bornier RS-485 WebdynSunPM](images/wiring_webdynsunpm_rs485_pinout.png)
<!-- slide -->
![Topologie Daisy-Chain Multi-Bus](images/wiring_webdynsunpm_daisy_chain_bus.png)
<!-- slide -->
![Câblage KippZonen SMP10](images/webdynsunpm_kippzonen_smp10_wiring.png)
<!-- slide -->
![Câblage KippZonen RT1 et NTC](images/wiring_webdynsunpm_kippzonen_rt1.png)
````

---

## 1. Compteurs Électriques & Analyseurs de Réseau (`MET_*`)

### Planche 6 — Compteurs Smart Meters I (`Chint`, `Huawei`, `ABB`)
![Compteurs Chint DTSU666, Huawei DTSU666-H, ABB B23/B24 & M4M 20](images/wiring_meters_chint_huawei_abb.png)

| Fabricant / Gamme | Bornes RS-485 Vérifiées | Puissance / Mesure CT | Paramètres UART / TCP | Définition WebdynSunPM (`.csv`) |
|---|---|---|---|---|
| **Chint DTSU666** | `Pin 2 = A+`, `Pin 1 = B−`, `Pin 3 = Shield` | `3×220/380 V`, direct `≤80 A` ; Reg `3`: `0=3P4W`, `1=3P3W` | `9600 bps · 8N1 · ID 1` (Code façade `701`) | [`MET_Chint_DTSU666_Generic.csv`](../production/Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv) |
| **Huawei DTSU666-H** | `24 = RS485A`, `25 = RS485B` (`0.20–1 mm² STP`) | `Ua-3 / Ub-6 / Uc-9 / Un-10` ; CT `IA*:13/14`, `IB*:16/17`, `IC*:19/21` | `9600 bps` def. (`1200..9600`) · `8N1` · `ID 11` | [`MET_Huawei_DTSU666_H_Generic.csv`](../production/Huawei/DTSU666_H/WebdynSunPM/MET_Huawei_DTSU666_H_Generic.csv) |
| **ABB B21 / B23 / B24** | `37 = RS-485 A`, `36 = B`, `35 = Common C` | Direct (`≤65A`): `1,3(L1) 4,6(L2) 7,9(L3) 11(N)` ; CT: `2,5,8` | `1200..460k · N/O/E · ID 1..247` | [`MET_ABB_B21_B23_B24_Generic.csv`](../production/ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv) |
| **ABB M4M 20** | Bloc 3 pôles opto-isolé (RTU) / `RJ45` (ETH) | Courant `6-pole` · Tension `4-pole` · Aux `2-pole` | `9.6–115.2 kbps` ou TCP `:502` | [`MET_ABB_M4M_Generic.csv`](../production/ABB/M4M/WebdynSunPM/MET_ABB_M4M_Generic.csv) |

---

### Planche 7 — Sous-Compteurs Industriels Europe II (`Circutor`, `Panasonic`, `Inepro`, `Schneider`)
![Compteurs Circutor CVM-E3-MINI, Panasonic AKW8115, Inepro PRO380 & Schneider iEM2050](images/wiring_meters_industrial_europe.png)

| Fabricant / Gamme | Bornes RS-485 Vérifiées | Pièges & Règles Critiques Constructeur | Définition WebdynSunPM (`.csv`) |
|---|---|---|---|
| **Circutor CVM-E3-MINI** | `A+`, `B−`, `S` (GND) sous bornier inférieur | **CT S2** : raccorder terre sur **ITF**, **NE PAS** relier terre sur **MC (0.25A)**, relier **SHLD** sur **FLEX** ; Aux `A1/A2`, V `10..13`, CT `1..6` | [`MET_Circutor_CVME3MINI_Generic.csv`](../production/Circutor/CVME3MINI/WebdynSunPM/MET_Circutor_CVME3MINI_Generic.csv) |
| **Panasonic KW8M / AKW8115** | `Pin 8 (+)`, `Pin 9 (−)`, `Pin 10 (E)` | ⚠️ **Pin 10 (E) N'EST PAS la masse signal !** Pour activer la terminaison EOL, ponter **`10 (E) ↔ 9 (−)`** uniquement en bout de ligne | [`MET_Panasonic_AKW8115_Generic.csv`](../production/Panasonic/AKW8115/WebdynSunPM/MET_Panasonic_AKW8115_Generic.csv) |
| **Inepro PRO380-Mod / CT** | Bornes **`22` & `23`** | Adresse par défaut `01` ; tester permutation A/B uniquement sur la paire `22/23` si muet | [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](../production/Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv) |
| **Schneider Acti9 iEM2050** | Bornes **`23` & `24`** | Config registres : `6502` (Addr), `6503` (Baud `1200..9600`), `6504` (Parité `1=Even, 2=None, 3=Odd`), `6505` (S0) | [`MET_Schneider_IEM2050_Generic.csv`](../production/Schneider/IEM2050/WebdynSunPM/MET_Schneider_IEM2050_Generic.csv) |

---

### Planche 8 — Analyseurs & Disjoncteurs (`Carlo Gavazzi`, `Janitza`, `Socomec`, `Acrel`, `Chint NM8N`, `Enerfox`)
![Analyseurs Carlo Gavazzi, Janitza, Socomec, Acrel, Chint NM8N & Enerfox](images/wiring_meters_analyzers_gavazzi_janitza_socomec_acrel.png)

| Fabricant / Gamme | Câble / Bornes & Terminaison | Paramètres Vérifiés | Définition WebdynSunPM (`.csv`) |
|---|---|---|---|
| **Carlo Gavazzi EM530/540 · EM210/271** | Paire AWG24 + **3e fil GND** ; pont EOL **`B+ ↔ T`** sur le dernier | `9600 8N1 · ID 1` ; Max `1000 m` / `160` appareils (`1/5 UL`) ; Regs `308193..308195` | [`MET_CarloGavazzi_EM530_EM540_Generic.csv`](../production/CarloGavazzi/EM530_EM540/WebdynSunPM/MET_CarloGavazzi_EM530_EM540_Generic.csv) · [`EM210`](../production/CarloGavazzi/EM210/WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv) · [`EM271`](../production/CarloGavazzi/EM271/WebdynSunPM/MET_CarloGavazzi_EM271_Generic.csv) |
| **Janitza UMG 604-PRO** | Connecteur 2 broches ; **pas de R interne → `120 Ω 1/4 W` externe** | ⚠️ **Câbles CAT proscrits** → utiliser Lapp Unitronic `Li2YCY(TP) 2×2×0.22` (`≤1200 m`, max 32/seg) + RJ45 ETH (`:502`) + KTY83 | [`MET_Janitza_UMG604_Generic.csv`](../production/Janitza/UMG604-PRO/WebdynSunPM/MET_Janitza_UMG604-PRO_Generic.csv) |
| **Socomec DIRIS B-30 / Countis P44** | Bornes RS-485 (`LIYCY-CY 1.5 mm² max`) + `RJ9` afficheur + `4× RJ12` TI (`I01..I04`) | Aux `110–230 VAC (fusible 0.5A)` ; P44/E3x `9600/19200/38400` + S0 | [`MET_Socomec_B30_Generic.csv`](../production/Socomec/B30/WebdynSunPM/MET_Socomec_B30_Generic.csv) · [`Countis_P44`](../production/Socomec/Countis_P44/WebdynSunPM/MET_Socomec_Countis_P44_Generic.csv) |
| **Acrel DTSD1352** | Port 1 principal ; `24–25` (2e RS-485 si DI31–32 libres) ; `17–18` (pulse) ; `60,61,62,69` (3× NTC) | `1200..19200` · Parité **`None`** par défaut (257 registres) | [`MET_Acrel_DTSD1352_Generic.csv`](../production/Acrel/DTSD1352/WebdynSunPM/MET_Acrel_DTSD1352_Generic.csv) |
| **Chint NM8N (MCCB)** | Câble **S-terminal** contrôleur → module **`COMA22`** (`A+ / B−`) | `9600 / 19200 bps` (def. `9600`) · Addr `1..247` (`0xFA` super) · Cat A STP `≤1000 m` | [`OTH_Chint_NM8N_MCCB_Generic.csv`](../production/Chint/NM8N_MCCB/WebdynSunPM/OTH_Chint_NM8N_MCCB_Generic.csv) |
| **Enerfox FXM-210** | Bus RS-485 standard | Def. `ID 1` (reg `512`), `19200 bps` (`513`), `8N1` (`514`), Mode `3LN/2LL/1LL` (`529`) | [`MET_Enerfox_FXM-210-XXX_Generic.csv`](../production/Enerfox/FXM-210-XXX/WebdynSunPM/MET_Enerfox_FXM-210-XXX_Generic.csv) |

---

### Planche 13 — Sous-Compteurs EU, Protection & Coffrets DC (`Eastron`, `Legrand`, `Socomec A-40/M-50`, `Lettel`, `Polier`, `Siemens Monichek`)
![Sous-compteurs EU, protection & coffrets DC](images/wiring_meters_protection_eu_suite.png)

| Fabricant / Gamme | Bornes & Câblage Vérifiés | Règles Matérielles Clés | Définition WebdynSunPM (`.csv`) |
|---|---|---|---|
| **Eastron SDM630MCT / V2** | `Pin 14 = RS485 A (+)`, `Pin 13 = RS485 B (−)`, `Pin 12 = GND` | Tension `1(L1)/2(L2)/3(L3)/4(N)`, CT `S1/S2` sur `15..20`, FC `04` `F32` Big-Endian (`ABCD`) | [`MET_Eastron_SDM630_Modbus_V2_Generic.csv`](../production/Eastron/SDM630_Modbus_V2/WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv) |
| **Legrand Trimod (`CS141M`) & EMDX³** | `Pin 2 = RS485 (+)`, `Pin 3 = RS485 (−)`, `Pin 1 = GND` | ⚠️ **Timeout ≥ 500 ms** recommandé (`≤38400 bps`) ; jumper `120 Ω` OFF par défaut (`CS141 P23`) | [`INV_Legrand_Trimod_Generic.csv`](../production/Legrand/Trimod/WebdynSunPM/INV_Legrand_Trimod_Generic.csv) · [`MET_Legrand_EMDX_Generic.csv`](../production/Legrand/EMDX/WebdynSunPM/MET_Legrand_EMDX_Generic.csv) |
| **Socomec DIRIS A-40 & Digiware M-50/M-70** | Bornes débrochables `+ / − / NC` (`LIYCY-CY`), `RJ45 Digiware Bus` | Max `32` nœuds / `1200 m` avant répéteur ; M-50/M-70 alim **`24 VDC 20W max`** (**fusible 1A** si non-Socomec) | [`MET_Socomec_Diris_A_Generic.csv`](../production/Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv) · [`Diris_Digiware`](../production/Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) |
| **Lettel MAP4-34RJ / MCX2 / MCX4-34V** | RS-485 half-duplex (`+ / − / GND`) | `9600 bps` def. (`1200..38400`, Reg `50`) ; cadrage `N81/N82/E81/O81` (Reg `0x0805`) | [`MET_Lettel_MAP4-34RJ_Generic.csv`](../production/Lettel/MAP4-34RJ/WebdynSunPM/MET_Lettel_MAP4-34RJ_Generic.csv) · [`MCX4-34V`](../production/Lettel/MCX4-34V/WebdynSunPM/MET_Lettel_MCX4-34V_Generic.csv) |
| **Polier MTR5LMOD / MTROGMOD / PROMOD** | Section max : **`RS485 ≤ 1.5 mm²`**, Tension `≤ 1.5 mm²`, TI `≤ 2.5 mm²` | Adresse esclave décimale `001..247` (Menu pos `37/45`) | [`MET_Polier_MTR5LMOD_Generic.csv`](../production/Polier/MTR5LMOD/WebdynSunPM/MET_Polier_MTR5LMOD_Generic.csv) |
| **Siemens DCMonitor Monichek** | `A · B` (RS485) + `S` (blindage) + **`FG`** (terre `<15 cm`, idéal `<10 cm`) | `2400..38400` (def. `9600 8N1`) ; `TS1/TS2` + `SG`, `DI1..4`, `O+/O−` shunt ; Reset arc `0x0C02/03` | [`OTH_Siemens_DCMonitor_Monichek_Generic.csv`](../production/Siemens/DCMonitor_Monichek/WebdynSunPM/OTH_Siemens_DCMonitor_Monichek_Generic.csv) |

---

## 2. Capteurs Solaires & Stations Météo (`SEN_*`)

### Planche 9 — Pyranomètres & Anémomètres Multi-Marques (`Hukseflux`, `Blet`, `Lufft`, `Ingenieurbüro`, `DeltaOhm`)
![Capteurs météo Hukseflux, Blet, Lufft, Ingenieurbüro & DeltaOhm](images/wiring_sensors_hukseflux_blet_lufft_deltaohm.png)

| Capteur | Brochage & Couleurs Vérifiés | Alimentation & UART | Règle Spécifique Terrain | Définition WebdynSunPM (`.csv`) |
|---|---|---|---|---|
| **Hukseflux SR30** | `1:Marron (+VDC)`, `4:Noir (-VDC)`, `2:Blanc (B+)`, `5:Gris (A−)`, `3:Bleu (NC)` | `8..30 VDC` | ⚠️ **Fil Jaune (Shield)** relié au corps capteur : si vissé à un mât à la terre, **isoler côté coffret** ! | [`SEN_Hukseflux_SR30_Generic.csv`](../production/Hukseflux/SR30/WebdynSunPM/SEN_Hukseflux_SR30_Generic.csv) |
| **Hukseflux SR20-D2** | `Rouge (+VDC)`, `Bleu (GND)`, `Blanc (A+)`, `Vert (B−)`, `Rose/Gris (4-20mA)` | `5.5..30 VDC` · **`19200 8E1 · ID 1`** | Compatible bus **Kipp & Zonen Serial 1** (`19200 8E1`) | [`SEN_Hukseflux_SR20-D2_Generic.csv`](../production/Hukseflux/SR20-D2/WebdynSunPM/SEN_Hukseflux_SR20-D2_Generic.csv) |
| **Blet ANEH5-US4MBP** | `Rouge (+12-24V)`, `Bleu (GND)`, `Jaune (DA+)`, `Vert (DB−)` | `12..24 VDC` · **`9600 8E1`** | Sorties analogiques Dir/Vitesse sur `Gris/Noir` & `Blanc/Marron` (isoler si RS-485 pur) | [`SEN_Blet_WINDSENSOR_ANEH5-US4MBP_Generic.csv`](../production/Blet/WINDSENSOR_ANEH5-US4MBP/WebdynSunPM/SEN_Blet_WINDSENSOR_ANEH5-US4MBP_Generic.csv) |
| **Lufft WS10** | RS-485 2 fils (niveaux 3.3V) + Wi-Fi AP (`UMB-ConfigTool.NET`) | **`9..36 VDC`** (`24 VDC` SELV, **min `35 W`** fusible `2.5A T` pour chauffage) · `19200` def. | Alimentation externe dédiée impérative (trop gourmand pour Webdyn) | [`SEN_Lufft_WS10_Generic.csv`](../production/Lufft/WS10/WebdynSunPM/SEN_Lufft_WS10_Generic.csv) |
| **Ingenieurbüro Si-RS485** | Câble UV 3 m IP65 | `12..28 VDC` (typ. 40 mA @20V) · **Iso galvanique 1000 V** · **`9600 8N1 ID 1`** | Reconfigurable `1200..38400`, `8N2/8E1/8O1` via FC `0x46` | [`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](../production/IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv) |
| **DeltaOhm HD52.3D** | RS-485 / RS-422 / RS-232 | **`19200 8E1`** usine · FC `04` | Coexiste directement sur le bus `19200 8E1` Kipp & Zonen (`Serial 1`) | [`SEN_DeltaOhm_HD523D_Generic.csv`](../production/DeltaOhm/HD523D/WebdynSunPM/SEN_DeltaOhm_HD523D_Generic.csv) |

---

## 3. Onduleurs Photovoltaïques String, Hybrides & Centraux (`INV_*`)

### Planche 10 — Brochages Exact Connecteurs (`SolaX FORTH/MEGA`, `FoxESS V/VL & MQ2200`, `Jema IFX3`, `Kostal PIKO CI`)
![Brochages précis SolaX, FoxESS, Jema & Kostal](images/wiring_inverters_solax_foxess_jema_kostal.png)

| Constructeur / Série | Connecteur & Brochage Exact Vérifié | UART / TCP Critique | Définition WebdynSunPM (`.csv`) |
|---|---|---|---|
| **SolaX X3-FORTH / X3-MEGA** | Bornier COM **16 broches** : **`1·2·3`** (`485A IN+, B IN−, GND`), **`4·5·6`** (`OUT+, OUT−, GND` pass-through), **`7·8`** (`METER`), **`9·10`** (`+5V/GND`), **`11..16`** (`DRM/RG0/CL0`), **`21·22`** (`DI`) | Daisy-chain intégré `IN → OUT` (aussi `MIC-G2/PRO-G2` `9600 8N1`) | [`INV_SolaX_FORTH-MEGA_Generic.csv`](../production/SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) · [`MICG2-PROG2`](../production/SolaX/MICG2-PROG2/WebdynSunPM/INV_SolaX_MICG2-PROG2_Generic.csv) |
| **FoxESS V/VL & Bat MQ2200** | Onduleur 16 pins : **`1·16`** (`ISO_GND`), **`2·3`** (`RS485A·B` → Webdyn), **`6·7`** (`Meter485A·B`), **`10..15`** (`DI/DRM0/E_STOP`) · **MQ2200 RJ45** : `1/2 TD2±`, `3/6 RD2±`, `4/5 TD2/RD2_T`, **`7 Meter_485A`, `8 Meter_485B`** | `9600 8N1` / TCP `:502` | [`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) · [`BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv`](../production/FoxESS/Battery_HV_ECS_EP_Mira/WebdynSunPM/BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv) |
| **Jema IFX3 1050 / IFX 700** | Bornier carte contrôle **`X1 : A – B – GND`** + port **RJ45 Automate PLC** | `19200 8N1` sur `X1` + Modbus TCP `:502` PLC | [`INV_Jema_IFX3_1050_Generic.csv`](../production/Jema/IFX3_1050/WebdynSunPM/INV_Jema_IFX3_1050_Generic.csv) · [`Generic_revG`](../production/Jema/Generic_revG/WebdynSunPM/INV_Jema_Generic_revG_Generic.csv) |
| **Kostal PIKO CI 50/60** | Bornier `Data A / Data B` (max 247/hôte) + Ethernet `TCP :502` | ⚠️ **PIÈGE `8N2`** : exige **`19200 · 8 data · No parity · 2 STOP BITS` (`8N2`)** sur bus RS-485 dédié ! | [`INV_Kostal_PIKOCI_Generic.csv`](../production/Kostal/PIKOCI/WebdynSunPM/INV_Kostal_PIKOCI_Generic.csv) · [`PLENTICORE`](../production/Kostal/PLENTICORE/WebdynSunPM/INV_Kostal_PLENTICORE_Generic.csv) |

---

### Planche 11 — Onduleurs String & Centraux (`Huawei`, `Schneider`, `ABB`, `SofarSolar`, `Solis`, `Kehua`, `Kstar`, `Hyxi`, `GoodWe`, `Solplanet`)
![Matrice onduleurs string & centraux](images/wiring_inverters_huawei_abb_schneider_sofar_solis.png)

* **Huawei SUN2000** (`9600 8N1`, Big-Endian) : [`INV_Huawei_SUN2000_Generic.csv`](../production/Huawei/SUN2000/WebdynSunPM/INV_Huawei_SUN2000_Generic.csv)
* **Schneider Conext CL125** (`RS485_1`/`RS485_2` pass-through `24 AWG 1.5 STP`, max `31`, `19200/38400 8E1/8N1`) : [`INV_Schneider_CONEXT_CORE_Generic.csv`](../production/Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)
* **ABB TRIO / ULTRA** (`TRIO 9600 GT05 ≥ 1542C` ; `ULTRA 19200 8N1`) : [`INV_ABB_TRIO_20_27_6_Generic.csv`](../production/ABB/TRIO_20_27_6/WebdynSunPM/INV_ABB_TRIO_20_27_6_Generic.csv) · [`Modbus_Ultra`](../production/ABB/Modbus_Ultra/WebdynSunPM/INV_ABB_Modbus_Ultra_Generic.csv)
* **SofarSolar** (`9600 8N1`, `1–63`, `≤1000 m`) : [`INV_SofarSolar_1-40KTL_Generic.csv`](../production/SofarSolar/1-40KTL/WebdynSunPM/INV_SofarSolar_1-40KTL_Generic.csv) · [`HYD_G3`](../production/SofarSolar/HYD_G3/WebdynSunPM/INV_SofarSolar_HYD_G3_Generic.csv)
* **Solis Grid-Tied** (`9600 8N1`, ⚠️ **délai inter-trame > 300 ms** impératif) : [`INV_Solis_GENERIC_GridTied_Generic.csv`](../production/Solis/GENERIC_GridTied/WebdynSunPM/INV_Solis_GENERIC_GridTied_Generic.csv)
* **Kehua (`9600 8N1`) & Kstar (`9600 8N1`, max 32)** : [`INV_Kehua_SPI100-250K-B_Generic.csv`](../production/Kehua/SPI100-250K-B/WebdynSunPM/INV_Kehua_SPI100-250K-B_Generic.csv) · [`INV_Kstar_KIG1-250K_Generic.csv`](../production/Kstar/KIG1-250K/WebdynSunPM/INV_Kstar_KIG1-250K_Generic.csv)
* **Hyxi HYX-S (`⚠️ 115200 bps 8N1` — isoler !)** : [`INV_Hyxi_100-120K_Generic.csv`](../production/Hyxi/100-120K/WebdynSunPM/INV_Hyxi_100-120K_Generic.csv)
* **GoodWe (`9600 8N1`, réveil DC/AC requis sur ES/EM) & Solplanet ASW (`9600 8N1`)** : [`INV_GoodWe_SDTG2_Generic.csv`](../production/GoodWe/SDTG2/WebdynSunPM/INV_GoodWe_SDTG2_Generic.csv) · [`INV_Solplanet_ASW_Series_Generic.csv`](../production/Solplanet/ASW_Series/WebdynSunPM/INV_Solplanet_ASW_Series_Generic.csv)

---

### Planche 14 — Onduleurs Étendus, Boîtes de Jonction & Radio WM-Bus (`Fronius`, `Siel`, `Deye`, `Delta`, `Cefem`, `Greenheiss`, `Refusol`, `Gamesa`, `Webdyn Sens'RF`)
![Onduleurs étendus, combiners & passerelles WM-Bus](images/wiring_inverters_eu_asia_wmbus.png)

* **Fronius Tauro / ECO / Symo / Primo / Gen24** : push-in `M0 / M1` (CAT5 STP `≤300 m`, max `4` participants/entrée, batterie = `2`), `LAN ≤100 m` TCP `:502`, boucle arrêt urgence **WSD** (`≤28` onduleurs / `100 m`, #1 en Master) — [`INV_Fronius_Tauro_50-3-D_Generic.csv`](../production/Fronius/Tauro_50-3-D/WebdynSunPM/INV_Fronius_Tauro_50-3-D_Generic.csv) · [`Symo_Primo_Gen24`](../production/Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv)
* **Siel SOLEIL DSPX** : bus Zone **`25(+) / 26(−)`** (blindage `29`) + AUX **`27(+) / 28(−)`** (blindage `30`), `≤1200 m` — [`INV_Siel_DSP-DSPX_Generic.csv`](../production/Siel/DSP-DSPX/WebdynSunPM/INV_Siel_DSP-DSPX_Generic.csv)
* **Deye SUN 30-60K-G03** (`A / B / GND` ↔ Eastron SDM630MCT `14 / 13 / 12`) — [`OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv`](../production/Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSunPM/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv)
* **Delta RPI-M6A..M88H (`19200 bps 8N1` usine)** — [`OTH_Delta_M15A-flex_COM115_Generic.csv`](../production/Delta/M15A-flex_COM115/WebdynSunPM/OTH_Delta_M15A-flex_COM115_Generic.csv)
* **GoodWe EzLogger Pro** (`COM1..3 A/B` `≤1000 m` + `NET` Ethernet) — [`COM_GoodWe_EzLogger_Pro_Generic.csv`](../production/GoodWe/EzLogger_Pro/WebdynSunPM/COM_GoodWe_EzLogger_Pro_Generic.csv)
* **Cefem TrioSun/Top (`2.4/4.8/9.6k 8N1`) & Greenheiss GH-I (`RS485 9600 8N1`)** — [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](../production/Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) · [`INV_Greenheiss_GH-I_Style_Generic.csv`](../production/Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv)
* **Siemens Gamesa Proteus (`CCU RJ45 TCP :502`) & Refusol 100K (`2× LAN / 2× RS485 SunSpec`)** — [`INV_Siemens_GAMESA_Proteus_Generic.csv`](../production/Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv) · [`OTH_Refusol_REFU-Modbus_Protocol_Generic.csv`](../production/Refusol/REFU-Modbus_Protocol/WebdynSunPM/OTH_Refusol_REFU-Modbus_Protocol_Generic.csv)
* **Sungrow PV Combiner Box (`9600 8N1`)** — [`INV_Sungrow_PVCombinerBox_Generic.csv`](../production/Sungrow/PVCombinerBox/WebdynSunPM/INV_Sungrow_PVCombinerBox_Generic.csv)
* **Webdyn Sens'RF Pulse & Thyg (`169 / 868 MHz` WM-Bus)** — [`OTH_Webdyn_Sens_IO_Generic.csv`](../production/Webdyn/Sens_IO/WebdynSunPM/OTH_Webdyn_Sens_IO_Generic.csv) · [`OTH_Webdyn_Sens_IO-8AI_Generic.csv`](../production/Webdyn/Sens_IO-8AI/WebdynSunPM/OTH_Webdyn_Sens_IO-8AI_Generic.csv)

---

## 4. Passerelles Ethernet Modbus TCP (`:502`) & Stockage BESS (`COM_*` / `BAT_*`)

### Planche 12 — Architecture Dual-LAN WebdynSunPM (`LAN1` OT / `LAN2` SCADA), Data Loggers & BESS
![Passerelles Modbus TCP Port 502 & Architecture BESS](images/wiring_tcp_gateways_bess_lan.png)

| Plateforme / Passerelle | IP / Port TCP / Unit IDs Vérifiés | Architecture & Définitions WebdynSunPM |
|---|---|---|
| **Sungrow Logger1000 / 3000** | `12.12.12.12:502` (ETH2 `13.13.13.13`) · Logger ID `247` + IDs aval | [`COM_Sungrow_Logger1000_3000_Generic.csv`](../production/Sungrow/Logger1000_3000/WebdynSunPM/COM_Sungrow_Logger1000_3000_Generic.csv) |
| **Solplanet Ai-Logger** | Port `502` · Remap `COM1` (`3..32`), `COM2` (`51..80`), `COM3` (`102..131`) | [`INV_Solplanet_Ai_Logger_Generic.csv`](../production/Solplanet/Ai_Logger/WebdynSunPM/INV_Solplanet_Ai_Logger_Generic.csv) |
| **SMA STP-X / Core1 / WebBox** | Port `502` · `Unit ID 3 / 126` (WebBox: `1`=GW, `2`=Plant, `3..247`=Dev) | [`INV_SMA_Sunny_Tripower_X_Generic.csv`](../production/SMA/Sunny_Tripower_X/WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv) · [`Webbox`](../production/SMA/Webbox/WebdynSunPM/INV_SMA_Webbox_Generic.csv) |
| **Huawei SmartLogger 3000** | Port `502` Ethernet (`SUN2000` + `LUNA2000` agrégés) | [`INV_Huawei_SmartLogger_Generic.csv`](../production/Huawei/SmartLogger/WebdynSunPM/INV_Huawei_SmartLogger_Generic.csv) |
| **ABB Terra AC Charger** | Port `502` / RS-485 (interrogation régulière `30s–90s` requise) | [`OTH_ABB_Terra_AC_Charger_Generic.csv`](../production/ABB/Terra_AC_Charger/WebdynSunPM/OTH_ABB_Terra_AC_Charger_Generic.csv) |
| **X7 All-In-One BESS** | Port `502` · `ID 1` · `794` regs (`368` cellules, EMS, PCS, DI) | [`BAT_X7_X7_BESS_Generic.csv`](../production/X7/X7_BESS/WebdynSunPM/BAT_X7_X7_BESS_Generic.csv) |
| **Dyness DH-Series (`DH200Y/F`)** | Port `502` / RTU · `1 024` regs (Cooling, HVAC, PCS #4/#5, cellules) | [`BAT_Dyness_DH_Series_Generic.csv`](../production/Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) |
| **MarsEnergy LC V7.0** | Port `502` · `ID 1` (LC), `ID 247` (EMS FC03/04), `ID N` (Racks) | [`BAT_MarsEnergy_LocalController_AllInOne_Generic.csv`](../production/MarsEnergy/LocalController_AllInOne/WebdynSunPM/BAT_MarsEnergy_LocalController_AllInOne_Generic.csv) |
| **FoxESS P3 / H3 Pro & G-MAX** | Port `502` / RTU · `P3_H3_Pro` unifié (`1 280` reg.) + `G-MAX` (`1 705` reg.) | [`INV_FoxESS_P3_H3_Pro_Generic.csv`](../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) · [`G_MAX`](../production/FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv) |

> [!CAUTION]
> **Séparation Réseau BESS (`LAN1` vs `LAN2`)** : Les systèmes de stockage BESS (`X7`, `Dyness`, `MarsEnergy`, `FoxESS`, `Sigenergy`) exposent des registres critiques d'écriture (`FC 06 / FC 16`) sur le **Port TCP 502**. Isoler impérativement ces équipements sur le VLAN OT dédié derrière **`LAN1`** du WebdynSunPM — ne jamais exposer directement le port `502` côté WAN (`LAN2` / 4G).

---

## 5. Planches Étendues — BESS, Centrales SMA/Sungrow, Onduleurs String, DustIQ, IRVE/Compteurs & Matrice Maîtresse (Planches 15–20)

Les 6 planches haute définition ci-dessous sont générées de façon reproductible par [`scripts/generate_wiring_atlas_plates.py`](../scripts/generate_wiring_atlas_plates.py) à partir des manuels officiels constructeurs et des définitions certifiées de `production/` :

### Planche 15 — Stockage BESS C&I & Utility (`Dyness`, `MarsEnergy`, `X7`, `FoxESS`, `Sigenergy`)
![Architecture BESS LAN1 OT VLAN](images/wiring_bess_dyness_mars_x7_foxess.png)

* **Sigenergy SigenStor Plant ESS** (`TCP :502`, `Plant Slave ID 247`, `FC 04 30000..30087` + `FC 03 40000..40036`) : [`BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv`](../production/Sigenergy/SigenStor_Plant_ESS/WebdynSunPM/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv)

### Planche 16 — Centrales PV SMA & Sungrow (Speedwire TCP `:502`, Logger1000/3000 & RS-485)
![Câblage centrales SMA et Sungrow](images/wiring_inverters_sma_sungrow_plant.png)

### Planche 17 — Onduleurs String : `SolarEdge`, `Growatt`, `KACO` & `CyberPower`
![Câblage SolarEdge, Growatt, KACO et CyberPower](images/wiring_inverters_solaredge_growatt_kaco_cyberpower.png)

### Planche 18 — Bus Météo & Encrassement Kipp & Zonen Complet (`SMP10`, `SMP12`, `RT1` & `DustIQ`)
![Bus météo complet Kipp & Zonen et DustIQ](images/wiring_sensors_kippzonen_dustiq_weather_bus.png)

### Planche 19 — Bornes IRVE (`ABB Terra AC`, `KEBA P30`, `Alpitronic HYC`), Compteurs Modernes (`Eastron`, `Shelly Pro 3EM`, `Smappee Infinity`, `Fronius SmartMeter TS`), I/O & Sécurité CT
![IRVE, compteurs modernes, I/O Webdyn et sécurité CT](images/wiring_evse_smartmeters_io_ct_safety.png)

| Équipement (Nouvelles Gammes Certifiées) | Interface & Réglages Vérifiés | Définition WebdynSunPM (`.csv`) |
|---|---|---|
| **KEBA KeContact P30** | `TCP :502`, `Unit ID 255`, DIP **`DSW1.3 = ON`** + redémarrage, `FC 03 U32` / `FC 06 U16` (`5004..5020`) | [`OTH_KEBA_KeContact_P30_Generic.csv`](../production/KEBA/KeContact_P30/WebdynSunPM/OTH_KEBA_KeContact_P30_Generic.csv) |
| **Shelly Pro 3EM** | Ethernet `LAN1` `TCP :502`, `FC 04` (`31000+` & `31160+`), **CDAB Word-Swap (`F32_W` / `U32_W`)** | [`MET_Shelly_Pro_3EM_Generic.csv`](../production/Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv) |
| **Smappee Infinity** | RS-485 2 fils (`38400/115200 8N1`, `ID 61`), `FC 03`, **Low-Word-First (`F32_W` / `I32_W`)** | [`MET_Smappee_Infinity_Generic.csv`](../production/Smappee/Infinity/WebdynSunPM/MET_Smappee_Infinity_Generic.csv) |
| **Fronius SmartMeter TS** | SunSpec `TCP :502` (`ID 240`) ou RS-485 `9600 8N1`, Model `1` + Float AC-Meter `21x` (`FC 03 F32`) | [`MET_Fronius_SmartMeter_TS_Generic.csv`](../production/Fronius/SmartMeter_TS/WebdynSunPM/MET_Fronius_SmartMeter_TS_Generic.csv) |
| **Eastron SDM630-Modbus V2** | RS-485 `Pin 14=A+ / 13=B- / 12=GND`, `9600 8N1 ID 1`, `FC 04` Big-Endian `F32` (`ABCD`) | [`MET_Eastron_SDM630_Modbus_V2_Generic.csv`](../production/Eastron/SDM630_Modbus_V2/WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv) |

### Planche 20 — Matrice Maîtresse Multi-Bus WebdynSunPM & Top 12 Pièges de Mise en Service
![Matrice maîtresse multi-bus WebdynSunPM](images/wiring_webdynsunpm_commissioning_master_matrix.png)

> [!NOTE]
> Pour l'inventaire complet des sources constructeurs vérifiées couvrant l'ensemble des **137 équipementiers** et **1 244 gammes**, consultez [`docs/MANUFACTURERS_SOURCES_CATALOG.md`](MANUFACTURERS_SOURCES_CATALOG.md), [`production/SOURCES.md`](../production/SOURCES.md) et [`sources/README.md`](../sources/README.md).
