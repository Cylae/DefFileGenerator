# Catalog audit · Audit du catalogue

[Documentation](index.md) · 2026-12-30

## English

The production catalog contains **223,307 CSV data rows** across **1,000 definitions** (**2,000 CSV/INI files** across **176 manufacturers**, passing `1,000 / 1,000` in `scripts/validate_production.py` and `deffilegen catalog verify` with zero `CMD_*` `Action=4` divergences and **0 genuine unresolved `ADDRESS_OVERLAP` defects**), backed by **633 SHA-256 archived documents** across **135 manufacturers** in `sources/MANIFEST.json` and **311 per-vendor `README_DOC.md` guides** (`135` in `sources/` + `176` in `production/`).

All **2,000 files** match the SHA-256 values recorded in their range `VERSIONS.json` ledgers, and rebuilding every Classic `.ini` file in memory with the compatibility renderer reproduces identical bytes (`deffilegen catalog regenerate-ini --check`: `1000/1000 up_to_date, stale=0, errors=0`). Deterministic full-pack builds via `scripts/rebuild_definitions.py` output **1,024 CSV / 1,017 INI / 130 lossless `classic-split64/` variants** (`generated_definitions/webdyn-definitions.zip`). The paired catalog regression (`tests/test_paired_catalog_metadata.py`) verifies those properties, including file sizes and row counts in `production/CATALOG.json`.

The additional isolated generation check ran twice for 71 vendor outputs across ABB, Carlo Gavazzi, Huawei, Kaco and Sungrow (from the 627-definition / 1,254-file / 180,663-row baseline prior to the 2026-12-15 expansion). Each pass produced the same bytes and passed all five format checks. These are vendor outputs before range consolidation.

**Classic coverage.** In the 2026-12-14 baseline audit, the compatibility renderer omitted 1,493 rows in 99 files (753 `I64`, 707 `U64`, 26 `U64_B`, 2 `U64_W`, 3 `IP`, and 2 `MAC` entries). Keep the published files for existing installations. To export paired counters into a separate file, use the command below. It rejects incomplete conversions and layouts that cannot be represented faithfully. Read both unsigned halves together. Use the embedded metadata and the Python helpers `read_split_metadata` and `reassemble_split_value` before applying the original factor and offset once.

**Review before deployment.** The 2026-12-14 semantic audit also raised 824 overlap warnings and 8 legacy tag warnings across 24 files (3 legacy tag warnings on `BAT_FoxESS_G_MAX_Generic.csv` were subsequently cleared). An overlapping range may describe another view of a register. Check the function code, bit range and device revision against the manufacturer table. Do not shift all subsequent addresses to silence a warning.

## Français

Le catalogue de production contient **223 307 lignes de données CSV** réparties sur **1 000 définitions** (**2 000 fichiers CSV/INI** pour **176 fabricants**, validés `1 000 / 1 000` par `scripts/validate_production.py` et `deffilegen catalog verify` avec zéro divergence `CMD_*` `Action=4` et **0 chevauchement `ADDRESS_OVERLAP` réel non résolu**), appuyés par **633 documents archivés SHA-256** sur **135 fabricants** dans `sources/MANIFEST.json` et **311 guides de traçabilité `README_DOC.md` par fabricant** (`135` dans `sources/` + `176` dans `production/`).

Les empreintes SHA-256 des **2 000 fichiers** correspondent aux historiques `VERSIONS.json` de gamme, et la régénération en mémoire des INI historiques reproduit exactement les octets publiés (`deffilegen catalog regenerate-ini --check` : `1000/1000` à jour, `0` obsolète, `0` erreur). La reconstruction complète via `scripts/rebuild_definitions.py` produit **1 024 CSV / 1 017 INI / 130 variantes sans perte `classic-split64/`** (`generated_definitions/webdyn-definitions.zip`). Le test de cohérence (`tests/test_paired_catalog_metadata.py`) vérifie aussi les tailles et les nombres de lignes de l’index `production/CATALOG.json`.

Un contrôle complémentaire a généré deux fois 71 sorties ABB, Carlo Gavazzi, Huawei, Kaco et Sungrow dans un dossier temporaire (sur la base antérieure de 627 définitions / 1 254 fichiers / 180 663 lignes avant l’extension du 2026-12-15). Les octets sont identiques et les cinq contrôles de format passent. Ces sorties précèdent la consolidation par gamme.

**Couverture Classic.** Lors de l’audit de référence du 2026-12-14, la conversion historique omettait 1 493 lignes dans 99 fichiers, dont 753 `I64`, 707 `U64`, 26 `U64_B`, 2 `U64_W`, 3 `IP` et 2 `MAC`. Pour conserver la compatibilité des installations, les INI publiés restent inchangés. La première commande ci-dessous crée une sortie distincte et refuse les conversions incomplètes ou impossibles à représenter fidèlement. Lisez les deux moitiés non signées dans la même requête. Utilisez les métadonnées intégrées avec `read_split_metadata` puis `reassemble_split_value`. Appliquez le facteur et le décalage une seule fois après reconstruction.

**Points à vérifier.** L’audit sémantique du 2026-12-14 relevait aussi 824 chevauchements et 8 anciens tags dans 24 fichiers (3 anciens tags sur `BAT_FoxESS_G_MAX_Generic.csv` ont depuis été nettoyés). Une plage commune peut correspondre à deux vues d’une même mesure. Contrôlez le code fonction, les bits concernés et la révision du matériel avec la table constructeur avant toute modification.

## 2026-12-15 Expansion · Extension du catalogue

- **English:** Added 10 certified definitions across 9 new manufacturers (`AdvancedEnergy`, `PDL`, `PQPlus`, `Pixii`, `Sinapsi`, `Tbox`, `Vectron`, `YaskawaSolectria`, `Zigor`), expanding the catalog from 627 definitions (1,254 files, 180,663 CSV data rows, 137 manufacturers) to **637 definitions** (**1,274 files**, **185,353 CSV data rows**, **146 manufacturers**) and `sources/MANIFEST.json` to **379 documents** across **69 manufacturers** (`637 / 637` PASS in `scripts/validate_production.py`, zero `CMD_*` `Action=4` divergences).
- **Français :** Ajout de 10 définitions certifiées pour 9 nouveaux fabricants, portant `production/` de 627 définitions (1 254 fichiers, 180 663 lignes CSV, 137 fabricants) à **637 définitions** (**1 274 fichiers**, **185 353 lignes de données CSV**, **146 fabricants**) et `sources/MANIFEST.json` à **379 documents** répartis sur **69 fabricants** (`637 / 637` PASS via `scripts/validate_production.py`, zéro divergence `CMD_*` `Action=4`).

## 2026-12-16 Expansion · Extension du catalogue

- **English:** Archived 6 official manufacturer manuals (`Vaisala_WXT530_Modbus_M212248EN.pdf`, `Finder_7M24_7M38_Modbus.pdf`, `Eastron_SDM120_Modbus_Protocol_V2.4.pdf`, `Circutor_CVM_C10_Manual.pdf`, `Circutor_CEM_C31_Manual.pdf`, `Janitza_UMG96-PA_Modbus_Address_List.pdf`) under `sources/` (**385 documents**, **72 manufacturers**) and added 9 certified SunPM/Classic definitions (`Vaisala/WXT530`, `Finder/7M24`, `Finder/7M38`, `Eastron/SDM120_Modbus`, `Circutor/CVM_C10`, `Circutor/CEM_C31`, `Janitza/UMG96-PA`, `Janitza/UMG96RM`, `Janitza/UMG104`), followed by Wave 4 archiving 2 additional official manuals (`Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf`, `Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf` -> **387 documents**, **72 manufacturers**) and adding `Siemens/SENTRON_PAC4200` (67 registers) and `Lufft/WS501_UMB` (54 registers), bringing `production/` to **648 definitions** (**1,296 files**, **185,750 CSV data rows**, **148 manufacturers**; `648 / 648` PASS in `scripts/validate_production.py` and `deffilegen catalog verify`).
- **Français :** Archivage de 6 manuels constructeurs officiels sous `sources/` puis de 2 manuels supplémentaires en vague 4 (`Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf`, `Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf` -> **387 documents**, **72 fabricants**) et ajout des définitions certifiées SunPM/Classic (`Vaisala/WXT530`, `Finder/7M24`, `Finder/7M38`, `Eastron/SDM120_Modbus`, `Circutor/CVM_C10`, `Circutor/CEM_C31`, `Janitza/UMG96-PA`, `Janitza/UMG96RM`, `Janitza/UMG104`, `Siemens/SENTRON_PAC4200`, `Lufft/WS501_UMB`), portant `production/` à **648 définitions** (**1 296 fichiers**, **185 750 lignes de données CSV**, **148 fabricants** ; `648 / 648` PASS via `scripts/validate_production.py` et `deffilegen catalog verify`).

## 2026-12-22 Expansion & Full Regeneration Audit · Extension et régénération complète

- **English:** Executed a full double-pass regeneration matrix across all 18 vendor engines (`tests/test_massive_regeneration_matrix.py`), all 655 `production/` INI regenerations, 24 `catalog/` (`Gill` + `IMT`) pairs, and all 394 `sources/MANIFEST.json` SHA-256 archives. Cross-verified existing archived definitions online (`Shelly/Pro_3EM` enriched from 23 to 69 registers from official `shelly-api-docs.shelly.cloud`), and generated 7 new certified definitions from official online manufacturer specifications (`Eastron/SDM230_Modbus` 27 regs, `Eastron/SDM72D_M` 40 regs, `Shelly/Pro_EM_50` 39 regs, `Lovato/DMG_Series` 35 regs, `Lambrecht/uSonic_Modbus` 11 regs, `Moxa/ioLogik_E1242` 29 regs, `Teltonika/RUTX11` 17 regs), bringing `production/` to **655 definitions** (**1,310 files**, **185,893 CSV data rows**, **152 manufacturers**) and `sources/MANIFEST.json` to **394 documents** across **77 manufacturers**.
- **Français :** Exécution d'une matrice de régénération complète en double passe sur les 18 moteurs constructeurs (`tests/test_massive_regeneration_matrix.py`), les 655 paires `production/`, les 24 paires `catalog/` (`Gill` + `IMT`) et les 394 empreintes SHA-256 de `sources/MANIFEST.json`. Vérification en ligne de définitions existantes (`Shelly/Pro_3EM` enrichi de 23 à 69 registres depuis `shelly-api-docs.shelly.cloud`) et génération de 7 nouvelles définitions certifiées depuis des documentations officielles en ligne (`Eastron/SDM230_Modbus` 27 reg., `Eastron/SDM72D_M` 40 reg., `Shelly/Pro_EM_50` 39 reg., `Lovato/DMG_Series` 35 reg., `Lambrecht/uSonic_Modbus` 11 reg., `Moxa/ioLogik_E1242` 29 reg., `Teltonika/RUTX11` 17 reg.), portant `production/` à **655 définitions** (**1 310 fichiers**, **185 893 lignes CSV**, **152 fabricants**) et `sources/MANIFEST.json` à **394 documents** sur **77 fabricants**.

## 2026-12-25 Phase 4 — Overlap Audit, QualityScorecard & Legacy Range Rationalization

### 1. QualityScorecard & Source Provenance (`production/CATALOG.json`)

Every definition in `production/` (**1,000** files) and `catalog/` (**24** files) is scored deterministically (`0..100`) by `compute_quality_scorecard()` using 5 dimensions (`syntax_and_pillars`, `overlap_hygiene`, `semantic_tags`, `units_and_scaling`, `verification_and_packing` with real companion `.ini` packing efficiency) and embedded in `production/CATALOG.json` (`items[*].quality_scorecard`, `items[*].source_provenance_status`, and top-level `scorecard_summary`):

| Catalog | Files | Avg Score | Min / Max | Grades (`A+` / `A` / `B` / `C` / `D` / `F`) | Genuine `ADDRESS_OVERLAP` | `VALID_BITFIELD_VIEW` |
|---|---:|---:|---:|---|---:|---:|
| `production/` | 1,000 | 82.47 | 70 / 98 | `37 / 175 / 778 / 10 / 0 / 0` | **0** | 782 |
| `catalog/` (`Gill` + `IMT`) | 24 | 87.54 | 85 / 88 | `0 / 17 / 7 / 0 / 0 / 0` | **0** | 0 |

- **Source Provenance Breakdown (`production/`)**: `verified_primary` (**578**), `sunspec_pics` (**89**), `datasheet_reference` (**9**), `legacy_unlinked` (**324**, including definitions without a direct source link). All **24** `catalog/` definitions carry `verified_primary` provenance via hash-pinned `definitions.index.json` manifests.
- **Waves 1–3 Global Expansion & Autonomous Swarm (+31 certified pairs, `969 -> 1,000`)**: Added **31** verified profiles across **13** manufacturers (`Accuenergy/Acuvim_II_V3`, `ApogeeInstruments` x4, `CampbellScientific` x5, `ChauvinArnoux/ULYS_MD100_M`, `Comet` x4, `EE_Elektronik` x5, `Elsner` x2, `Finder/7E_78_86`, `Measurlogic` x2, `Morningstar` x2, `RayleighInstruments` x1, `Veris` x2, `WattNode` x1) via `DefFileGenerator/vendors/global_expansion_maps.py`, archived 9 live-sourced primary manuals (`Accuenergy`, `ChauvinArnoux`, `Elsner`, `Finder`, `Morningstar` x2, `RayleighInstruments`, `WattNode`, `Victron` latest), and verified double-pass determinism, independent oracles, 5-Pillar compliance, and `VirtualModbusServer` loopback.
- **Phase 4.3B Expansion (+105 certified pairs, `864 -> 969`)**: Added **54** official SunSpec Alliance standard profiles (`101..807` from `sunspec/models`), **17** distinct Teltonika cellular/router profiles, **7** Huawei SUN2000/LUNA2000 profiles, **6** Advantech ADAM-62xx I/O & AI modules, **3** Deye V1.18 profiles, **2** IME Nemo 96HD/96HDLe profiles, **2** Schneider PM5110/PM53xx profiles, **2** SolaX G4 profiles, **2** SMA (`STP_125_70`, `STP_50_41`) profiles, and distinct verified ranges for `Bender/iso685`, `Eastron/SDM630MCT`, `FoxESS/Commercial_V1_05`, `GoodWe/MT_SMT_SDT_G2_V1_1`, `Kstar/KSG_1_60K`, `SAJ/H2_3_6K_S2`, `Socomec/DIRIS_Digiware_I35DC`, `Solis/RHI_S6_Hybrid`, `Sungrow/SH_Hybrid_V1.1.9`, and `Wago/750_362` (0 `ADDRESS_OVERLAP`, 0 `LEGACY_TAG`, 0 `CMD_* Action=4`, 100% loopback verified).

### 2. Overlap Audit Classification Across the 24 Baseline Files (944 Baseline Warnings -> 0 Genuine Overlaps)

`DefFileGenerator/semantics/auditor.py` (`audit_csv_overlaps`) classifies non-colliding `BITS`/`U8`/`I8` sub-word slices sharing a base address solely with a parent whole word (`U16`/`I16`/`U32`/`I32`) as `INFO` (`VALID_BITFIELD_VIEW` / `VALID_MULTI_VIEW`), while preserving strict `ADDRESS_OVERLAP` detection for all true word collisions, duplicate registers, and colliding bit/byte slices (while keeping `DefFileGenerator/core/types_and_addresses.py:check_address_overlap` 100% backward compatible).

| File / Range | Baseline `ADDRESS_OVERLAP` | Classification & Action Taken | Post-Audit `ADDRESS_OVERLAP` | `VALID_BITFIELD_VIEW` |
|---|---:|---|---:|---:|
| `AnswerDrives/Inverter` | 82 | `VALID_BITFIELD_VIEW` (non-colliding `BITS` slices on `U16` status/trip words) | 0 | 82 |
| `AnswerDrives/Solargate` | 82 | `VALID_BITFIELD_VIEW` (non-colliding `BITS` slices on `U16` status/trip words) | 0 | 82 |
| `Efacec/PV250HE_PV375HE` | 52 | `VALID_BITFIELD_VIEW` (non-colliding `BITS` slices on `U16` alarm words) | 0 | 52 |
| `Monichek/CombinerBox` | 4 | `VALID_BITFIELD_VIEW` (`263_0_1..3_1` `BITS` on `263` `U16`) | 0 | 4 |
| `Siemens/DCMonitor_Monichek` | 4 | `VALID_BITFIELD_VIEW` (`263_0_1..3_1` `BITS` on `263` `U16`) | 0 | 4 |
| `Siemens/GAMESA_Proteus` | 468 | `VALID_BITFIELD_VIEW` (non-colliding `BITS` slices on `U16` words) | 0 | 468 |
| `FoxESS/P3_H3_Pro` | 25 | **Fixed**: changed parent words `39063/39065/39067/39068/39069/46001` from `_0_16;BITS` to `U16` | 0 | 25 |
| `Growatt/W_Growatt` | 2 | **Fixed**: moved `3103_1_1` & `3103_2_1` standby bits to `3104_1_1` & `3104_2_1` | 0 | 0 |
| `Huawei/364233-A`, `364233-A_noBF`, `Modbus_364233-A` (3 files) | 9 (3 each) | **Fixed**: removed bogus `BitOffset:4..8` rows, mapped `32321_1_1`/`32321_2_1`, fixed `32325` `U32` & `32327` `U32` | 0 | 0 |
| `Huawei/60-HV`, `MODBUS_60-HV`, `81012141820`, `MODBUS_81012141820` (4 files) | 16 (4 each) | **Fixed**: removed bogus `BitOffset:4..8` rows, fixed `32321_0_1`/`32321_1_1`/`32321_2_1` | 0 | 0 |
| `Huawei/SUN2000` | 15 | **Fixed**: removed bogus `BitOffset:4..8` & 11 colliding `0xXX_500XX` placeholder rows, fixed `32321_1_1`/`32321_2_1` | 0 | 0 |
| `Ingeteam/MODBUS_INGETEAM` | 8 | **Fixed**: qualified low-byte string currents `30005..30012` as `30005_0..30012_0` (`U8`) | 0 | 0 |
| `Ingeteam/Modbus_PowerBlock` | 1 | **Fixed**: removed corrupted `78_0;I8;Stop events3;WIND_SPEED;0.0` row | 0 | 0 |
| `PDL/Elite440` | 4 | **Fixed**: `Billing Trigger` -> Coil FC1 (`1`), `Flags ***` bits -> `40750_0_1..15_1`, `Special Flags` bits -> `40756_0_1..2_1` | 0 | 19 |
| `PQPlus/UMD96` | 16 | **Fixed**: removed 16 duplicate endian-test rows at `8192`/`8196` | 0 | 0 |
| `Pixii/PowerShaper` | 12 | **Fixed**: removed 8 redundant `(LSB)` words + 3 duplicate `set- point` rows, fixed `30157` `Module status` -> `U16` | 0 | 0 |
| `Sinapsi/TCP_Modbus_Server` | 32 | **Fixed**: rebuilt 55 clean registers from `MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf` (real addresses, no legend rows) | 0 | 0 |
| `Webdyn/Sens_IO` | 50 | **Fixed**: merged `UNIT_ID` onto `6`, removed colliding `6_1`, `100_1`, `118_1`, `121_1` | 0 | 46 |
| `YaskawaSolectria/XGI_1000` | 62 | **Fixed**: rebuilt 250 SunSpec registers from `docr-070999-a` PDF (removed overview/example/bit-index duplicates) | 0 | 0 |

### 3. Legacy Range Alias Rationalization (`legacy_range_aliases`)

To keep 100% backward compatibility for all existing `production/<Manufacturer>/<Range>/` paths while improving search and UI display clarity, `DefFileGenerator/catalog_service.py` (`LEGACY_RANGE_ALIASES`, `resolve_legacy_range_alias`) and `production/CATALOG.json` (`legacy_range_aliases`) index **56** site-specific, legacy-year, generic-baseline, and legacy-variant range aliases (including `Alan/india_Alan`, `AnswerDrives/2009_WebdynSunPM`, `Waaree/new`, `Schneider/new`, `Sineng/central_New`, `SolarEdge/FromIndia`, `Generic/*`, `Delta/*`, and `Kaco/*`).

## Commands · Commandes

```sh
python -m DefFileGenerator.webdynsun_ini meter.csv meter-paired.ini
python -m DefFileGenerator.main audit production --json > audit.json
python -m pytest -p no:cacheprovider tests/test_paired_catalog_metadata.py
```

## Model details (2026-12-14 baseline) · Détail par modèle (base 2026-12-14)

| CSV | Classic omissions / Lignes omises | Overlaps / Chevauchements | Legacy tags / Anciens tags |
|---|---:|---:|---:|
| [INV_ABB_LM1_SunSpec_Generic.csv](../production/ABB/LM1_SunSpec/WebdynSunPM/INV_ABB_LM1_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_ABB_PVS-30-TL_Generic.csv](../production/ABB/PVS-30-TL/WebdynSunPM/INV_ABB_PVS-30-TL_Generic.csv) | 6 | 0 | 0 |
| [INV_ABB_Velux_SunSpec_Generic.csv](../production/ABB/Velux_SunSpec/WebdynSunPM/INV_ABB_Velux_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [MET_ABB_B21_B23_B24_Generic.csv](../production/ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv) | 60 | 0 | 0 |
| [MET_AEberle_14178-PM_MODBUS_Generic.csv](../production/AEberle/14178-PM_MODBUS/WebdynSunPM/MET_AEberle_14178-PM_MODBUS_Generic.csv) | 30 | 0 | 0 |
| [INV_AnswerDrives_Inverter_Generic.csv](../production/AnswerDrives/Inverter/WebdynSunPM/INV_AnswerDrives_Inverter_Generic.csv) | 0 | 82 | 0 |
| [INV_AnswerDrives_Solargate_Generic.csv](../production/AnswerDrives/Solargate/WebdynSunPM/INV_AnswerDrives_Solargate_Generic.csv) | 0 | 82 | 0 |
| [BAT_Atmoce_MC-MG_Generic.csv](../production/Atmoce/MC-MG/WebdynSunPM/BAT_Atmoce_MC-MG_Generic.csv) | 5 | 0 | 0 |
| [COM_Atmoce_Gateway_V1.2_Generic.csv](../production/Atmoce/Gateway_V1.2/WebdynSunPM/COM_Atmoce_Gateway_V1.2_Generic.csv) | 5 | 0 | 0 |
| [COM_Atmoce_MC100_MC100-T_Generic.csv](../production/Atmoce/MC100_MC100-T/WebdynSunPM/COM_Atmoce_MC100_MC100-T_Generic.csv) | 5 | 0 | 0 |
| [MET_CarloGavazzi_EM11x_ET11x_Generic.csv](../production/CarloGavazzi/EM11x_ET11x/WebdynSunPM/MET_CarloGavazzi_EM11x_ET11x_Generic.csv) | 4 | 0 | 0 |
| [MET_CarloGavazzi_EM24_EM300_Generic.csv](../production/CarloGavazzi/EM24_EM300/WebdynSunPM/MET_CarloGavazzi_EM24_EM300_Generic.csv) | 11 | 0 | 0 |
| [MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv](../production/CarloGavazzi/EM3xx_ET3xx/WebdynSunPM/MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv) | 4 | 0 | 0 |
| [MET_CarloGavazzi_EM530_EM540_Generic.csv](../production/CarloGavazzi/EM530_EM540/WebdynSunPM/MET_CarloGavazzi_EM530_EM540_Generic.csv) | 11 | 0 | 0 |
| [MET_CarloGavazzi_WM20_Generic.csv](../production/CarloGavazzi/WM20/WebdynSunPM/MET_CarloGavazzi_WM20_Generic.csv) | 9 | 0 | 0 |
| [INV_Delta_1043_Ur_Generic.csv](../production/Delta/1043_Ur/WebdynSunPM/INV_Delta_1043_Ur_Generic.csv) | 6 | 0 | 0 |
| [INV_Delta_2962CASTELSOLTISNERATPM_Delta_Generic.csv](../production/Delta/2962CASTELSOLTISNERATPM_Delta/WebdynSunPM/INV_Delta_2962CASTELSOLTISNERATPM_Delta_Generic.csv) | 6 | 0 | 0 |
| [INV_Delta_6409FORSANS_SunSpec_Generic.csv](../production/Delta/6409FORSANS_SunSpec/WebdynSunPM/INV_Delta_6409FORSANS_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Delta_866LABATJ173PM_Delta_Generic.csv](../production/Delta/866LABATJ173PM_Delta/WebdynSunPM/INV_Delta_866LABATJ173PM_Delta_Generic.csv) | 6 | 0 | 0 |
| [INV_Delta_MARKET_SunSpec_Generic.csv](../production/Delta/MARKET_SunSpec/WebdynSunPM/INV_Delta_MARKET_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Delta_MODBUS_DELTA_Generic.csv](../production/Delta/MODBUS_DELTA/WebdynSunPM/INV_Delta_MODBUS_DELTA_Generic.csv) | 6 | 0 | 0 |
| [INV_Delta_Sunspec_Generic.csv](../production/Delta/Sunspec/WebdynSunPM/INV_Delta_Sunspec_Generic.csv) | 6 | 0 | 0 |
| [INV_Delta_SunSpec_Inverter_Generic.csv](../production/Delta/SunSpec_Inverter/WebdynSunPM/INV_Delta_SunSpec_Inverter_Generic.csv) | 6 | 0 | 0 |
| [BAT_Dyness_DH_Series_Generic.csv](../production/Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) | 0 | 0 | 1 |
| [INV_Efacec_PV250HE_PV375HE_Generic.csv](../production/Efacec/PV250HE_PV375HE/WebdynSunPM/INV_Efacec_PV250HE_PV375HE_Generic.csv) | 0 | 53 | 0 |
| [MET_Eflex4u_OTMETRIC_EFLEX4U_Generic.csv](../production/Eflex4u/OTMETRIC_EFLEX4U/WebdynSunPM/MET_Eflex4u_OTMETRIC_EFLEX4U_Generic.csv) | 145 | 0 | 0 |
| [MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv](../production/Emu/EMUELECTRONIC_EMUPROFESSIONAL/WebdynSunPM/MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv) | 60 | 0 | 0 |
| [MET_Emu_PROFESIONNAL-II_Generic.csv](../production/Emu/PROFESIONNAL-II/WebdynSunPM/MET_Emu_PROFESIONNAL-II_Generic.csv) | 164 | 0 | 0 |
| [BAT_FoxESS_G_MAX_Generic.csv](../production/FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv) | 0 | 5 | 3 |
| [INV_FoxESS_P3_H3_Pro_Generic.csv](../production/FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) | 0 | 25 | 0 |
| [INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv](../production/FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) | 1 | 0 | 0 |
| [INV_Fronius_ECO_Series_Generic.csv](../production/Fronius/ECO_Series/WebdynSunPM/INV_Fronius_ECO_Series_Generic.csv) | 6 | 0 | 0 |
| [INV_Fronius_Symo_Primo_Gen24_Generic.csv](../production/Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | 18 | 0 | 0 |
| [INV_Fronius_Tauro_ECO_Generic.csv](../production/Fronius/Tauro_ECO/WebdynSunPM/INV_Fronius_Tauro_ECO_Generic.csv) | 12 | 0 | 0 |
| [INV_Fronius_Tauro_Inverter_Generic.csv](../production/Fronius/Tauro_Inverter/WebdynSunPM/INV_Fronius_Tauro_Inverter_Generic.csv) | 6 | 0 | 0 |
| [INV_Fronius_Verto_Inverter_Generic.csv](../production/Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | 6 | 0 | 0 |
| [OTH_Fronius_Argeno_Register_Generic.csv](../production/Fronius/Argeno_Register/WebdynSunPM/OTH_Fronius_Argeno_Register_Generic.csv) | 44 | 0 | 0 |
| [INV_GoodWe_ES_EM_Generic.csv](../production/GoodWe/ES_EM/WebdynSunPM/INV_GoodWe_ES_EM_Generic.csv) | 1 | 0 | 0 |
| [INV_GoodWe_ET_EH_Generic.csv](../production/GoodWe/ET_EH/WebdynSunPM/INV_GoodWe_ET_EH_Generic.csv) | 12 | 0 | 0 |
| [INV_Greenheiss_GH-I_Style_Generic.csv](../production/Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv) | 2 | 0 | 0 |
| [INV_Greenheiss_GH-IT_3-4-9M_Generic.csv](../production/Greenheiss/GH-IT_3-4-9M/WebdynSunPM/INV_Greenheiss_GH-IT_3-4-9M_Generic.csv) | 3 | 0 | 0 |
| [INV_Growatt_W_Growatt_Generic.csv](../production/Growatt/W_Growatt/WebdynSunPM/INV_Growatt_W_Growatt_Generic.csv) | 0 | 2 | 0 |
| [COM_Hoymiles_GENERIC_Generic.csv](../production/Hoymiles/GENERIC/WebdynSunPM/COM_Hoymiles_GENERIC_Generic.csv) | 2 | 0 | 0 |
| [INV_Hoymiles_MICRO_Generic.csv](../production/Hoymiles/MICRO/WebdynSunPM/INV_Hoymiles_MICRO_Generic.csv) | 2 | 0 | 0 |
| [COM_Huawei_SL3000_Generic.csv](../production/Huawei/SL3000/WebdynSunPM/COM_Huawei_SL3000_Generic.csv) | 1 | 0 | 0 |
| [INV_Huawei_364233-A_Generic.csv](../production/Huawei/364233-A/WebdynSunPM/INV_Huawei_364233-A_Generic.csv) | 0 | 3 | 0 |
| [INV_Huawei_364233-A_noBF_Generic.csv](../production/Huawei/364233-A_noBF/WebdynSunPM/INV_Huawei_364233-A_noBF_Generic.csv) | 0 | 3 | 0 |
| [INV_Huawei_81012141820_Generic.csv](../production/Huawei/81012141820/WebdynSunPM/INV_Huawei_81012141820_Generic.csv) | 0 | 4 | 0 |
| [INV_Huawei_Modbus_364233-A_Generic.csv](../production/Huawei/Modbus_364233-A/WebdynSunPM/INV_Huawei_Modbus_364233-A_Generic.csv) | 0 | 3 | 0 |
| [INV_Huawei_MODBUS_60-HV_Generic.csv](../production/Huawei/MODBUS_60-HV/WebdynSunPM/INV_Huawei_MODBUS_60-HV_Generic.csv) | 0 | 4 | 0 |
| [INV_Huawei_MODBUS_81012141820_Generic.csv](../production/Huawei/MODBUS_81012141820/WebdynSunPM/INV_Huawei_MODBUS_81012141820_Generic.csv) | 0 | 4 | 0 |
| [INV_Huawei_SmartLogger_Generic.csv](../production/Huawei/SmartLogger/WebdynSunPM/INV_Huawei_SmartLogger_Generic.csv) | 7 | 0 | 0 |
| [INV_Huawei_SUN2000_Generic.csv](../production/Huawei/SUN2000/WebdynSunPM/INV_Huawei_SUN2000_Generic.csv) | 0 | 15 | 0 |
| [MET_Huawei_Power_Generic.csv](../production/Huawei/Power/WebdynSunPM/MET_Huawei_Power_Generic.csv) | 6 | 0 | 0 |
| [OTH_Huawei_60-HV_Generic.csv](../production/Huawei/60-HV/WebdynSunPM/OTH_Huawei_60-HV_Generic.csv) | 0 | 4 | 0 |
| [INV_Hyxi_100-120K_Generic.csv](../production/Hyxi/100-120K/WebdynSunPM/INV_Hyxi_100-120K_Generic.csv) | 1 | 0 | 0 |
| [INV_Hyxi_8-50K_Generic.csv](../production/Hyxi/8-50K/WebdynSunPM/INV_Hyxi_8-50K_Generic.csv) | 1 | 0 | 0 |
| [INV_Ingeteam_Modbus_PowerBlock_Generic.csv](../production/Ingeteam/Modbus_PowerBlock/WebdynSunPM/INV_Ingeteam_Modbus_PowerBlock_Generic.csv) | 0 | 1 | 0 |
| [OTH_Ingeteam_MODBUS_INGETEAM_Generic.csv](../production/Ingeteam/MODBUS_INGETEAM/WebdynSunPM/OTH_Ingeteam_MODBUS_INGETEAM_Generic.csv) | 0 | 8 | 0 |
| [MET_Janitza_UMG604PRO_COMPLET_Generic.csv](../production/Janitza/UMG604PRO_COMPLET/WebdynSunPM/MET_Janitza_UMG604PRO_COMPLET_Generic.csv) | 16 | 0 | 0 |
| [INV_Kaco_95308-LOGNON_SunSpec_Generic.csv](../production/Kaco/95308-LOGNON_SunSpec/WebdynSunPM/INV_Kaco_95308-LOGNON_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_97636-CARTOUX_SunSpec_Generic.csv](../production/Kaco/97636-CARTOUX_SunSpec/WebdynSunPM/INV_Kaco_97636-CARTOUX_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_blueplanet_100_Generic.csv](../production/Kaco/blueplanet_100/WebdynSunPM/INV_Kaco_blueplanet_100_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_blueplanet_125_Generic.csv](../production/Kaco/blueplanet_125/WebdynSunPM/INV_Kaco_blueplanet_125_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_blueplanet_15.0_Generic.csv](../production/Kaco/blueplanet_15.0/WebdynSunPM/INV_Kaco_blueplanet_15.0_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_blueplanet_50.0_Generic.csv](../production/Kaco/blueplanet_50.0/WebdynSunPM/INV_Kaco_blueplanet_50.0_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_CHAZE_SunSpec_Generic.csv](../production/Kaco/CHAZE_SunSpec/WebdynSunPM/INV_Kaco_CHAZE_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_CHRISTIAENS_SunSpec_Generic.csv](../production/Kaco/CHRISTIAENS_SunSpec/WebdynSunPM/INV_Kaco_CHRISTIAENS_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_GOUSSARD_SunSpec_Generic.csv](../production/Kaco/GOUSSARD_SunSpec/WebdynSunPM/INV_Kaco_GOUSSARD_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_MOURLON_SunSpec_Generic.csv](../production/Kaco/MOURLON_SunSpec/WebdynSunPM/INV_Kaco_MOURLON_SunSpec_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_Powador_60.0_Generic.csv](../production/Kaco/Powador_60.0/WebdynSunPM/INV_Kaco_Powador_60.0_Generic.csv) | 6 | 0 | 0 |
| [INV_Kaco_SunSpec_inverter_Generic.csv](../production/Kaco/SunSpec_inverter/WebdynSunPM/INV_Kaco_SunSpec_inverter_Generic.csv) | 6 | 0 | 0 |
| [MET_Lettel_MAP4_345M_Generic.csv](../production/Lettel/MAP4_345M/WebdynSunPM/MET_Lettel_MAP4_345M_Generic.csv) | 1 | 0 | 0 |
| [MET_Lettel_MCX4-34_Generic.csv](../production/Lettel/MCX4-34/WebdynSunPM/MET_Lettel_MCX4-34_Generic.csv) | 37 | 0 | 0 |
| [MET_Lettel_MCX4_34V_Generic.csv](../production/Lettel/MCX4_34V/WebdynSunPM/MET_Lettel_MCX4_34V_Generic.csv) | 37 | 0 | 0 |
| [MET_Lettel_W_Lettel_Generic.csv](../production/Lettel/W_Lettel/WebdynSunPM/MET_Lettel_W_Lettel_Generic.csv) | 37 | 0 | 0 |
| [OTH_Monichek_CombinerBox_Generic.csv](../production/Monichek/CombinerBox/WebdynSunPM/OTH_Monichek_CombinerBox_Generic.csv) | 0 | 4 | 0 |
| [MET_Polier_MTROGMOD_Generic.csv](../production/Polier/MTROGMOD/WebdynSunPM/MET_Polier_MTROGMOD_Generic.csv) | 40 | 0 | 0 |
| [INV_Refusol_GENERIC_Generic.csv](../production/Refusol/Generic/WebdynSunPM/INV_Refusol_GENERIC_Generic.csv) | 11 | 0 | 0 |
| [OTH_Refusol_REFU-Modbus_Protocol_Generic.csv](../production/Refusol/REFU-Modbus_Protocol/WebdynSunPM/OTH_Refusol_REFU-Modbus_Protocol_Generic.csv) | 1 | 0 | 0 |
| [MET_Saci_MDL3-MID_M1DL3T-MID_Generic.csv](../production/Saci/MDL3-MID_M1DL3T-MID/WebdynSunPM/MET_Saci_MDL3-MID_M1DL3T-MID_Generic.csv) | 2 | 0 | 0 |
| [MET_Schneider_Generic_Generic.csv](../production/Schneider/Generic/WebdynSunPM/MET_Schneider_Generic_Generic.csv) | 33 | 0 | 0 |
| [MET_Schneider_IEM2050_Generic.csv](../production/Schneider/IEM2050/WebdynSunPM/MET_Schneider_IEM2050_Generic.csv) | 19 | 0 | 0 |
| [MET_Schneider_iEM3400_3500_Generic.csv](../production/Schneider/iEM3400_3500/WebdynSunPM/MET_Schneider_iEM3400_3500_Generic.csv) | 30 | 0 | 0 |
| [MET_Schneider_PM5xxx_Series_Generic.csv](../production/Schneider/PM5xxx_Series/WebdynSunPM/MET_Schneider_PM5xxx_Series_Generic.csv) | 51 | 0 | 0 |
| [MET_Schneider_PM820_SERM_Generic.csv](../production/Schneider/PM820_SERM/WebdynSunPM/MET_Schneider_PM820_SERM_Generic.csv) | 4 | 0 | 0 |
| [MET_Schneider_PMC_Generic.csv](../production/Schneider/PMC/WebdynSunPM/MET_Schneider_PMC_Generic.csv) | 33 | 0 | 0 |
| [OTH_Schneider_ION9000_Modbus_Generic.csv](../production/Schneider/ION9000_Modbus/WebdynSunPM/OTH_Schneider_ION9000_Modbus_Generic.csv) | 100 | 0 | 0 |
| [OTH_Schneider_PM8000_Modbus_Generic.csv](../production/Schneider/PM8000_Modbus/WebdynSunPM/OTH_Schneider_PM8000_Modbus_Generic.csv) | 100 | 0 | 0 |
| [OTH_Schneider_SE_EVSE_Generic.csv](../production/Schneider/SE_EVSE/WebdynSunPM/OTH_Schneider_SE_EVSE_Generic.csv) | 2 | 0 | 0 |
| [INV_Siemens_GAMESA_Proteus_Generic.csv](../production/Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv) | 5 | 468 | 0 |
| [OTH_Siemens_DCMonitor_Monichek_Generic.csv](../production/Siemens/DCMonitor_Monichek/WebdynSunPM/OTH_Siemens_DCMonitor_Monichek_Generic.csv) | 0 | 4 | 0 |
| [INV_Sigenergy_Generic_Generic.csv](../production/Sigenergy/Generic/WebdynSunPM/INV_Sigenergy_Generic_Generic.csv) | 2 | 0 | 0 |
| [COM_SMA_ClusterController_Generic.csv](../production/SMA/ClusterController/WebdynSunPM/COM_SMA_ClusterController_Generic.csv) | 5 | 0 | 0 |
| [COM_SMA_ComGateway_Generic.csv](../production/SMA/ComGateway/WebdynSunPM/COM_SMA_ComGateway_Generic.csv) | 5 | 0 | 0 |
| [COM_SMA_DataManager_M_Generic.csv](../production/SMA/DataManager_M/WebdynSunPM/COM_SMA_DataManager_M_Generic.csv) | 5 | 0 | 0 |
| [INV_SMA_Generic_Generic.csv](../production/SMA/Generic/WebdynSunPM/INV_SMA_Generic_Generic.csv) | 14 | 0 | 1 |
| [INV_SMA_Sunny_Boy_Generic.csv](../production/SMA/Sunny_Boy/WebdynSunPM/INV_SMA_Sunny_Boy_Generic.csv) | 4 | 0 | 0 |
| [INV_SMA_Sunny_Central_Generic.csv](../production/SMA/SUNNY_CENTRAL/WebdynSunPM/INV_SMA_Sunny_Central_Generic.csv) | 4 | 0 | 0 |
| [INV_SMA_Sunny_Central_Storage_Generic.csv](../production/SMA/Sunny_Central_Storage/WebdynSunPM/INV_SMA_Sunny_Central_Storage_Generic.csv) | 6 | 0 | 0 |
| [INV_SMA_Sunny_Tripower_Core1_Generic.csv](../production/SMA/Sunny_Tripower_Core1/WebdynSunPM/INV_SMA_Sunny_Tripower_Core1_Generic.csv) | 4 | 0 | 0 |
| [INV_SMA_Sunny_Tripower_Core2_Generic.csv](../production/SMA/Sunny_Tripower_Core2/WebdynSunPM/INV_SMA_Sunny_Tripower_Core2_Generic.csv) | 10 | 0 | 0 |
| [INV_SMA_Sunny_Tripower_Generic.csv](../production/SMA/Sunny_Tripower/WebdynSunPM/INV_SMA_Sunny_Tripower_Generic.csv) | 24 | 0 | 2 |
| [INV_SMA_Sunny_Tripower_SHP_Generic.csv](../production/SMA/Sunny_Tripower_SHP/WebdynSunPM/INV_SMA_Sunny_Tripower_SHP_Generic.csv) | 10 | 0 | 0 |
| [INV_SMA_Sunny_Tripower_X_Generic.csv](../production/SMA/Sunny_Tripower_X/WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv) | 13 | 0 | 0 |
| [INV_SMA_SunnyIsland_Generic.csv](../production/SMA/SunnyIsland/WebdynSunPM/INV_SMA_SunnyIsland_Generic.csv) | 5 | 0 | 0 |
| [INV_SMA_Webbox_Generic.csv](../production/SMA/Webbox/WebdynSunPM/INV_SMA_Webbox_Generic.csv) | 11 | 0 | 1 |
| [MET_SMA_Energy_Generic.csv](../production/SMA/Energy/WebdynSunPM/MET_SMA_Energy_Generic.csv) | 5 | 0 | 0 |
| [MET_Socomec_Countis_E2x_Generic.csv](../production/Socomec/Countis_E2x/WebdynSunPM/MET_Socomec_Countis_E2x_Generic.csv) | 1 | 0 | 0 |
| [MET_Socomec_Countis_E5x_Generic.csv](../production/Socomec/Countis_E5x/WebdynSunPM/MET_Socomec_Countis_E5x_Generic.csv) | 1 | 0 | 0 |
| [MET_Socomec_Diris_A_Generic.csv](../production/Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv) | 1 | 0 | 0 |
| [INV_SofarSolar_GENERIC_Generic.csv](../production/SofarSolar/GENERIC/WebdynSunPM/INV_SofarSolar_GENERIC_Generic.csv) | 2 | 0 | 0 |
| [INV_SofarSolar_HYD_G3_Generic.csv](../production/SofarSolar/HYD_G3/WebdynSunPM/INV_SofarSolar_HYD_G3_Generic.csv) | 2 | 0 | 0 |
| [INV_SofarSolar_HYDG3_Generic.csv](../production/SofarSolar/HYDG3/WebdynSunPM/INV_SofarSolar_HYDG3_Generic.csv) | 2 | 0 | 0 |
| [INV_SofarSolar_Modbus_Generic.csv](../production/SofarSolar/Modbus/WebdynSunPM/INV_SofarSolar_Modbus_Generic.csv) | 10 | 0 | 0 |
| [INV_SofarSolar_SOFAR_Modbus_Generic.csv](../production/SofarSolar/SOFAR_Modbus/WebdynSunPM/INV_SofarSolar_SOFAR_Modbus_Generic.csv) | 1 | 0 | 0 |
| [INV_SolaX_EMS1000-PRO_Generic.csv](../production/SolaX/EMS1000-PRO/WebdynSunPM/INV_SolaX_EMS1000-PRO_Generic.csv) | 4 | 0 | 0 |
| [SEN_Thies_Wind_Transmitter_Generic.csv](../production/Thies/Wind_Transmitter/WebdynSunPM/SEN_Thies_Wind_Transmitter_Generic.csv) | 1 | 0 | 0 |
| [OTH_Webdyn_Sens_IO_Generic.csv](../production/Webdyn/Sens_IO/WebdynSunPM/OTH_Webdyn_Sens_IO_Generic.csv) | 0 | 50 | 0 |
