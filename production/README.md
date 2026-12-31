# Webdyn Production Definitions Library (`production/`)

[README](../README.md) · [Guide de câblage](../docs/wiring-guide.md) · [Sources](./SOURCES.md) · [Catalogue complémentaire](../catalog/README.md)

Organized by `<Manufacturer>/<Range>/` with `WebdynSunPM/` (`.csv`), `WebdynSun/` (`.ini`), and `VERSIONS.json` (deduplicated vendor source documents live in `sources/`).

Contains **1000 definition files** (`WebdynSunPM/*.csv`), **1000 `.ini` companions** (`WebdynSun/*.ini`), across **176 manufacturers**.

## Quick Lookup / Recherche rapide

- **WebdynSunPM** : importer le fichier `WebdynSunPM/<PREFIX>_<Fabricant>_<Gamme>_Generic.csv`.
- **WebdynSun Classic** : importer le compagnon `WebdynSun/<PREFIX>_<Fabricant>_<Gamme>_Generic.ini`.
- **Recherche CLI** : `deffilegen catalog search --manufacturer <Nom> --prefix <INV|MET|BAT|SEN|COM|OTH>`
- **Illustrations de câblage (1 par matériel)** : `python scripts/dev_actions.py refresh-wiring` (ou onglet *Library* dans Web Studio).

## Prefix Breakdown

| Prefix | Category | Files | Registers | Active Tags |
|---|---|---:|---:|---:|
| `BAT_` | Battery | 39 | 14,855 | 3,159 |
| `COM_` | Logger / Gateway | 51 | 11,553 | 3,059 |
| `INV_` | Inverter | 437 | 116,316 | 22,267 |
| `MET_` | Meter | 208 | 38,868 | 8,878 |
| `OTH_` | Other / IO | 163 | 39,473 | 3,128 |
| `SEN_` | Sensor | 102 | 2,242 | 487 |

## Manufacturers Inventory

| Manufacturer | Ranges | WebdynSunPM (`.csv`) | WebdynSun (`.ini`) | Registers | Active Tags |
|---|---:|---:|---:|---:|---:|
| [`ABB`](./ABB/) | 39 | 39 | 39 | 20,775 | 878 |
| [`AEberle`](./AEberle/) | 2 | 2 | 2 | 216 | 30 |
| [`APsystems`](./APsystems/) | 1 | 1 | 1 | 112 | 33 |
| [`Accuenergy`](./Accuenergy/) | 1 | 1 | 1 | 41 | 32 |
| [`Acrel`](./Acrel/) | 1 | 1 | 1 | 257 | 16 |
| [`AdvancedEnergy`](./AdvancedEnergy/) | 1 | 1 | 1 | 173 | 173 |
| [`Advantech`](./Advantech/) | 7 | 7 | 7 | 546 | 511 |
| [`Alan`](./Alan/) | 1 | 1 | 1 | 75 | 1 |
| [`Algodue`](./Algodue/) | 2 | 2 | 2 | 108 | 7 |
| [`AlphaESS`](./AlphaESS/) | 1 | 1 | 1 | 727 | 4 |
| [`AlroSolar`](./AlroSolar/) | 5 | 5 | 5 | 1,888 | 175 |
| [`Anexo`](./Anexo/) | 1 | 1 | 1 | 14 | 3 |
| [`AnswerDrives`](./AnswerDrives/) | 3 | 3 | 3 | 654 | 306 |
| [`ApogeeInstruments`](./ApogeeInstruments/) | 4 | 4 | 4 | 22 | 9 |
| [`Atersa`](./Atersa/) | 1 | 1 | 1 | 5 | 0 |
| [`Atess`](./Atess/) | 1 | 1 | 1 | 242 | 28 |
| [`Atmoce`](./Atmoce/) | 3 | 3 | 3 | 141 | 40 |
| [`Autarco`](./Autarco/) | 2 | 2 | 2 | 527 | 45 |
| [`Axun`](./Axun/) | 1 | 1 | 1 | 104 | 5 |
| [`BD`](./BD/) | 1 | 1 | 1 | 17 | 0 |
| [`Bender`](./Bender/) | 2 | 2 | 2 | 199 | 175 |
| [`Blet`](./Blet/) | 1 | 1 | 1 | 29 | 6 |
| [`BlueSun`](./BlueSun/) | 1 | 1 | 1 | 6 | 0 |
| [`Bonfiglioli`](./Bonfiglioli/) | 3 | 3 | 3 | 175 | 29 |
| [`CampbellScientific`](./CampbellScientific/) | 5 | 5 | 5 | 47 | 22 |
| [`CarloGavazzi`](./CarloGavazzi/) | 11 | 11 | 11 | 1,148 | 217 |
| [`Cefem`](./Cefem/) | 5 | 5 | 5 | 216 | 56 |
| [`ChauvinArnoux`](./ChauvinArnoux/) | 4 | 4 | 4 | 185 | 48 |
| [`Chint`](./Chint/) | 7 | 7 | 7 | 985 | 82 |
| [`Circutor`](./Circutor/) | 4 | 4 | 4 | 144 | 42 |
| [`Comet`](./Comet/) | 4 | 4 | 4 | 28 | 10 |
| [`CyberPower`](./CyberPower/) | 7 | 7 | 7 | 907 | 448 |
| [`DENT`](./DENT/) | 1 | 1 | 1 | 151 | 0 |
| [`Danfoss`](./Danfoss/) | 1 | 1 | 1 | 17 | 0 |
| [`Delta`](./Delta/) | 35 | 35 | 35 | 13,994 | 923 |
| [`DeltaOhm`](./DeltaOhm/) | 2 | 2 | 2 | 16 | 0 |
| [`Deye`](./Deye/) | 10 | 10 | 10 | 1,561 | 486 |
| [`Dyness`](./Dyness/) | 1 | 1 | 1 | 1,019 | 53 |
| [`EDMI`](./EDMI/) | 1 | 1 | 1 | 118 | 6 |
| [`EE_Elektronik`](./EE_Elektronik/) | 7 | 7 | 7 | 41 | 15 |
| [`EKO`](./EKO/) | 2 | 2 | 2 | 96 | 8 |
| [`Eastron`](./Eastron/) | 6 | 6 | 6 | 389 | 246 |
| [`EcoAdapt`](./EcoAdapt/) | 2 | 2 | 2 | 663 | 7 |
| [`EcsOptec`](./EcsOptec/) | 1 | 1 | 1 | 44 | 8 |
| [`Efacec`](./Efacec/) | 5 | 5 | 5 | 721 | 78 |
| [`Eflex4u`](./Eflex4u/) | 1 | 1 | 1 | 405 | 9 |
| [`Elsner`](./Elsner/) | 2 | 2 | 2 | 22 | 4 |
| [`Elster`](./Elster/) | 1 | 1 | 1 | 98 | 10 |
| [`Emu`](./Emu/) | 2 | 2 | 2 | 545 | 38 |
| [`Enerfox`](./Enerfox/) | 1 | 1 | 1 | 64 | 24 |
| [`Finder`](./Finder/) | 3 | 3 | 3 | 81 | 61 |
| [`FoxESS`](./FoxESS/) | 10 | 10 | 10 | 4,657 | 1,849 |
| [`Fronius`](./Fronius/) | 39 | 39 | 39 | 6,396 | 852 |
| [`Gamesa`](./Gamesa/) | 1 | 1 | 1 | 17 | 0 |
| [`Generic`](./Generic/) | 4 | 4 | 4 | 189 | 51 |
| [`GoodWe`](./GoodWe/) | 25 | 25 | 25 | 3,210 | 1,152 |
| [`Greenheiss`](./Greenheiss/) | 2 | 2 | 2 | 820 | 18 |
| [`Growatt`](./Growatt/) | 12 | 12 | 12 | 3,972 | 1,574 |
| [`Hager`](./Hager/) | 4 | 4 | 4 | 481 | 4 |
| [`Hitachi`](./Hitachi/) | 1 | 1 | 1 | 220 | 28 |
| [`Hopewind`](./Hopewind/) | 1 | 1 | 1 | 78 | 68 |
| [`Hoymiles`](./Hoymiles/) | 4 | 4 | 4 | 9,645 | 84 |
| [`Huawei`](./Huawei/) | 36 | 36 | 36 | 8,333 | 2,731 |
| [`Hukseflux`](./Hukseflux/) | 4 | 4 | 4 | 80 | 13 |
| [`Hypercharger`](./Hypercharger/) | 1 | 1 | 1 | 80 | 5 |
| [`Hyxi`](./Hyxi/) | 5 | 5 | 5 | 887 | 187 |
| [`ICPDAS`](./ICPDAS/) | 2 | 2 | 2 | 138 | 37 |
| [`IME`](./IME/) | 6 | 6 | 6 | 648 | 379 |
| [`INVT`](./INVT/) | 2 | 2 | 2 | 123 | 58 |
| [`Imesys`](./Imesys/) | 2 | 2 | 2 | 1,651 | 54 |
| [`Inaccess`](./Inaccess/) | 1 | 1 | 1 | 1,098 | 2 |
| [`Inepro`](./Inepro/) | 2 | 2 | 2 | 72 | 13 |
| [`IngenieurBuro`](./IngenieurBuro/) | 7 | 7 | 7 | 39 | 10 |
| [`Ingeteam`](./Ingeteam/) | 13 | 13 | 13 | 915 | 198 |
| [`Intelec`](./Intelec/) | 1 | 1 | 1 | 10 | 0 |
| [`Janitza`](./Janitza/) | 9 | 9 | 9 | 6,249 | 181 |
| [`Jema`](./Jema/) | 4 | 4 | 4 | 303 | 66 |
| [`KEBA`](./KEBA/) | 1 | 1 | 1 | 27 | 15 |
| [`Kaco`](./Kaco/) | 22 | 22 | 22 | 9,398 | 643 |
| [`Kamstrup`](./Kamstrup/) | 2 | 2 | 2 | 379 | 0 |
| [`Kehua`](./Kehua/) | 9 | 9 | 9 | 1,681 | 348 |
| [`Kerneli`](./Kerneli/) | 2 | 2 | 2 | 441 | 30 |
| [`KippZonen`](./KippZonen/) | 7 | 7 | 7 | 219 | 13 |
| [`Kostal`](./Kostal/) | 6 | 6 | 6 | 707 | 123 |
| [`Kstar`](./Kstar/) | 7 | 7 | 7 | 864 | 171 |
| [`LSI`](./LSI/) | 2 | 2 | 2 | 90 | 1 |
| [`Lacecal`](./Lacecal/) | 1 | 1 | 1 | 134 | 0 |
| [`Lambrecht`](./Lambrecht/) | 1 | 1 | 1 | 11 | 11 |
| [`Legrand`](./Legrand/) | 11 | 11 | 11 | 1,946 | 181 |
| [`Lettel`](./Lettel/) | 10 | 10 | 10 | 2,185 | 219 |
| [`Lovato`](./Lovato/) | 1 | 1 | 1 | 35 | 35 |
| [`Lufft`](./Lufft/) | 13 | 13 | 13 | 560 | 48 |
| [`MCI`](./MCI/) | 3 | 3 | 3 | 155 | 46 |
| [`MarsRenewable`](./MarsRenewable/) | 8 | 8 | 8 | 395 | 147 |
| [`Maximet`](./Maximet/) | 1 | 1 | 1 | 22 | 11 |
| [`Measurlogic`](./Measurlogic/) | 2 | 2 | 2 | 36 | 27 |
| [`MeierNT`](./MeierNT/) | 2 | 2 | 2 | 47 | 5 |
| [`MitsubishiElectric`](./MitsubishiElectric/) | 1 | 1 | 1 | 17 | 0 |
| [`Monichek`](./Monichek/) | 1 | 1 | 1 | 524 | 56 |
| [`Morningstar`](./Morningstar/) | 2 | 2 | 2 | 34 | 11 |
| [`Moxa`](./Moxa/) | 9 | 9 | 9 | 156 | 29 |
| [`NIBE`](./NIBE/) | 3 | 3 | 3 | 155 | 3 |
| [`Nidec`](./Nidec/) | 1 | 1 | 1 | 73 | 12 |
| [`OG`](./OG/) | 1 | 1 | 1 | 96 | 14 |
| [`ORNO`](./ORNO/) | 1 | 1 | 1 | 46 | 0 |
| [`PDL`](./PDL/) | 1 | 1 | 1 | 428 | 428 |
| [`PQPlus`](./PQPlus/) | 1 | 1 | 1 | 108 | 8 |
| [`Panasonic`](./Panasonic/) | 1 | 1 | 1 | 28 | 4 |
| [`PhoenixContact`](./PhoenixContact/) | 2 | 2 | 2 | 204 | 7 |
| [`Pixii`](./Pixii/) | 1 | 1 | 1 | 376 | 376 |
| [`Polier`](./Polier/) | 3 | 3 | 3 | 462 | 76 |
| [`PowerElectronics`](./PowerElectronics/) | 3 | 3 | 3 | 522 | 28 |
| [`RayleighInstruments`](./RayleighInstruments/) | 1 | 1 | 1 | 29 | 28 |
| [`Refusol`](./Refusol/) | 2 | 2 | 2 | 679 | 53 |
| [`Riello`](./Riello/) | 1 | 1 | 1 | 48 | 17 |
| [`Robestec`](./Robestec/) | 2 | 2 | 2 | 3,180 | 34 |
| [`SAJ`](./SAJ/) | 11 | 11 | 11 | 2,986 | 603 |
| [`SESAutomation`](./SESAutomation/) | 1 | 1 | 1 | 10 | 3 |
| [`SLEnergy`](./SLEnergy/) | 11 | 11 | 11 | 3,289 | 801 |
| [`SMA`](./SMA/) | 39 | 39 | 39 | 11,372 | 2,030 |
| [`SNEF`](./SNEF/) | 1 | 1 | 1 | 32 | 13 |
| [`SRegeltechnik`](./SRegeltechnik/) | 1 | 1 | 1 | 8 | 1 |
| [`Saci`](./Saci/) | 1 | 1 | 1 | 86 | 11 |
| [`Salgueirinha`](./Salgueirinha/) | 1 | 1 | 1 | 1,294 | 34 |
| [`Salicru`](./Salicru/) | 1 | 1 | 1 | 249 | 64 |
| [`Satcon`](./Satcon/) | 2 | 2 | 2 | 191 | 14 |
| [`Schneider`](./Schneider/) | 34 | 34 | 34 | 14,813 | 4,691 |
| [`Secure`](./Secure/) | 1 | 1 | 1 | 198 | 4 |
| [`Seven`](./Seven/) | 4 | 4 | 4 | 135 | 28 |
| [`Shelly`](./Shelly/) | 3 | 3 | 3 | 120 | 108 |
| [`Siebert`](./Siebert/) | 1 | 1 | 1 | 3 | 3 |
| [`Siel`](./Siel/) | 11 | 11 | 11 | 235 | 4 |
| [`Siemens`](./Siemens/) | 4 | 4 | 4 | 7,540 | 83 |
| [`Sigenergy`](./Sigenergy/) | 2 | 2 | 2 | 218 | 72 |
| [`Sinapsi`](./Sinapsi/) | 1 | 1 | 1 | 55 | 55 |
| [`Sineng`](./Sineng/) | 2 | 2 | 2 | 485 | 34 |
| [`Smappee`](./Smappee/) | 1 | 1 | 1 | 207 | 17 |
| [`Socomec`](./Socomec/) | 21 | 21 | 21 | 6,775 | 498 |
| [`Socorel`](./Socorel/) | 2 | 2 | 2 | 1,384 | 16 |
| [`SofarSolar`](./SofarSolar/) | 9 | 9 | 9 | 2,631 | 156 |
| [`SolaX`](./SolaX/) | 10 | 10 | 10 | 2,908 | 1,528 |
| [`SolarEdge`](./SolarEdge/) | 12 | 12 | 12 | 819 | 217 |
| [`SolarLog`](./SolarLog/) | 3 | 3 | 3 | 396 | 66 |
| [`Solis`](./Solis/) | 14 | 14 | 14 | 5,336 | 1,686 |
| [`Solplanet`](./Solplanet/) | 9 | 9 | 9 | 3,361 | 554 |
| [`StiebelEltron`](./StiebelEltron/) | 3 | 3 | 3 | 624 | 3 |
| [`SunSpec`](./SunSpec/) | 54 | 54 | 54 | 4,008 | 4,008 |
| [`Sungrow`](./Sungrow/) | 19 | 19 | 19 | 9,783 | 2,426 |
| [`Systemair`](./Systemair/) | 2 | 2 | 2 | 753 | 1 |
| [`TMEIC`](./TMEIC/) | 1 | 1 | 1 | 59 | 31 |
| [`Tata`](./Tata/) | 1 | 1 | 1 | 20 | 2 |
| [`Tbox`](./Tbox/) | 1 | 1 | 1 | 359 | 359 |
| [`Teltonika`](./Teltonika/) | 21 | 21 | 21 | 968 | 891 |
| [`Termasgard`](./Termasgard/) | 1 | 1 | 1 | 5 | 0 |
| [`Thermokon`](./Thermokon/) | 1 | 1 | 1 | 132 | 4 |
| [`Thies`](./Thies/) | 2 | 2 | 2 | 203 | 11 |
| [`Ticmaster`](./Ticmaster/) | 5 | 5 | 5 | 122 | 19 |
| [`Trackso`](./Trackso/) | 1 | 1 | 1 | 2 | 0 |
| [`Universal`](./Universal/) | 1 | 1 | 1 | 196 | 28 |
| [`Vaisala`](./Vaisala/) | 1 | 1 | 1 | 15 | 6 |
| [`Vectron`](./Vectron/) | 1 | 1 | 1 | 83 | 30 |
| [`Veris`](./Veris/) | 2 | 2 | 2 | 15 | 13 |
| [`Victron`](./Victron/) | 79 | 79 | 79 | 3,168 | 109 |
| [`Waaree`](./Waaree/) | 1 | 1 | 1 | 92 | 5 |
| [`Wago`](./Wago/) | 1 | 1 | 1 | 68 | 68 |
| [`WattNode`](./WattNode/) | 1 | 1 | 1 | 21 | 21 |
| [`Waveshare`](./Waveshare/) | 5 | 5 | 5 | 111 | 0 |
| [`Webdyn`](./Webdyn/) | 6 | 6 | 6 | 198 | 18 |
| [`Weidmuller`](./Weidmuller/) | 2 | 2 | 2 | 277 | 58 |
| [`X7`](./X7/) | 1 | 1 | 1 | 794 | 746 |
| [`YaskawaSolectria`](./YaskawaSolectria/) | 1 | 1 | 1 | 250 | 250 |
| [`Zelec`](./Zelec/) | 2 | 2 | 2 | 268 | 40 |
| [`ZeverSolar`](./ZeverSolar/) | 3 | 3 | 3 | 255 | 35 |
| [`Zigor`](./Zigor/) | 2 | 2 | 2 | 2,751 | 82 |
| [`Zucchetti`](./Zucchetti/) | 2 | 2 | 2 | 2,806 | 41 |
| [`go-e`](./go-e/) | 2 | 2 | 2 | 199 | 0 |

## Source Documents & Vendor Traceability

Official manufacturer manuals, Modbus register tables, and SunSpec PICS workbooks are archived locally under [`sources/`](../sources/) and sealed by SHA-256 digests in [`sources/MANIFEST.json`](../sources/MANIFEST.json).

- **Full traceability matrix**: [`production/SOURCES.md`](./SOURCES.md)
- **Machine-readable production catalog**: [`production/CATALOG.json`](./CATALOG.json)
- **Hardware wiring guide**: [`docs/wiring-guide.md`](../docs/wiring-guide.md)

| Manufacturer | Categories | Indexed Sources | Linked Definitions |
|---|---|:---:|:---:|
| **ABB** | Protocol | `17` | `41` |
| **AEberle** | Protocol | `4` | `0` |
| **APsystems** | Protocol | `1` | `1` |
| **Acrel** | Protocol | `1` | `1` |
| **AdvancedEnergy** | Protocol | `2` | `2` |
| **Advantech** | Protocol | `1` | `7` |
| **Algodue** | Protocol | `2` | `4` |
| **AlphaESS** | Protocol | `1` | `1` |
| **ApogeeInstruments** | Protocol | `4` | `4` |
| **Atess** | Protocol | `1` | `1` |
| **Atmoce** | Protocol | `1` | `1` |
| **Axun** | Protocol | `3` | `67` |
| **BD** | Protocol | `1` | `1` |
| **Bender** | Protocol | `2` | `2` |
| **Blet** | Protocol | `1` | `1` |
| **CampbellScientific** | Protocol | `3` | `5` |
| **CarloGavazzi** | Protocol | `11` | `11` |
| **Cefem** | Protocol | `4` | `6` |
| **Chint** | Protocol | `7` | `11` |
| **Circutor** | Protocol | `3` | `4` |
| **Comet** | Protocol | `4` | `4` |
| **CyberPower** | Protocol | `1` | `2` |
| **DENT** | Protocol | `1` | `1` |
| **Danfoss** | Protocol | `1` | `1` |
| **Delta** | Protocol | `11` | `51` |
| **DeltaOhm** | Protocol | `1` | `1` |
| **Deye** | Protocol | `3` | `7` |
| **Dyness** | Battery, Protocol | `2` | `2` |
| **EE_Elektronik** | Protocol | `7` | `7` |
| **EKO** | Protocol | `1` | `2` |
| **Eastron** | Protocol | `5` | `5` |
| **EcsOptec** | Protocol | `1` | `1` |
| **Efacec** | Protocol | `4` | `5` |
| **Eflex4u** | Protocol | `1` | `1` |
| **Elsner** | Protocol | `1` | `2` |
| **Elster** | Protocol | `1` | `1` |
| **Emu** | Protocol | `2` | `2` |
| **Enerfox** | Protocol | `1` | `1` |
| **Finder** | Protocol | `1` | `2` |
| **FoxESS** | Protocol | `14` | `16` |
| **Fronius** | Protocol | `26` | `76` |
| **GoodWe** | Protocol | `14` | `21` |
| **Greenheiss** | Protocol | `2` | `2` |
| **Growatt** | Protocol | `1` | `1` |
| **Hager** | Protocol | `1` | `3` |
| **Hoymiles** | Protocol | `1` | `3` |
| **Huawei** | Protocol | `33` | `146` |
| **Hukseflux** | Protocol | `4` | `7` |
| **Hypercharger** | Protocol | `1` | `1` |
| **Hyxi** | Protocol | `2` | `2` |
| **ICPDAS** | Protocol | `1` | `1` |
| **IME** | Protocol | `3` | `9` |
| **Inepro** | Protocol | `3` | `8` |
| **IngenieurBuro** | Protocol | `7` | `37` |
| **Ingeteam** | Protocol | `5` | `5` |
| **Janitza** | Protocol | `7` | `16` |
| **Jema** | Protocol | `2` | `2` |
| **KEBA** | Protocol | `1` | `1` |
| **Kaco** | Protocol | `6` | `12` |
| **Kamstrup** | Protocol | `1` | `2` |
| **Kehua** | Protocol | `8` | `17` |
| **Kerneli** | Protocol | `1` | `2` |
| **KippZonen** | Protocol | `9` | `26` |
| **Kostal** | Protocol | `7` | `13` |
| **Kstar** | Protocol | `3` | `4` |
| **LSI** | Protocol | `1` | `2` |
| **Lacecal** | Protocol | `1` | `1` |
| **Lambrecht** | Protocol | `1` | `1` |
| **Legrand** | Protocol | `4` | `4` |
| **Lettel** | Protocol | `11` | `23` |
| **Lovato** | Protocol | `1` | `1` |
| **Lufft** | Protocol | `2` | `13` |
| **MCI** | Protocol | `2` | `2` |
| **MarsRenewable** | Protocol | `1` | `1` |
| **Maximet** | Protocol | `1` | `1` |
| **Measurlogic** | Protocol | `2` | `4` |
| **MeierNT** | Protocol | `1` | `2` |
| **MitsubishiElectric** | Protocol | `1` | `1` |
| **Morningstar** | Protocol | `1` | `1` |
| **Moxa** | Protocol | `1` | `8` |
| **NIBE** | Protocol | `1` | `3` |
| **ORNO** | Protocol | `1` | `1` |
| **PDL** | Protocol | `1` | `1` |
| **PQPlus** | Protocol | `2` | `4` |
| **Panasonic** | Protocol | `1` | `1` |
| **PhoenixContact** | Protocol | `1` | `1` |
| **Pixii** | Protocol | `1` | `1` |
| **Polier** | Protocol | `2` | `2` |
| **RayleighInstruments** | Protocol | `1` | `1` |
| **Refusol** | Protocol | `1` | `2` |
| **SAJ** | Protocol | `6` | `9` |
| **SMA** | Protocol | `20` | `46` |
| **SRegeltechnik** | Protocol | `1` | `2` |
| **Saci** | Protocol | `1` | `1` |
| **Salicru** | Protocol | `1` | `1` |
| **Schneider** | Protocol | `20` | `35` |
| **Seven** | Protocol | `1` | `4` |
| **Shelly** | Protocol | `2` | `3` |
| **Siel** | Protocol | `1` | `2` |
| **Siemens** | Protocol | `4` | `6` |
| **Sigenergy** | Protocol | `1` | `1` |
| **Sinapsi** | Protocol | `1` | `1` |
| **Smappee** | Protocol | `1` | `1` |
| **Socomec** | Protocol | `28` | `97` |
| **SofarSolar** | Protocol | `9` | `50` |
| **SolaX** | Protocol | `4` | `7` |
| **SolarEdge** | Protocol | `3` | `6` |
| **SolarLog** | Protocol | `1` | `1` |
| **Solis** | Protocol | `5` | `9` |
| **Solplanet** | Protocol, Telemetry | `11` | `4` |
| **StiebelEltron** | Protocol | `1` | `3` |
| **SunSpec** | Protocol | `109` | `65` |
| **Sungrow** | Protocol | `8` | `8` |
| **Systemair** | Protocol | `2` | `2` |
| **Tbox** | Protocol | `1` | `1` |
| **Teltonika** | Protocol | `21` | `21` |
| **Thermokon** | Protocol | `1` | `1` |
| **Thies** | Protocol | `2` | `2` |
| **Ticmaster** | Protocol | `4` | `4` |
| **Vaisala** | Protocol | `1` | `1` |
| **Vectron** | Protocol | `1` | `1` |
| **Veris** | Protocol | `3` | `2` |
| **Victron** | Protocol | `6` | `100` |
| **Wago** | Protocol | `1` | `1` |
| **WattNode** | Protocol | `1` | `1` |
| **Waveshare** | Protocol | `9` | `11` |
| **Webdyn** | Protocol | `1` | `1` |
| **Weidmuller** | Protocol | `2` | `2` |
| **X7** | Protocol | `1` | `1` |
| **YaskawaSolectria** | Protocol | `1` | `1` |
| **Zelec** | Protocol | `2` | `2` |
| **Zigor** | Protocol | `3` | `4` |
| **go-e** | Protocol | `2` | `2` |
