# Lettel register tables

[Product sitemap](https://lettel.com/product-sitemap.xml) · [MAP4-3415 product](https://lettel.com/fr/produit/centrale-mesure-modulaire-map4-3415/)

## Read-only monitoring bundle

From the repository root, install the development dependencies and run the following command. The first run downloads nine official tables into a local cache. Omit `--fetch` to reuse them offline. The archived MAP4-3415 PDF is also required. Choose a new output path on each run.

```bash
python -m scripts.build_lettel_bundle --fetch --sources scratch/lettel/Lettel --output generated_definitions/Lettel/Lettel_monitoring.zip
```

The archive contains 21 alternative profiles. Choose **one** profile per meter, matching the table revision and installed options. Each folder contains a SunPM CSV and a Classic INI. The builder checks every signal against a simulated device before publishing. The simulation verifies encoding and decoding. Confirm readings against the meter before commissioning.

| Family | Profile choice | Limitations |
|---|---|---|
| MCX1_MCX2, MCX2, MCX4, MCX4-34, MCX2-6MOD | Match the PDF linked on the product page. Use the base profile by default. Choose `_Tariffs` only if all listed tariffs and histories are supported. | FC04 floating-point measurements from section 2.1. FC03 integer alternatives and configuration are excluded. MCX2-6MOD skips reserved 8092 and 9092. |
| MCT1-140, MCT1-1100 | Use the T suffix for tariff models. | The voltage example implies unity gain for floats. Verify power and energy units on hardware before using these readings. |
| MCT2, MCT4 | Select -T for tariff meters. Use MCT4 `_PhaseEnergy` only when phase energy is displayed. | MCT4-45 and -35 secondary readings require the CT ratio. Confirm Int and Long signedness before use. |
| MAP4-3415 | Standard read-only profile | See exclusions below. |

The MCT generators omit uncertain or overlapping addresses, including MCT1-140 010C and 0606, MCT2 0204, and MCT4 0215–0218 and 05FA–05FF. All offsets in these notes are hexadecimal.

## MAP4-3415 read-only profile

Run `python -m scripts.generate_lettel --output generated_definitions` from the repository root. Choose a fresh output root for another run. Existing profiles are preserved. Run `python -m pytest -q tests/test_lettel.py` to verify both outputs.

The generator checks the archived French PDF by SHA-256. Pages 2 and 7 establish FC03, unshifted hexadecimal offsets and byte order. Pages 8–17 yield 445 measurements in 33 Classic requests. The profile omits setup, packed events, abbreviated harmonics, conflicting history blocks, the malformed unit at 0140 and missing scale at 0309. It has not been tested on hardware.

## Source inventory

Of 389 French product pages in the sitemap, 41 linked to 24 distinct downloads with Modbus in the filename. The other pages need further review before excluding any device. The separate M-Bus file is listed for identification only.

The table records distinct downloads verified on 2026-12-29. A matching file hash establishes document identity only. Shared manuals require model-specific checks before using a profile. M-Bus and Modbus are distinct protocols.

| Official file | SHA-256 | Archive match | Linked product pages |
|---|---|---|---|
| [mae_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2021/11/mae_table_modbus_fr.pdf) | `3c99b7050f25226081be93d90e019467e23f305d0d870018421d345931184da5` | Pending review | [centrale-mesure-mae-96o](https://lettel.com/fr/produit/centrale-mesure-mae-96o/) |
| [map4-3415_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2021/11/map4-3415_table_modbus_fr.pdf) | `6d8c47c652e2f7c8668d312b44d826703fce15edb10a92c4ee73580e73f93c82` | sources/Lettel/map4-3415_table_modbus_fr.pdf | [centrale-mesure-modulaire-map4-3415](https://lettel.com/fr/produit/centrale-mesure-modulaire-map4-3415/) |
| [mct1-1100_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2021/11/mct1-1100_table_modbus_fr.pdf) | `e8abd0c81a9975c1a8c60ed98754c9b8d0a8b0f3f02a5cc14e29979399024d79` | Pending review | [compteur-electricite-monophase-mct1-1100](https://lettel.com/fr/produit/compteur-electricite-monophase-mct1-1100/) |
| [mct1-140_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2021/11/mct1-140_table_modbus_fr.pdf) | `ad6045ed82090e3dcab75b9789a389c8ac8f412a50b307bbbe8b1c49b9ce02fb` | Pending review | [compteur-energie-mct1-140](https://lettel.com/fr/produit/compteur-energie-mct1-140/) |
| [mct2_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2021/11/mct2_table_modbus_fr.pdf) | `03a5d685d4f878980ce6bc5f87aa3ca592fcf4a34ca8a6205b0bf745600b4604` | Pending review | [compteur-kwh-mct2-163m](https://lettel.com/fr/produit/compteur-kwh-mct2-163m/), [compteur-monophase-mct2-1100](https://lettel.com/fr/produit/compteur-monophase-mct2-1100/) |
| [mae1_table_modbus_en.pdf](https://lettel.com/wp-content/uploads/2022/01/mae1_table_modbus_en.pdf) | `ae33ee33ee38a3e2069cb26bbffbf1144fca5ab263522b7ac5bcc839dfea7d7d` | Pending review | [centrale-mesure-mae1](https://lettel.com/fr/produit/centrale-mesure-mae1/) |
| [enerclip-msc_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2022/02/enerclip-msc_table_modbus_fr.pdf) | `3ca0c02c4e190124708739a1ce4fb3d5ed7ee4f8e336c472c7a421ffc153c854` | Pending review | [module-mesure-enerclip-msc-n1](https://lettel.com/fr/produit/module-mesure-enerclip-msc-n1/), [module-mesure-enerclip-msc-n2](https://lettel.com/fr/produit/module-mesure-enerclip-msc-n2/) |
| [map4-dc1_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2022/04/map4-dc1_table_modbus_fr.pdf) | `81196418c44efafdbc4c4c3fefd103db9e3d2f9edd28324c78b296e47619cd26` | Pending review | [centrale-courant-continu-map4-dc1](https://lettel.com/fr/produit/centrale-courant-continu-map4-dc1/) |
| [map4-dc9_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2022/04/map4-dc9_table_modbus_fr.pdf) | `541fcf82684aa83742b60451b27c5865830f94e8731bd5909f07a6cf3780eb90` | Pending review | [compteur-courant-continu-map4-dc9](https://lettel.com/fr/produit/compteur-courant-continu-map4-dc9/) |
| [mae-96x_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2022/09/mae-96x_table_modbus_fr.pdf) | `771a45983f0b7c845c67369c109c8daadd3c509ecdae7b5eddb1fbd43b34f113` | Pending review | [centrale-mesure-rogowski-mae-96v](https://lettel.com/fr/produit/centrale-mesure-rogowski-mae-96v/) |
| [mct4_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2023/03/mct4_table_modbus_fr.pdf) | `8c6e594be441d3c7e4375ea7b9bf6183bb79c2b77a011188dbf9607c809a5016` | Pending review | [compteur-energie-mct4-4100](https://lettel.com/fr/produit/compteur-energie-mct4-4100/), [compteur-kwh-mct4-45](https://lettel.com/fr/produit/compteur-kwh-mct4-45/), [compteur-mid-mct4-463m](https://lettel.com/fr/produit/compteur-mid-mct4-463m/) |
| [mcx2_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2023/06/mcx2_table_modbus_fr.pdf) | `b8467c4bd2a7400d5e523e3530c88e4916b5bd4e112995915a228db71a19991a` | Pending review | [compteur-mid-monophase-mcx2-1100mt](https://lettel.com/fr/produit/compteur-mid-monophase-mcx2-1100mt/), [sous-compteur-monophase-mcx2-1vt](https://lettel.com/fr/produit/sous-compteur-monophase-mcx2-1vt/) |
| [mep-1_table_modbus_en.pdf](https://lettel.com/wp-content/uploads/2023/11/mep-1_table_modbus_en.pdf) | `13db1b42100c8444a861f04b8784a05006d6b44779e2c60924d51e7e1dbf173e` | Pending review | [analyseur-triphase-portable-mep-1](https://lettel.com/fr/produit/analyseur-triphase-portable-mep-1/) |
| [mcx4-34_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2023/12/mcx4-34_table_modbus_fr.pdf) | `3102df81d7b0554086c64098ba143aaf39fcae0fe39c784c549e3f47378a262d` | Pending review | [compteur-electrique-ethernet-rogowski-mcx4-34](https://lettel.com/fr/produit/compteur-electrique-ethernet-rogowski-mcx4-34/), [compteur-triphase-mid-mcx4-34100mt](https://lettel.com/fr/produit/compteur-triphase-mid-mcx4-34100mt/) |
| [enerclip-msc-m4_modbus_protocol_en.pdf](https://lettel.com/wp-content/uploads/2024/03/enerclip-msc-m4_modbus_protocol_en.pdf) | `681de8fc978cd06b6d9a83ce056ca4f579246cb74b9867c14270c28d95e3e298` | Pending review | [module-mesure-energie-msc-m4](https://lettel.com/fr/produit/module-mesure-energie-msc-m4/) |
| [map4-34rj_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2024/05/map4-34rj_table_modbus_fr.pdf) | `dc4b0ea9dbddd557e9ca7d7e2d3dfac211c1647e56fb18f4c76136065d4fc932` | Pending review | [centrale-multi-entrees-map4-34rj](https://lettel.com/fr/produit/centrale-multi-entrees-map4-34rj/) |
| [mae-72x_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2024/09/mae-72x_table_modbus_fr.pdf) | `f174939a95eb4464b96a03646c3900a31afabc1135a596f39cecff1ceeb62ecb` | Pending review | [analyseur-circuit-electrique-mae-72](https://lettel.com/fr/produit/analyseur-circuit-electrique-mae-72/) |
| [map4-34rj-tcp_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2024/09/map4-34rj-tcp_modbus_fr.pdf) | `a2eb633d0184f038549c4f4d9ff2fe4d4f7f75cb13a2eceb94888d77da6f8bbb` | Pending review | [centrale-de-mesure-ethernet-map4-34rj-tcp](https://lettel.com/fr/produit/centrale-de-mesure-ethernet-map4-34rj-tcp/) |
| [mad_modbus_protocol_en.pdf](https://lettel.com/wp-content/uploads/2025/04/mad_modbus_protocol_en.pdf) | `38bf2782ff64e59835c764cc34b812b54aff9c1d45f6387b2c9a3305f4ec5756` | Pending review | [centrale-mesure-disjoncteur-mad-63-250a](https://lettel.com/fr/produit/centrale-mesure-disjoncteur-mad-63-250a/), [centrale-mesure-sur-disjoncteur-mad-400a-630a](https://lettel.com/fr/produit/centrale-mesure-sur-disjoncteur-mad-400a-630a/) |
| [MAE96-4RJ_table_modbus.pdf](https://lettel.com/wp-content/uploads/2026/03/MAE96-4RJ_table_modbus.pdf) | `63e63d7d4ce24e77208b8e0fa283aaf56521bd2ed26e4b69535d7196c711935a` | Pending review | [compteur-multi-circuits-mae96-4rj](https://lettel.com/fr/produit/compteur-multi-circuits-mae96-4rj/) |
| [MAP6_Table_Modbus-FR.pdf](https://lettel.com/wp-content/uploads/2026/03/MAP6_Table_Modbus-FR.pdf) | `1f6a6bd114d457eb624ccf8d96d5bcdc0f72f69dce176560d8b1d555dbae43bb` | Pending review | [centrale-multi-circuits-map6-8rj](https://lettel.com/fr/produit/centrale-multi-circuits-map6-8rj/) |
| [MCX1_MCX2_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2026/03/MCX1_MCX2_table_modbus_fr.pdf) | `eb63a0cff6a6532ad70ef23b8005efe4bb4a4023c7c8d701851d85722ccccf64` | Pending review | [compteur-modbus-mcx1-10x](https://lettel.com/fr/produit/compteur-modbus-mcx1-10x/), [compteur-modbus-mcx2-10x](https://lettel.com/fr/produit/compteur-modbus-mcx2-10x/), [compteur-modbus-tc-mcx2-10xct](https://lettel.com/fr/produit/compteur-modbus-tc-mcx2-10xct/) |
| [MCX2-6MOD_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2026/03/MCX2-6MOD_table_modbus_fr.pdf) | `9e1a1dec200e9a29752b619ea0cadb848f7a1979d2d7f80f17510a34ae5bd0e1` | Pending review | [compteur-multi-circuits-mcx2-6mod](https://lettel.com/fr/produit/compteur-multi-circuits-mcx2-6mod/), [compteur-rt2012-re2020-mcx2-6w](https://lettel.com/fr/produit/compteur-rt2012-re2020-mcx2-6w/) |
| [MCX4_table_modbus_fr.pdf](https://lettel.com/wp-content/uploads/2026/03/MCX4_table_modbus_fr.pdf) | `ed17654d1843ba727e75019dd5e5f479e8dcd0d018d89afbe292e9822bc2526a` | Pending review | [compteur-mid-tri-tc-mcx4-32xct](https://lettel.com/fr/produit/compteur-mid-tri-tc-mcx4-32xct/), [compteur-modbus-direct-mcx4-30x](https://lettel.com/fr/produit/compteur-modbus-direct-mcx4-30x/), [compteur-modbus-mcx4-30xct-400v](https://lettel.com/fr/produit/compteur-modbus-mcx4-30xct-400v/), [compteur-modbus-tc-mcx4-30xct](https://lettel.com/fr/produit/compteur-modbus-tc-mcx4-30xct/), [compteur-modbus-tcpip-mcx4-37](https://lettel.com/fr/produit/compteur-modbus-tcpip-mcx4-37/), [compteur-modbus-tcpip-mcx4-37xct](https://lettel.com/fr/produit/compteur-modbus-tcpip-mcx4-37xct/), [compteur-rogowski-mcx4-30xct-rc](https://lettel.com/fr/produit/compteur-rogowski-mcx4-30xct-rc/), [compteur-wifi-mcx4-32x](https://lettel.com/fr/produit/compteur-wifi-mcx4-32x/) |
| [Table_echange_Mbus_MCX1-110-M.pdf](https://lettel.com/wp-content/uploads/2026/10/Table_echange_Mbus_MCX1-110-M.pdf) | `ac014730e3c739580ffb6685cdf3e2dafd200197a9f5183e9212d764719fc08c` | Pending review | [compteur-mbus-mcx1-11x](https://lettel.com/fr/produit/compteur-mbus-mcx1-11x/) |
