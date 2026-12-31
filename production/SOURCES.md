# Production Sources & Definition Traceability Matrix (`production/SOURCES.md`)

This matrix links every indexed manufacturer specification in [`sources/`](../sources/) to its generated WebdynSunPM definition files under [`production/`](./).

---

## Engineering Ground-Truth Principles

Every production definition follows the five Apollo quality standards:
1. **Exact Addressing**: Verified 0-based / 1-based / SunSpec 40001+ register mapping within `0..65535`.
2. **Encoding & Data Types**: Faithful mapping of `U8`/`I8`/`U16`/`I16`/`U32`/`I32`/`U64`/`I64`/`F32`/`F64`/`BITS`/`STRING`/`RAW`.
3. **Word Order & Scaling**: Documented Big-Endian / swap suffixes and finite scaling coefficients.
4. **Standard Function & Action Codes**: Modbus `FC 01/02/03/04` and Webdyn operational actions (`0, 1, 2, 4, 8, 9, 10`).
5. **Apollo 5-Pillar Compliance**: 11 semicolon-delimited columns, strict UTF-8 without BOM, CRLF endings, sequential indices `1..N`, and unique canonical SunPM tags.

---

## ABB
- **Standard Protocol**: Modbus RTU / TCP / SunSpec (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600, 19200 bps | 8 data bits, None/Even parity, 1 stop bit
- **Addressing & Endianness**: 0-based and SunSpec 40001+ offset | Word Order: Big-Endian / SunSpec Float32
- **Indexed Documents**: `17` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ABB-001` | Protocol | **2CMC485003M0201_Ctemp_en_B23_B24_User_Manual** | [2CMC485003M0201_Ctemp_en_B23_B24_User_Manual.pdf](../sources/ABB/2CMC485003M0201_Ctemp_en_B23_B24_User_Manual.pdf) | `PDF` | [`MET_ABB_B21_B23_B24_Generic.csv`](./ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv) | `02d9207cf9a154e5...` |
| `SRC-ABB-002` | Protocol | **ABB_ACS580_Firmware_Manual** | [ABB_ACS580_Firmware_Manual.pdf](../sources/ABB/ABB_ACS580_Firmware_Manual.pdf) | `PDF` | [`OTH_ABB_ACS580_Drive_Generic.csv`](./ABB/ACS580_Drive/WebdynSunPM/OTH_ABB_ACS580_Drive_Generic.csv) | `8d1b3a25cac85e7d...` |
| `SRC-ABB-003` | Protocol | **ABB_TRIO-50.0-TM-OUTD_SunSpec_RTU_PICS** | [ABB_TRIO-50.0-TM-OUTD_SunSpec_RTU_PICS.xlsx](../sources/ABB/ABB_TRIO-50.0-TM-OUTD_SunSpec_RTU_PICS.xlsx) | `XLSX` | [`INV_ABB_TRIO_50_Generic.csv`](./ABB/TRIO_50/WebdynSunPM/INV_ABB_TRIO_50_Generic.csv)<br>[`INV_ABB_TRIO_50_SunSpec.csv`](./ABB/TRIO_50_SunSpec/WebdynSunPM/INV_ABB_TRIO_50_SunSpec.csv) | `fddd40aa431d3370...` |
| `SRC-ABB-004` | Protocol | **ABB_Terra_AC_Charger_ModbusCommunication_v1.7** | [ABB_Terra_AC_Charger_ModbusCommunication_v1.7.pdf](../sources/ABB/ABB_Terra_AC_Charger_ModbusCommunication_v1.7.pdf) | `PDF` | [`OTH_ABB_Terra_AC_Charger_Generic.csv`](./ABB/Terra_AC_Charger/WebdynSunPM/OTH_ABB_Terra_AC_Charger_Generic.csv) | `2c149197516379c1...` |
| `SRC-ABB-005` | Protocol | **FIMER_VSN800_Quick Installation Guide_EN_RevD** | [FIMER_VSN800_Quick Installation Guide_EN_RevD.pdf](../sources/ABB/FIMER_VSN800_Quick%20Installation%20Guide_EN_RevD.pdf) | `PDF` | *Manufacturer reference* | `11ed0246ed885853...` |
| `SRC-ABB-006` | Protocol | **M4M 20_User_Manual** | [M4M 20_User_Manual.pdf](../sources/ABB/M4M%2020_User_Manual.pdf) | `PDF` | [`MET_ABB_M4M_Generic.csv`](./ABB/M4M/WebdynSunPM/MET_ABB_M4M_Generic.csv) | `2bf10b6ca27395ef...` |
| `SRC-ABB-007` | Protocol | **M4M Modbus map - v.1.3N** | [M4M Modbus map - v.1.3N.xlsx](../sources/ABB/M4M%20Modbus%20map%20-%20v.1.3N.xlsx) | `XLSX` | [`MET_ABB_M4M_Generic.csv`](./ABB/M4M/WebdynSunPM/MET_ABB_M4M_Generic.csv) | `3899f94a7084243d...` |
| `SRC-ABB-008` | Protocol | **Modbus mapping Meter ABB B21** | [Modbus mapping Meter ABB B21.xlsx](../sources/ABB/Modbus%20mapping%20Meter%20ABB%20B21.xlsx) | `XLSX` | [`MET_ABB_B21_B23_B24_Generic.csv`](./ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv) | `b56393e2bb1df42f...` |
| `SRC-ABB-009` | Protocol | **Modbus_RTU_register_map_for_TRIO-20.0(27.6)-TL-OUTD_Revision_1.6** | [Modbus_RTU_register_map_for_TRIO-20.0(27.6)-TL-OUTD_Revision_1.6.pdf](../sources/ABB/Modbus_RTU_register_map_for_TRIO-20.0%2827.6%29-TL-OUTD_Revision_1.6.pdf) | `PDF` | [`INV_ABB_TRIO_50_Generic.csv`](./ABB/TRIO_50/WebdynSunPM/INV_ABB_TRIO_50_Generic.csv) | `47cba6ba9de6469b...` |
| `SRC-ABB-010` | Protocol | **Modbus_RTU_register_map_for_TRIO-50 0_60 0_Revision_3 1** | [Modbus_RTU_register_map_for_TRIO-50 0_60 0_Revision_3 1.pdf](../sources/ABB/Modbus_RTU_register_map_for_TRIO-50%200_60%200_Revision_3%201.pdf) | `PDF` | [`INV_ABB_TRIO_50_Generic.csv`](./ABB/TRIO_50/WebdynSunPM/INV_ABB_TRIO_50_Generic.csv) | `f7b3ed83d41d10a0...` |
| `SRC-ABB-011` | Protocol | **PVS800-57B - Manuel firmware(table modbus)** | [PVS800-57B - Manuel firmware(table modbus).pdf](../sources/ABB/PVS800-57B%20-%20Manuel%20firmware%28table%20modbus%29.pdf) | `PDF` | [`INV_ABB_PVS800_Generic.csv`](./ABB/PVS800/WebdynSunPM/INV_ABB_PVS800_Generic.csv) | `46924a54d5b52325...` |
| `SRC-ABB-012` | Protocol | **SUNSPEC_PVS-100_120_PICS_Rev_005** | [SUNSPEC_PVS-100_120_PICS_Rev_005.xlsx](../sources/ABB/SUNSPEC_PVS-100_120_PICS_Rev_005.xlsx) | `XLSX` | [`INV_ABB_PVS-10_12.5_Generic.csv`](./ABB/PVS-10_12.5/WebdynSunPM/INV_ABB_PVS-10_12.5_Generic.csv)<br>[`INV_ABB_PVS-175_Generic.csv`](./ABB/PVS-175/WebdynSunPM/INV_ABB_PVS-175_Generic.csv)<br>[`INV_ABB_PVS-30-TL_Generic.csv`](./ABB/PVS-30-TL/WebdynSunPM/INV_ABB_PVS-30-TL_Generic.csv)<br>[`INV_ABB_PVS100_120_Generic.csv`](./ABB/PVS100_120/WebdynSunPM/INV_ABB_PVS100_120_Generic.csv)<br>[`INV_ABB_PVS_100_120_Strings.csv`](./ABB/PVS_100_120_Strings/WebdynSunPM/INV_ABB_PVS_100_120_Strings.csv)<br>*(+3 more files)* | `78a48c453d1bb5ea...` |
| `SRC-ABB-013` | Protocol | **SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001** | [SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001.xlsx](../sources/ABB/SUNSPEC_PVS-10_12.5_15_20_30_33_PICS_Rev_001.xlsx) | `XLSX` | [`INV_ABB_PVS-10_12.5_Generic.csv`](./ABB/PVS-10_12.5/WebdynSunPM/INV_ABB_PVS-10_12.5_Generic.csv)<br>[`INV_ABB_PVS-175_Generic.csv`](./ABB/PVS-175/WebdynSunPM/INV_ABB_PVS-175_Generic.csv)<br>[`INV_ABB_PVS-30-TL_Generic.csv`](./ABB/PVS-30-TL/WebdynSunPM/INV_ABB_PVS-30-TL_Generic.csv)<br>[`INV_ABB_PVS_100_Generic.csv`](./ABB/PVS_100/WebdynSunPM/INV_ABB_PVS_100_Generic.csv)<br>[`INV_ABB_PVS_10_33_SunSpec.csv`](./ABB/PVS_10_33_SunSpec/WebdynSunPM/INV_ABB_PVS_10_33_SunSpec.csv)<br>*(+2 more files)* | `f12c282fc0709852...` |
| `SRC-ABB-014` | Protocol | **SUNSPEC_PVS-175_PICS_Rev_003** | [SUNSPEC_PVS-175_PICS_Rev_003.xlsx](../sources/ABB/SUNSPEC_PVS-175_PICS_Rev_003.xlsx) | `XLSX` | [`INV_ABB_PVS-10_12.5_Generic.csv`](./ABB/PVS-10_12.5/WebdynSunPM/INV_ABB_PVS-10_12.5_Generic.csv)<br>[`INV_ABB_PVS-175_Generic.csv`](./ABB/PVS-175/WebdynSunPM/INV_ABB_PVS-175_Generic.csv)<br>[`INV_ABB_PVS-30-TL_Generic.csv`](./ABB/PVS-30-TL/WebdynSunPM/INV_ABB_PVS-30-TL_Generic.csv)<br>[`INV_ABB_PVS_100_Generic.csv`](./ABB/PVS_100/WebdynSunPM/INV_ABB_PVS_100_Generic.csv)<br>[`INV_ABB_PVS_175_SunSpec.csv`](./ABB/PVS_175_SunSpec/WebdynSunPM/INV_ABB_PVS_175_SunSpec.csv)<br>*(+1 more files)* | `7a34f3e385d6148f...` |
| `SRC-ABB-015` | Protocol | **SUNSPEC_PVS-50_60_PICS_Rev_3** | [SUNSPEC_PVS-50_60_PICS_Rev_3.xlsx](../sources/ABB/SUNSPEC_PVS-50_60_PICS_Rev_3.xlsx) | `XLSX` | [`INV_ABB_PVS-10_12.5_Generic.csv`](./ABB/PVS-10_12.5/WebdynSunPM/INV_ABB_PVS-10_12.5_Generic.csv)<br>[`INV_ABB_PVS-175_Generic.csv`](./ABB/PVS-175/WebdynSunPM/INV_ABB_PVS-175_Generic.csv)<br>[`INV_ABB_PVS-30-TL_Generic.csv`](./ABB/PVS-30-TL/WebdynSunPM/INV_ABB_PVS-30-TL_Generic.csv)<br>[`INV_ABB_PVS50_MODBUS_Generic.csv`](./ABB/PVS50_MODBUS/WebdynSunPM/INV_ABB_PVS50_MODBUS_Generic.csv)<br>[`INV_ABB_PVS_100_Generic.csv`](./ABB/PVS_100/WebdynSunPM/INV_ABB_PVS_100_Generic.csv)<br>*(+2 more files)* | `9a742648f9e3a077...` |
| `SRC-ABB-016` | Protocol | **Ultra - ModBus RTU revELV33** | [Ultra - ModBus RTU revELV33.pdf](../sources/ABB/Ultra%20-%20ModBus%20RTU%20revELV33.pdf) | `PDF` | [`INV_ABB_Modbus_Ultra_Generic.csv`](./ABB/Modbus_Ultra/WebdynSunPM/INV_ABB_Modbus_Ultra_Generic.csv)<br>[`INV_ABB_Ultra_Inverter_Generic.csv`](./ABB/Ultra_Inverter/WebdynSunPM/INV_ABB_Ultra_Inverter_Generic.csv) | `d2c1ce6dcdfc1ae2...` |
| `SRC-ABB-017` | Protocol | **VSN700 Data Logger Product Manual_EN** | [VSN700 Data Logger Product Manual_EN.pdf](../sources/ABB/VSN700%20Data%20Logger%20Product%20Manual_EN.pdf) | `PDF` | *Manufacturer reference* | `386dfc931fa77837...` |

---

## AEberle
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: PQI-DA smart / PQI-DE default low word first, configurable (section 13.1.3.2)
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-AEB-001` | Protocol | **BA-PQI-DA-smart_EN** | [BA-PQI-DA-smart_EN.pdf](../sources/AEberle/BA-PQI-DA-smart_EN.pdf) | `PDF` | *Manufacturer reference* | `509fa80c85e5f29d...` |
| `SRC-AEB-002` | Protocol | **BA_PQI-DE-144_EN** | [BA_PQI-DE-144_EN.pdf](../sources/AEberle/BA_PQI-DE-144_EN.pdf) | `PDF` | *Manufacturer reference* | `8c8e638b22692753...` |
| `SRC-AEB-003` | Protocol | **IL_PQI-DA-smart_Modbus_EN** | [IL_PQI-DA-smart_Modbus_EN.pdf](../sources/AEberle/IL_PQI-DA-smart_Modbus_EN.pdf) | `PDF` | *Manufacturer reference* | `17e7fa1f1b9b790a...` |
| `SRC-AEB-004` | Protocol | **IL_PQI-DE_Modbus_DE** | [IL_PQI-DE_Modbus_DE.pdf](../sources/AEberle/IL_PQI-DE_Modbus_DE.pdf) | `PDF` | *Manufacturer reference* | `0f67ad5417c58c3f...` |

---

## APsystems
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-APS-001` | Protocol | **SunSpec-Modbus_Rev3.0_2023-03-03** | [SunSpec-Modbus_Rev3.0_2023-03-03.pdf](../sources/APsystems/SunSpec-Modbus_Rev3.0_2023-03-03.pdf) | `PDF` | [`INV_APsystems_Altenergy_Power_Generic.csv`](./APsystems/Altenergy_Power/WebdynSunPM/INV_APsystems_Altenergy_Power_Generic.csv) | `99bc6714b81f8fd8...` |

---

## Accuenergy
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ACC-001` | Protocol | **Acuvim-II-V3-Modbus-Map** | [Acuvim-II-V3-Modbus-Map.xlsx](../sources/Accuenergy/Acuvim-II-V3-Modbus-Map.xlsx) | `XLSX` | [`MET_Accuenergy_Acuvim_II_V3_Generic.csv`](./Accuenergy/Acuvim_II_V3/WebdynSunPM/MET_Accuenergy_Acuvim_II_V3_Generic.csv) | `165e0979dc26323b...` |

---

## Acrel
- **Standard Protocol**: Modbus RTU (FC 03)
- **Baudrate & Framing**: 9600 bps | 8 data bits, None/Even parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 0x0000..) | Word Order: Big-Endian
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ACR-001` | Protocol | **DTSD1352-Manual** | [DTSD1352-Manual.pdf](../sources/Acrel/DTSD1352-Manual.pdf) | `PDF` | [`MET_Acrel_DTSD1352_Generic.csv`](./Acrel/DTSD1352/WebdynSunPM/MET_Acrel_DTSD1352_Generic.csv) | `c625318b4b99cb9e...` |

---

## AdvancedEnergy
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ADV-001` | Protocol | **AE_Unified_SunSpec_Map_v1.1** | [AE_Unified_SunSpec_Map_v1.1.pdf](../sources/AdvancedEnergy/AE_Unified_SunSpec_Map_v1.1.pdf) | `PDF` | [`INV_AdvancedEnergy_AE1000NX_SunSpec_Generic.csv`](./AdvancedEnergy/AE1000NX_SunSpec/WebdynSunPM/INV_AdvancedEnergy_AE1000NX_SunSpec_Generic.csv) | `f4a7f5f65e06895e...` |
| `SRC-ADV-002` | Protocol | **sunspec_map** | [sunspec_map.xml](../sources/AdvancedEnergy/sunspec_map.xml) | `XML` | [`INV_AdvancedEnergy_AE1000NX_SunSpec_Generic.csv`](./AdvancedEnergy/AE1000NX_SunSpec/WebdynSunPM/INV_AdvancedEnergy_AE1000NX_SunSpec_Generic.csv) | `97fd75b4ec3acc55...` |

---

## Advantech
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ADV-003` | Protocol | **ADAM-6200_User_Manual_Ed.5_FINAL** | [ADAM-6200_User_Manual_Ed.5_FINAL.pdf](../sources/Advantech/ADAM-6200_User_Manual_Ed.5_FINAL.pdf) | `PDF` | [`OTH_Advantech_6224_Generic.csv`](./Advantech/6224/WebdynSunPM/OTH_Advantech_6224_Generic.csv)<br>[`OTH_Advantech_ADAM_6250_Generic.csv`](./Advantech/ADAM_6250/WebdynSunPM/OTH_Advantech_ADAM_6250_Generic.csv)<br>[`OTH_Advantech_ADAM_6251_Generic.csv`](./Advantech/ADAM_6251/WebdynSunPM/OTH_Advantech_ADAM_6251_Generic.csv)<br>[`OTH_Advantech_ADAM_6256_Generic.csv`](./Advantech/ADAM_6256/WebdynSunPM/OTH_Advantech_ADAM_6256_Generic.csv)<br>[`OTH_Advantech_ADAM_6260_Generic.csv`](./Advantech/ADAM_6260/WebdynSunPM/OTH_Advantech_ADAM_6260_Generic.csv)<br>*(+2 more files)* | `c5dbd750c3cc4bf5...` |

---

## Algodue
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ALG-001` | Protocol | **UPM209_User-manual-Ed2111** | [UPM209_User-manual-Ed2111.pdf](../sources/Algodue/UPM209_User-manual-Ed2111.pdf) | `PDF` | [`MET_Algodue_UPM209-309_Generic.csv`](./Algodue/UPM209-309/WebdynSunPM/MET_Algodue_UPM209-309_Generic.csv)<br>[`MET_Algodue_UPM209_Generic.csv`](./Algodue/UPM209/WebdynSunPM/MET_Algodue_UPM209_Generic.csv)<br>[`MET_Universal_Algodue_UPM209_Generic.csv`](./Universal/Algodue_UPM209/WebdynSunPM/MET_Universal_Algodue_UPM209_Generic.csv) | `a9f5e09e007758d0...` |
| `SRC-ALG-002` | Protocol | **upm309-user-manual-v002-eng** | [upm309-user-manual-v002-eng.pdf](../sources/Algodue/upm309-user-manual-v002-eng.pdf) | `PDF` | [`MET_Algodue_UPM209-309_Generic.csv`](./Algodue/UPM209-309/WebdynSunPM/MET_Algodue_UPM209-309_Generic.csv) | `30770b6a812cfe3a...` |

---

## AlphaESS
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ALP-001` | Protocol | **AlphaESS_SMILET30_Modbus_RTU_V123** | [AlphaESS_SMILET30_Modbus_RTU_V123.pdf](../sources/AlphaESS/AlphaESS_SMILET30_Modbus_RTU_V123.pdf) | `PDF` | [`BAT_AlphaESS_SMILE_T30_Generic.csv`](./AlphaESS/SMILE_T30/WebdynSunPM/BAT_AlphaESS_SMILE_T30_Generic.csv) | `3911c2b307bc4f1e...` |

---

## ApogeeInstruments
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-APO-001` | Protocol | **SI-500-manual** | [SI-500-manual.pdf](../sources/ApogeeInstruments/SI-500-manual.pdf) | `PDF` | [`SEN_ApogeeInstruments_SI_500_Generic.csv`](./ApogeeInstruments/SI_500/WebdynSunPM/SEN_ApogeeInstruments_SI_500_Generic.csv) | `a60009ef5c9c4058...` |
| `SRC-APO-002` | Protocol | **SI-5HR-manual** | [SI-5HR-manual.pdf](../sources/ApogeeInstruments/SI-5HR-manual.pdf) | `PDF` | [`SEN_ApogeeInstruments_SI_5HR_Generic.csv`](./ApogeeInstruments/SI_5HR/WebdynSunPM/SEN_ApogeeInstruments_SI_5HR_Generic.csv) | `0426ca094f07ced9...` |
| `SRC-APO-003` | Protocol | **SP-522-manual** | [SP-522-manual.pdf](../sources/ApogeeInstruments/SP-522-manual.pdf) | `PDF` | [`SEN_ApogeeInstruments_SP_522_Generic.csv`](./ApogeeInstruments/SP_522/WebdynSunPM/SEN_ApogeeInstruments_SP_522_Generic.csv) | `57d9f3ceffc41358...` |
| `SRC-APO-004` | Protocol | **SQ-522-manual** | [SQ-522-manual.pdf](../sources/ApogeeInstruments/SQ-522-manual.pdf) | `PDF` | [`SEN_ApogeeInstruments_SQ_522_Generic.csv`](./ApogeeInstruments/SQ_522/WebdynSunPM/SEN_ApogeeInstruments_SQ_522_Generic.csv) | `19f785b34df07a27...` |

---

## Atess
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ATE-001` | Protocol | **Atess_Power_HPS-XX_series_Register_List** | [Atess_Power_HPS-XX_series_Register_List.pdf](../sources/Atess/Atess_Power_HPS-XX_series_Register_List.pdf) | `PDF` | [`INV_Atess_GENERIC_Generic.csv`](./Atess/Generic/WebdynSunPM/INV_Atess_GENERIC_Generic.csv) | `8c86526e87011492...` |

---

## Atmoce
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ATM-001` | Protocol | **Atmoce Gateway Modbus_Protocol Interface Description 1.2** | [Atmoce Gateway Modbus_Protocol Interface Description 1.2.pdf](../sources/Atmoce/Atmoce%20Gateway%20Modbus_Protocol%20Interface%20Description%201.2.pdf) | `PDF` | [`COM_Atmoce_Gateway_V1.2_Generic.csv`](./Atmoce/Gateway_V1.2/WebdynSunPM/COM_Atmoce_Gateway_V1.2_Generic.csv) | `a566ea4c8a2351ad...` |

---

## Axun
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-AXU-001` | Protocol | **SunSpec_Model_101_Inverter_SinglePhase** | [SunSpec_Model_101_Inverter_SinglePhase.json](../sources/Axun/SunSpec_Model_101_Inverter_SinglePhase.json) | `JSON` | [`INV_SunSpec_Inverter_1Ph_101_Generic.csv`](./SunSpec/Inverter_1Ph_101/WebdynSunPM/INV_SunSpec_Inverter_1Ph_101_Generic.csv)<br>[`OTH_Axun_SunSpecInformationModelReference_Generic.csv`](./Axun/SunSpecInformationModelReference/WebdynSunPM/OTH_Axun_SunSpecInformationModelReference_Generic.csv) | `9d223f5e09734c70...` |
| `SRC-AXU-002` | Protocol | **SunSpec_Model_103_Inverter_ThreePhase** | [SunSpec_Model_103_Inverter_ThreePhase.json](../sources/Axun/SunSpec_Model_103_Inverter_ThreePhase.json) | `JSON` | [`BAT_SunSpec_Inverter_Storage_124_Generic.csv`](./SunSpec/Inverter_Storage_124/WebdynSunPM/BAT_SunSpec_Inverter_Storage_124_Generic.csv)<br>[`INV_SunSpec_Inverter_3Ph_103_Generic.csv`](./SunSpec/Inverter_3Ph_103/WebdynSunPM/INV_SunSpec_Inverter_3Ph_103_Generic.csv)<br>[`INV_SunSpec_Inverter_Controls_123_Generic.csv`](./SunSpec/Inverter_Controls_123/WebdynSunPM/INV_SunSpec_Inverter_Controls_123_Generic.csv)<br>[`INV_SunSpec_Inverter_MPPT_160_Generic.csv`](./SunSpec/Inverter_MPPT_160/WebdynSunPM/INV_SunSpec_Inverter_MPPT_160_Generic.csv)<br>[`INV_SunSpec_Inverter_Settings_121_Generic.csv`](./SunSpec/Inverter_Settings_121/WebdynSunPM/INV_SunSpec_Inverter_Settings_121_Generic.csv)<br>*(+5 more files)* | `5b5dd26a9cb8058e...` |
| `SRC-AXU-003` | Protocol | **SunSpec_Model_1_Common** | [SunSpec_Model_1_Common.json](../sources/Axun/SunSpec_Model_1_Common.json) | `JSON` | [`BAT_SunSpec_DER_700_Storage_713_Generic.csv`](./SunSpec/DER_700_Storage_713/WebdynSunPM/BAT_SunSpec_DER_700_Storage_713_Generic.csv)<br>[`BAT_SunSpec_FlowBattery_String_807_Generic.csv`](./SunSpec/FlowBattery_String_807/WebdynSunPM/BAT_SunSpec_FlowBattery_String_807_Generic.csv)<br>[`BAT_SunSpec_Inverter_Storage_124_Generic.csv`](./SunSpec/Inverter_Storage_124/WebdynSunPM/BAT_SunSpec_Inverter_Storage_124_Generic.csv)<br>[`BAT_SunSpec_LiIon_Bank_803_Generic.csv`](./SunSpec/LiIon_Bank_803/WebdynSunPM/BAT_SunSpec_LiIon_Bank_803_Generic.csv)<br>[`BAT_SunSpec_LiIon_Module_805_Generic.csv`](./SunSpec/LiIon_Module_805/WebdynSunPM/BAT_SunSpec_LiIon_Module_805_Generic.csv)<br>*(+50 more files)* | `04af1c080d2fe21c...` |

---

## BD
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-BD-001` | Protocol | **BA_DCL_MODBUS_E** | [BA_DCL_MODBUS_E.pdf](../sources/BD/BA_DCL_MODBUS_E.pdf) | `PDF` | [`SEN_BD_FUEL_SENSOR_Generic.csv`](./BD/FUEL_SENSOR/WebdynSunPM/SEN_BD_FUEL_SENSOR_Generic.csv) | `f44d1fcc02aaff4e...` |

---

## Bender
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-BEN-001` | Protocol | **Bender_iso685_Modbus_TCP_EN** | [Bender_iso685_Modbus_TCP_EN.pdf](../sources/Bender/Bender_iso685_Modbus_TCP_EN.pdf) | `PDF` | [`MET_Bender_iso685_Generic.csv`](./Bender/iso685/WebdynSunPM/MET_Bender_iso685_Generic.csv) | `b9c17a27c369dcc4...` |
| `SRC-BEN-002` | Protocol | **isoPV1685RTU_D00007_A_XXEN** | [isoPV1685RTU_D00007_A_XXEN.pdf](../sources/Bender/isoPV1685RTU_D00007_A_XXEN.pdf) | `PDF` | [`MET_Bender_ISO_Generic.csv`](./Bender/ISO/WebdynSunPM/MET_Bender_ISO_Generic.csv) | `37cadf3d1ccc1d05...` |

---

## Blet
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-BLE-001` | Protocol | **BLET - ANEH5-US4MBP Ultrasonic Anemometer Modbus 4-20mA SUPER COMPACT** | [BLET - ANEH5-US4MBP Ultrasonic Anemometer Modbus 4-20mA SUPER COMPACT.pdf](../sources/Blet/BLET%20-%20ANEH5-US4MBP%20Ultrasonic%20Anemometer%20Modbus%204-20mA%20SUPER%20COMPACT.pdf) | `PDF` | [`SEN_Blet_WINDSENSOR_ANEH5-US4MBP_Generic.csv`](./Blet/WINDSENSOR_ANEH5-US4MBP/WebdynSunPM/SEN_Blet_WINDSENSOR_ANEH5-US4MBP_Generic.csv) | `48a273910579b642...` |

---

## CampbellScientific
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-CAM-001` | Protocol | **cs241dm** | [cs241dm.pdf](../sources/CampbellScientific/cs241dm.pdf) | `PDF` | [`SEN_CampbellScientific_CS241DM_Generic.csv`](./CampbellScientific/CS241DM/WebdynSunPM/SEN_CampbellScientific_CS241DM_Generic.csv) | `ae038a1aa81a391a...` |
| `SRC-CAM-002` | Protocol | **metsens-series_interface-guide** | [metsens-series_interface-guide.pdf](../sources/CampbellScientific/metsens-series_interface-guide.pdf) | `PDF` | [`SEN_CampbellScientific_MetSENS200_Generic.csv`](./CampbellScientific/MetSENS200/WebdynSunPM/SEN_CampbellScientific_MetSENS200_Generic.csv)<br>[`SEN_CampbellScientific_MetSENS300_Generic.csv`](./CampbellScientific/MetSENS300/WebdynSunPM/SEN_CampbellScientific_MetSENS300_Generic.csv)<br>[`SEN_CampbellScientific_MetSENS500_Generic.csv`](./CampbellScientific/MetSENS500/WebdynSunPM/SEN_CampbellScientific_MetSENS500_Generic.csv)<br>[`SEN_CampbellScientific_MetSENS550_600_Generic.csv`](./CampbellScientific/MetSENS550_600/WebdynSunPM/SEN_CampbellScientific_MetSENS550_600_Generic.csv) | `4caebe8419f65041...` |
| `SRC-CAM-003` | Protocol | **tempvue20-sdi12** | [tempvue20-sdi12.pdf](../sources/CampbellScientific/tempvue20-sdi12.pdf) | `PDF` | *Manufacturer reference* | `31d4c9ee7e9aec4d...` |

---

## CarloGavazzi
- **Standard Protocol**: Modbus RTU (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600, 19200, 38400, 115200 bps | 8 data bits, No/Even parity, 1 stop bit
- **Addressing & Endianness**: 0-based / 1-based (Holding Registers 40001..) | Word Order: Big-Endian (AB CD / MSW first)
- **Indexed Documents**: `11` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-CAR-001` | Protocol | **EM21 COMMUNICATION PROTOCOL_V1r2 2010** | [EM21 COMMUNICATION PROTOCOL_V1r2 2010.pdf](../sources/CarloGavazzi/EM21%20COMMUNICATION%20PROTOCOL_V1r2%202010.pdf) | `PDF` | [`MET_CarloGavazzi_EM21_Generic.csv`](./CarloGavazzi/EM21/WebdynSunPM/MET_CarloGavazzi_EM21_Generic.csv) | `7333c41ab946cb90...` |
| `SRC-CAR-002` | Protocol | **EM210_MV - CP Ver.1 Rev.4 - 20220826** | [EM210_MV - CP Ver.1 Rev.4 - 20220826.pdf](../sources/CarloGavazzi/EM210_MV%20-%20CP%20Ver.1%20Rev.4%20-%2020220826.pdf) | `PDF` | [`MET_CarloGavazzi_EM210_Generic.csv`](./CarloGavazzi/EM210/WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv) | `440574a1ede6e4a8...` |
| `SRC-CAR-003` | Protocol | **EM271 CP V0R0 ENG** | [EM271 CP V0R0 ENG.PDF](../sources/CarloGavazzi/EM271%20CP%20V0R0%20ENG.PDF) | `PDF` | [`MET_CarloGavazzi_EM271_Generic.csv`](./CarloGavazzi/EM271/WebdynSunPM/MET_CarloGavazzi_EM271_Generic.csv) | `9343ad00b0f290f8...` |
| `SRC-CAR-004` | Protocol | **EM530_EM540_Modbus_Communication_Protocol** | [EM530_EM540_Modbus_Communication_Protocol.pdf](../sources/CarloGavazzi/EM530_EM540_Modbus_Communication_Protocol.pdf) | `PDF` | [`MET_CarloGavazzi_EM530_EM540_Generic.csv`](./CarloGavazzi/EM530_EM540/WebdynSunPM/MET_CarloGavazzi_EM530_EM540_Generic.csv) | `a8e58408f1437a82...` |
| `SRC-CAR-005` | Protocol | **WM15-modbus_registers-V1-1-20192510** | [WM15-modbus_registers-V1-1-20192510.pdf](../sources/CarloGavazzi/WM15-modbus_registers-V1-1-20192510.pdf) | `PDF` | [`MET_CarloGavazzi_WM15_Generic.csv`](./CarloGavazzi/WM15/WebdynSunPM/MET_CarloGavazzi_WM15_Generic.csv) | `838c15f69920fced...` |
| `SRC-CAR-006` | Protocol | **WM20-modbus_registers** | [WM20-modbus_registers.pdf](../sources/CarloGavazzi/WM20-modbus_registers.pdf) | `PDF` | [`MET_CarloGavazzi_WM20_Generic.csv`](./CarloGavazzi/WM20/WebdynSunPM/MET_CarloGavazzi_WM20_Generic.csv) | `9a84d1cffe7f4ba3...` |
| `SRC-CAR-007` | Protocol | **em111_em112_et112_cp** | [em111_em112_et112_cp.pdf](../sources/CarloGavazzi/em111_em112_et112_cp.pdf) | `PDF` | [`MET_CarloGavazzi_EM11x_ET11x_Generic.csv`](./CarloGavazzi/EM11x_ET11x/WebdynSunPM/MET_CarloGavazzi_EM11x_ET11x_Generic.csv) | `293e703256661673...` |
| `SRC-CAR-008` | Protocol | **em210-modbus-table** | [em210-modbus-table.pdf](../sources/CarloGavazzi/em210-modbus-table.pdf) | `PDF` | [`MET_CarloGavazzi_EM210_Generic.csv`](./CarloGavazzi/EM210/WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv) | `3d7f9d45fc7da0c9...` |
| `SRC-CAR-009` | Protocol | **em24_modbus_table** | [em24_modbus_table.pdf](../sources/CarloGavazzi/em24_modbus_table.pdf) | `PDF` | [`MET_CarloGavazzi_EM24_EM300_Generic.csv`](./CarloGavazzi/EM24_EM300/WebdynSunPM/MET_CarloGavazzi_EM24_EM300_Generic.csv) | `b0480349f67080d6...` |
| `SRC-CAR-010` | Protocol | **em330_em340_et330_et340_cp** | [em330_em340_et330_et340_cp.pdf](../sources/CarloGavazzi/em330_em340_et330_et340_cp.pdf) | `PDF` | [`MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv`](./CarloGavazzi/EM3xx_ET3xx/WebdynSunPM/MET_CarloGavazzi_EM3xx_ET3xx_Generic.csv) | `9f5be6503aa5bb0f...` |
| `SRC-CAR-011` | Protocol | **wm50_modbus_registers** | [wm50_modbus_registers.pdf](../sources/CarloGavazzi/wm50_modbus_registers.pdf) | `PDF` | [`MET_CarloGavazzi_WM50_Generic.csv`](./CarloGavazzi/WM50/WebdynSunPM/MET_CarloGavazzi_WM50_Generic.csv) | `33bf99cec4b52118...` |

---

## Cefem
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-CEF-001` | Protocol | **DEF_InverterTrioSun36KVA(FichierFourniParCEFEM)** | [DEF_InverterTrioSun36KVA(FichierFourniParCEFEM).CSV](../sources/Cefem/DEF_InverterTrioSun36KVA%28FichierFourniParCEFEM%29.CSV) | `CSV` | [`INV_Cefem_DEF_InverterTrioSun36KVA_Generic.csv`](./Cefem/DEF_InverterTrioSun36KVA/WebdynSunPM/INV_Cefem_DEF_InverterTrioSun36KVA_Generic.csv)<br>[`INV_Cefem_DEF_InverterTrioSun_Generic.csv`](./Cefem/DEF_InverterTrioSun/WebdynSunPM/INV_Cefem_DEF_InverterTrioSun_Generic.csv)<br>[`MET_Cefem_DEF_GridMeterChauvinArnouxUlysTT_Generic.csv`](./Cefem/DEF_GridMeterChauvinArnouxUlysTT/WebdynSunPM/MET_Cefem_DEF_GridMeterChauvinArnouxUlysTT_Generic.csv) | `89783d74720e9f18...` |
| `SRC-CEF-002` | Protocol | **Table Modbus Trio-Sun Trio-Top 2020_07_01** | [Table Modbus Trio-Sun Trio-Top 2020_07_01.pdf](../sources/Cefem/Table%20Modbus%20Trio-Sun%20Trio-Top%202020_07_01.pdf) | `PDF` | [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](./Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) | `42129d3f6901acc9...` |
| `SRC-CEF-003` | Protocol | **Table Modbus Trio-Sun Trio-Top 2020_07_01** | [Table Modbus Trio-Sun Trio-Top 2020_07_01.xlsx](../sources/Cefem/Table%20Modbus%20Trio-Sun%20Trio-Top%202020_07_01.xlsx) | `XLSX` | [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](./Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) | `92449487fd155a37...` |
| `SRC-CEF-004` | Protocol | **Table Modbus Trio-Sun Trio-Top 2022_05_03** | [Table Modbus Trio-Sun Trio-Top 2022_05_03.pdf](../sources/Cefem/Table%20Modbus%20Trio-Sun%20Trio-Top%202022_05_03.pdf) | `PDF` | [`INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv`](./Cefem/Modbus_TrioSunTrioTop/WebdynSunPM/INV_Cefem_Modbus_TrioSunTrioTop_Generic.csv) | `6b49e3db2d8a4a67...` |

---

## ChauvinArnoux
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-CHA-001` | Protocol | **ULYS_MD100-M_Manual** | [ULYS_MD100-M_Manual.pdf](../sources/ChauvinArnoux/ULYS_MD100-M_Manual.pdf) | `PDF` | [`MET_ChauvinArnoux_ULYS_MD100_M_Generic.csv`](./ChauvinArnoux/ULYS_MD100_M/WebdynSunPM/MET_ChauvinArnoux_ULYS_MD100_M_Generic.csv) | `d3499505f7726a85...` |

---

## Chint
- **Standard Protocol**: Modbus RTU (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 0x0000..) | Word Order: Big-Endian
- **Indexed Documents**: `7` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-CHI-001` | Protocol | **Chint-100kW125kW_1500V-CPS** | [Chint-100kW125kW_1500V-CPS.pdf](../sources/Chint/Chint-100kW125kW_1500V-CPS.pdf) | `PDF` | [`INV_Chint_CPS_100_125K_Generic.csv`](./Chint/CPS_100_125K/WebdynSunPM/INV_Chint_CPS_100_125K_Generic.csv) | `c4c34cea7404f14f...` |
| `SRC-CHI-002` | Protocol | **Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X** | [Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf](../sources/Chint/Chint-275kW_12Boost-CPS-Inverter-Model-Data-Mapping-Specification-403X.pdf) | `PDF` | [`INV_Chint_CPS_275K_12Boost_Generic.csv`](./Chint/CPS_275K_12Boost/WebdynSunPM/INV_Chint_CPS_275K_12Boost_Generic.csv) | `65a73b62485066cc...` |
| `SRC-CHI-003` | Protocol | **Chint-50-60kW-Modbus-Map-Spec** | [Chint-50-60kW-Modbus-Map-Spec.pdf](../sources/Chint/Chint-50-60kW-Modbus-Map-Spec.pdf) | `PDF` | [`INV_Chint_CPS_50_60K_Generic.csv`](./Chint/CPS_50_60K/WebdynSunPM/INV_Chint_CPS_50_60K_Generic.csv) | `82330bea650eb1c2...` |
| `SRC-CHI-004` | Protocol | **Chint-CPS-Modbus-Comm-User-Manual** | [Chint-CPS-Modbus-Comm-User-Manual.pdf](../sources/Chint/Chint-CPS-Modbus-Comm-User-Manual.pdf) | `PDF` | [`INV_Chint_CPS_100_125K_Generic.csv`](./Chint/CPS_100_125K/WebdynSunPM/INV_Chint_CPS_100_125K_Generic.csv)<br>[`INV_Chint_CPS_275K_12Boost_Generic.csv`](./Chint/CPS_275K_12Boost/WebdynSunPM/INV_Chint_CPS_275K_12Boost_Generic.csv)<br>[`INV_Chint_CPS_50_60K_Generic.csv`](./Chint/CPS_50_60K/WebdynSunPM/INV_Chint_CPS_50_60K_Generic.csv) | `2effef605950294a...` |
| `SRC-CHI-005` | Protocol | **DTSU666Manual** | [DTSU666Manual.pdf](../sources/Chint/DTSU666Manual.pdf) | `PDF` | [`MET_Chint_DTSU666_Generic.csv`](./Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv)<br>[`MET_Chint_DTSU666_H_Generic.csv`](./Chint/DTSU666_H/WebdynSunPM/MET_Chint_DTSU666_H_Generic.csv) | `ee99f721c5429e94...` |
| `SRC-CHI-006` | Protocol | **Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy** | [Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf](../sources/Chint/Manual-Chint-DTSU666-D-Vico-Export-Solar-Energy.pdf) | `PDF` | [`MET_Chint_DTSU666_Generic.csv`](./Chint/DTSU666/WebdynSunPM/MET_Chint_DTSU666_Generic.csv)<br>[`MET_Chint_DTSU666_H_Generic.csv`](./Chint/DTSU666_H/WebdynSunPM/MET_Chint_DTSU666_H_Generic.csv) | `b1149f8557428563...` |
| `SRC-CHI-007` | Protocol | **NM8N Electronic type MCCB Communication Protocal-V1.8** | [NM8N Electronic type MCCB Communication Protocal-V1.8.pdf](../sources/Chint/NM8N%20Electronic%20type%20MCCB%20Communication%20Protocal-V1.8.pdf) | `PDF` | [`OTH_Chint_NM8N_MCCB_Generic.csv`](./Chint/NM8N_MCCB/WebdynSunPM/OTH_Chint_NM8N_MCCB_Generic.csv) | `261c80a3a38d2a6c...` |

---

## Circutor
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-CIR-001` | Protocol | **Circutor_CEM_C31_Manual** | [Circutor_CEM_C31_Manual.pdf](../sources/Circutor/Circutor_CEM_C31_Manual.pdf) | `PDF` | [`MET_Circutor_CEM_C31_Generic.csv`](./Circutor/CEM_C31/WebdynSunPM/MET_Circutor_CEM_C31_Generic.csv) | `9277cb72737d553c...` |
| `SRC-CIR-002` | Protocol | **Circutor_CVM_C10_Manual** | [Circutor_CVM_C10_Manual.pdf](../sources/Circutor/Circutor_CVM_C10_Manual.pdf) | `PDF` | [`MET_Circutor_CVME3MINI_Generic.csv`](./Circutor/CVME3MINI/WebdynSunPM/MET_Circutor_CVME3MINI_Generic.csv)<br>[`MET_Circutor_CVM_C10_Generic.csv`](./Circutor/CVM_C10/WebdynSunPM/MET_Circutor_CVM_C10_Generic.csv) | `b250148172b72495...` |
| `SRC-CIR-003` | Protocol | **Manual_CVM-E3-MINI_V19D_FR** | [Manual_CVM-E3-MINI_V19D_FR.pdf](../sources/Circutor/Manual_CVM-E3-MINI_V19D_FR.pdf) | `PDF` | [`MET_Circutor_CVME3MINI_Generic.csv`](./Circutor/CVME3MINI/WebdynSunPM/MET_Circutor_CVME3MINI_Generic.csv) | `981c05d367e5d00e...` |

---

## Comet
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-COM-001` | Protocol | **ie-snc-t03_4_10-t5410-07** | [ie-snc-t03_4_10-t5410-07.pdf](../sources/Comet/ie-snc-t03_4_10-t5410-07.pdf) | `PDF` | [`SEN_Comet_T0310_T0410_Generic.csv`](./Comet/T0310_T0410/WebdynSunPM/SEN_Comet_T0310_T0410_Generic.csv) | `567e49f27ff86fac...` |
| `SRC-COM-002` | Protocol | **ie-snc-t33_4_11-t73_4_10-09** | [ie-snc-t33_4_11-t73_4_10-09.pdf](../sources/Comet/ie-snc-t33_4_11-t73_4_10-09.pdf) | `PDF` | [`SEN_Comet_T3311_T3411_T7310_T7410_Generic.csv`](./Comet/T3311_T3411_T7310_T7410/WebdynSunPM/SEN_Comet_T3311_T3411_T7310_T7410_Generic.csv) | `5924f9c23bc0e1c2...` |
| `SRC-COM-003` | Protocol | **ie-snc-t3419-t73_4_11-11** | [ie-snc-t3419-t73_4_11-11.pdf](../sources/Comet/ie-snc-t3419-t73_4_11-11.pdf) | `PDF` | [`SEN_Comet_T3419_T7311_T7411_Generic.csv`](./Comet/T3419_T7311_T7411/WebdynSunPM/SEN_Comet_T3419_T7311_T7411_Generic.csv) | `910271795a87996b...` |
| `SRC-COM-004` | Protocol | **ie-snc-tx5xx** | [ie-snc-tx5xx.pdf](../sources/Comet/ie-snc-tx5xx.pdf) | `PDF` | [`SEN_Comet_Tx5xx_Generic.csv`](./Comet/Tx5xx/WebdynSunPM/SEN_Comet_Tx5xx_Generic.csv) | `f4785e10d22af9ed...` |

---

## CyberPower
- **Standard Protocol**: Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Holding Registers 40001..) | Word Order: Big-Endian
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-CYB-001` | Protocol | **CyberPower Grid_tied PV Inverter Modbus Protocol(V0104) 1** | [CyberPower Grid_tied PV Inverter Modbus Protocol(V0104) 1.pdf](../sources/CyberPower/CyberPower%20Grid_tied%20PV%20Inverter%20Modbus%20Protocol%28V0104%29%201.pdf) | `PDF` | [`INV_CyberPower_50000ETL_Generic.csv`](./CyberPower/50000ETL/WebdynSunPM/INV_CyberPower_50000ETL_Generic.csv)<br>[`OTH_CyberPower_Cyberpower3Ph_50000ETL_Generic.csv`](./CyberPower/Cyberpower3Ph_50000ETL/WebdynSunPM/OTH_CyberPower_Cyberpower3Ph_50000ETL_Generic.csv) | `53a807570b4bb742...` |

---

## DENT
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-DEN-001` | Protocol | **DENT_PS3037_Manual** | [DENT_PS3037_Manual.pdf](../sources/DENT/DENT_PS3037_Manual.pdf) | `PDF` | [`MET_DENT_PowerScout_3037_Generic.csv`](./DENT/PowerScout_3037/WebdynSunPM/MET_DENT_PowerScout_3037_Generic.csv) | `f15e3b6ca3859f52...` |

---

## Danfoss
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-DAN-001` | Protocol | **Danfoss_VLT_Modbus_RTU_MG92B102** | [Danfoss_VLT_Modbus_RTU_MG92B102.pdf](../sources/Danfoss/Danfoss_VLT_Modbus_RTU_MG92B102.pdf) | `PDF` | [`OTH_Danfoss_VLT_FC_Series_Generic.csv`](./Danfoss/VLT_FC_Series/WebdynSunPM/OTH_Danfoss_VLT_FC_Series_Generic.csv) | `0d1331e3b6bcb306...` |

---

## Delta
- **Standard Protocol**: Modbus RTU / SunSpec (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 19200 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based / SunSpec 40000.. | Word Order: Big-Endian
- **Indexed Documents**: `11` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-DEL-001` | Protocol | **DELTA Modbus Definition_RPI-M6A_M10A_M15A_M20A_M30A_M50A_M88H_3 Phase (V01.05 20180314)** | [DELTA Modbus Definition_RPI-M6A_M10A_M15A_M20A_M30A_M50A_M88H_3 Phase (V01.05 20180314).pdf](../sources/Delta/DELTA%20Modbus%20Definition_RPI-M6A_M10A_M15A_M20A_M30A_M50A_M88H_3%20Phase%20%28V01.05%2020180314%29.pdf) | `PDF` | [`OTH_Delta_M15A-flex_COM115_Generic.csv`](./Delta/M15A-flex_COM115/WebdynSunPM/OTH_Delta_M15A-flex_COM115_Generic.csv)<br>[`OTH_Delta_M30A_COM147_Generic.csv`](./Delta/M30A_COM147/WebdynSunPM/OTH_Delta_M30A_COM147_Generic.csv)<br>[`OTH_Delta_M50A_COM139_Generic.csv`](./Delta/M50A_COM139/WebdynSunPM/OTH_Delta_M50A_COM139_Generic.csv) | `b78de3334b3632ed...` |
| `SRC-DEL-002` | Protocol | **Delta-Sunspec protocol_v1.23_20220906** | [Delta-Sunspec protocol_v1.23_20220906.xlsx](../sources/Delta/Delta-Sunspec%20protocol_v1.23_20220906.xlsx) | `XLSX` | [`INV_Delta_M100A_280_Strings.csv`](./Delta/M100A_280_Strings/WebdynSunPM/INV_Delta_M100A_280_Strings.csv)<br>[`INV_Delta_M100A_280_SunSpec.csv`](./Delta/M100A_280_SunSpec/WebdynSunPM/INV_Delta_M100A_280_SunSpec.csv)<br>[`INV_Delta_M15A_Flex_Strings.csv`](./Delta/M15A_Flex_Strings/WebdynSunPM/INV_Delta_M15A_Flex_Strings.csv)<br>[`INV_Delta_M15A_M30A_Flex_SunSpec.csv`](./Delta/M15A_M30A_Flex_SunSpec/WebdynSunPM/INV_Delta_M15A_M30A_Flex_SunSpec.csv)<br>[`INV_Delta_M30A_Flex_Strings.csv`](./Delta/M30A_Flex_Strings/WebdynSunPM/INV_Delta_M30A_Flex_Strings.csv)<br>*(+9 more files)* | `bb6eefa44426d0be...` |
| `SRC-DEL-003` | Protocol | **M100A_280_COM1.15** | [M100A_280_COM1.15.xlsx](../sources/Delta/M100A_280_COM1.15.xlsx) | `XLSX` | [`INV_Delta_M100A_280_Strings.csv`](./Delta/M100A_280_Strings/WebdynSunPM/INV_Delta_M100A_280_Strings.csv)<br>[`INV_Delta_M100A_280_SunSpec.csv`](./Delta/M100A_280_SunSpec/WebdynSunPM/INV_Delta_M100A_280_SunSpec.csv)<br>[`INV_Delta_M_Series_Controls.csv`](./Delta/M_Series_Controls/WebdynSunPM/INV_Delta_M_Series_Controls.csv)<br>[`OTH_Delta_M100A_280_Generic.csv`](./Delta/M100A_280/WebdynSunPM/OTH_Delta_M100A_280_Generic.csv)<br>[`OTH_Delta_M15A-flex_COM115_Generic.csv`](./Delta/M15A-flex_COM115/WebdynSunPM/OTH_Delta_M15A-flex_COM115_Generic.csv) | `0d03d3198bbfefae...` |
| `SRC-DEL-004` | Protocol | **M15A-flex_COM115** | [M15A-flex_COM115.xlsx](../sources/Delta/M15A-flex_COM115.xlsx) | `XLSX` | [`INV_Delta_M15A_Flex_Strings.csv`](./Delta/M15A_Flex_Strings/WebdynSunPM/INV_Delta_M15A_Flex_Strings.csv)<br>[`INV_Delta_M15A_M30A_Flex_SunSpec.csv`](./Delta/M15A_M30A_Flex_SunSpec/WebdynSunPM/INV_Delta_M15A_M30A_Flex_SunSpec.csv)<br>[`INV_Delta_M_Series_Controls.csv`](./Delta/M_Series_Controls/WebdynSunPM/INV_Delta_M_Series_Controls.csv)<br>[`OTH_Delta_M15A-flex_COM115_Generic.csv`](./Delta/M15A-flex_COM115/WebdynSunPM/OTH_Delta_M15A-flex_COM115_Generic.csv) | `c65f2249fa1653e1...` |
| `SRC-DEL-005` | Protocol | **M30A-flex_COM117** | [M30A-flex_COM117.xlsx](../sources/Delta/M30A-flex_COM117.xlsx) | `XLSX` | [`INV_Delta_M15A_M30A_Flex_SunSpec.csv`](./Delta/M15A_M30A_Flex_SunSpec/WebdynSunPM/INV_Delta_M15A_M30A_Flex_SunSpec.csv)<br>[`INV_Delta_M30A_Flex_Strings.csv`](./Delta/M30A_Flex_Strings/WebdynSunPM/INV_Delta_M30A_Flex_Strings.csv)<br>[`INV_Delta_M_Series_Controls.csv`](./Delta/M_Series_Controls/WebdynSunPM/INV_Delta_M_Series_Controls.csv)<br>[`OTH_Delta_M15A-flex_COM115_Generic.csv`](./Delta/M15A-flex_COM115/WebdynSunPM/OTH_Delta_M15A-flex_COM115_Generic.csv)<br>[`OTH_Delta_M30A_COM147_Generic.csv`](./Delta/M30A_COM147/WebdynSunPM/OTH_Delta_M30A_COM147_Generic.csv) | `b8eb16319b36dc6c...` |
| `SRC-DEL-006` | Protocol | **M30A_COM147** | [M30A_COM147.xlsx](../sources/Delta/M30A_COM147.xlsx) | `XLSX` | [`INV_Delta_M_Series_Controls.csv`](./Delta/M_Series_Controls/WebdynSunPM/INV_Delta_M_Series_Controls.csv)<br>[`INV_Delta_RPI_M30A_SunSpec.csv`](./Delta/RPI_M30A_SunSpec/WebdynSunPM/INV_Delta_RPI_M30A_SunSpec.csv)<br>[`OTH_Delta_M30A_COM147_Generic.csv`](./Delta/M30A_COM147/WebdynSunPM/OTH_Delta_M30A_COM147_Generic.csv) | `01b2f918f4b47a4d...` |
| `SRC-DEL-007` | Protocol | **M50A-flex_COM114** | [M50A-flex_COM114.xlsx](../sources/Delta/M50A-flex_COM114.xlsx) | `XLSX` | [`INV_Delta_M50A_Flex_Strings.csv`](./Delta/M50A_Flex_Strings/WebdynSunPM/INV_Delta_M50A_Flex_Strings.csv)<br>[`INV_Delta_M50A_Flex_SunSpec.csv`](./Delta/M50A_Flex_SunSpec/WebdynSunPM/INV_Delta_M50A_Flex_SunSpec.csv)<br>[`INV_Delta_M_Series_Controls.csv`](./Delta/M_Series_Controls/WebdynSunPM/INV_Delta_M_Series_Controls.csv)<br>[`OTH_Delta_M15A-flex_COM115_Generic.csv`](./Delta/M15A-flex_COM115/WebdynSunPM/OTH_Delta_M15A-flex_COM115_Generic.csv)<br>[`OTH_Delta_M50A_COM139_Generic.csv`](./Delta/M50A_COM139/WebdynSunPM/OTH_Delta_M50A_COM139_Generic.csv) | `9d391b98bebaaf6f...` |
| `SRC-DEL-008` | Protocol | **M50A_COM139** | [M50A_COM139.xlsx](../sources/Delta/M50A_COM139.xlsx) | `XLSX` | [`INV_Delta_RPI_M50A_Controls.csv`](./Delta/RPI_M50A_Controls/WebdynSunPM/INV_Delta_RPI_M50A_Controls.csv)<br>[`INV_Delta_RPI_M50A_SunSpec.csv`](./Delta/RPI_M50A_SunSpec/WebdynSunPM/INV_Delta_RPI_M50A_SunSpec.csv)<br>[`OTH_Delta_M50A_COM139_Generic.csv`](./Delta/M50A_COM139/WebdynSunPM/OTH_Delta_M50A_COM139_Generic.csv) | `dce55a68067b0507...` |
| `SRC-DEL-009` | Protocol | **M70AFLEX_COM01.28** | [M70AFLEX_COM01.28.xlsx](../sources/Delta/M70AFLEX_COM01.28.xlsx) | `XLSX` | [`INV_Delta_M70A_Flex_SunSpec.csv`](./Delta/M70A_Flex_SunSpec/WebdynSunPM/INV_Delta_M70A_Flex_SunSpec.csv)<br>[`INV_Delta_M70A_Strings.csv`](./Delta/M70A_Strings/WebdynSunPM/INV_Delta_M70A_Strings.csv)<br>[`INV_Delta_M_Series_Controls.csv`](./Delta/M_Series_Controls/WebdynSunPM/INV_Delta_M_Series_Controls.csv)<br>[`OTH_Delta_M70A_COM01.20_Generic.csv`](./Delta/M70A_COM01.20/WebdynSunPM/OTH_Delta_M70A_COM01.20_Generic.csv) | `f9fd5d1613244c27...` |
| `SRC-DEL-010` | Protocol | **M70A_COM01.20** | [M70A_COM01.20.xlsx](../sources/Delta/M70A_COM01.20.xlsx) | `XLSX` | [`INV_Delta_M70A_Strings.csv`](./Delta/M70A_Strings/WebdynSunPM/INV_Delta_M70A_Strings.csv)<br>[`INV_Delta_M70A_SunSpec.csv`](./Delta/M70A_SunSpec/WebdynSunPM/INV_Delta_M70A_SunSpec.csv)<br>[`INV_Delta_M_Series_Controls.csv`](./Delta/M_Series_Controls/WebdynSunPM/INV_Delta_M_Series_Controls.csv)<br>[`OTH_Delta_M70A_COM01.20_Generic.csv`](./Delta/M70A_COM01.20/WebdynSunPM/OTH_Delta_M70A_COM01.20_Generic.csv) | `6213954085a73701...` |
| `SRC-DEL-011` | Protocol | **Sunspec_forM30-50AandM88H_170120_fromDelta** | [Sunspec_forM30-50AandM88H_170120_fromDelta.xlsx](../sources/Delta/Sunspec_forM30-50AandM88H_170120_fromDelta.xlsx) | `XLSX` | [`OTH_Delta_Sunspec_forM30-50AandM88H_Generic.csv`](./Delta/Sunspec_forM30-50AandM88H/WebdynSunPM/OTH_Delta_Sunspec_forM30-50AandM88H_Generic.csv) | `3df83422212ff435...` |

---

## DeltaOhm
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-DEL-012` | Protocol | **DeltaOHM_HD52.3D_manual_ENG** | [DeltaOHM_HD52.3D_manual_ENG.pdf](../sources/DeltaOhm/DeltaOHM_HD52.3D_manual_ENG.pdf) | `PDF` | [`SEN_DeltaOhm_HD523D_Generic.csv`](./DeltaOhm/HD523D/WebdynSunPM/SEN_DeltaOhm_HD523D_Generic.csv) | `e01b120ab01e94ea...` |

---

## Deye
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-DEY-001` | Protocol | **Deye_Modbus_Protocol_V118** | [Deye_Modbus_Protocol_V118.pdf](../sources/Deye/Deye_Modbus_Protocol_V118.pdf) | `PDF` | [`INV_Deye_SUN_Hybrid_1Ph_V118_Generic.csv`](./Deye/SUN_Hybrid_1Ph_V118/WebdynSunPM/INV_Deye_SUN_Hybrid_1Ph_V118_Generic.csv)<br>[`INV_Deye_SUN_Microinverter_V118_Generic.csv`](./Deye/SUN_Microinverter_V118/WebdynSunPM/INV_Deye_SUN_Microinverter_V118_Generic.csv)<br>[`INV_Deye_SUN_String_V118_Generic.csv`](./Deye/SUN_String_V118/WebdynSunPM/INV_Deye_SUN_String_V118_Generic.csv) | `7444d2ef7dee282d...` |
| `SRC-DEY-002` | Protocol | **SUN 30-60K-G03 user manual** | [SUN 30-60K-G03 user manual.pdf](../sources/Deye/SUN%2030-60K-G03%20user%20manual.pdf) | `PDF` | [`OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv`](./Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSunPM/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv) | `a37a8ec2d8a41bff...` |
| `SRC-DEY-003` | Protocol | **Sunspec-PICS-DEYE-SUN-0820** | [Sunspec-PICS-DEYE-SUN-0820.xlsx](../sources/Deye/Sunspec-PICS-DEYE-SUN-0820.xlsx) | `XLSX` | [`INV_Deye_SUN_0820_Controls.csv`](./Deye/SUN_0820_Controls/WebdynSunPM/INV_Deye_SUN_0820_Controls.csv)<br>[`INV_Deye_SUN_0820_SunSpec.csv`](./Deye/SUN_0820_SunSpec/WebdynSunPM/INV_Deye_SUN_0820_SunSpec.csv)<br>[`OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv`](./Deye/Sunspec-PICS-DEYE-SUN-0820/WebdynSunPM/OTH_Deye_Sunspec-PICS-DEYE-SUN-0820_Generic.csv) | `d72e01f8a1ad5a9b...` |

---

## Dyness
- **Standard Protocol**: Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600, 19200 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 0x1000..) | Word Order: Big-Endian
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-DYN-PROTOCOL-CSV` | Battery | **DH Series** | [Dyness_DH_Series_Modbus_Protocol_V2.2.csv](../sources/Dyness/Dyness_DH_Series_Modbus_Protocol_V2.2.csv) | `CSV` | [`BAT_Dyness_DH_Series_Generic.csv`](./Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) | `5c477cfbe800333c...` |
| `SRC-DYN-001` | Protocol | **Dyness_DH_Series_Modbus_Protocol_V2.2** | [Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx](../sources/Dyness/Dyness_DH_Series_Modbus_Protocol_V2.2.xlsx) | `XLSX` | [`BAT_Dyness_DH_Series_Generic.csv`](./Dyness/DH_Series/WebdynSunPM/BAT_Dyness_DH_Series_Generic.csv) | `9055623d77daec8d...` |

---

## EE_Elektronik
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `7` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-EE_-001` | Protocol | **EE071** | [EE071.pdf](../sources/EE_Elektronik/EE071.pdf) | `PDF` | [`SEN_EE_Elektronik_EE071_Generic.csv`](./EE_Elektronik/EE071/WebdynSunPM/SEN_EE_Elektronik_EE071_Generic.csv) | `5c17a0210784f1f8...` |
| `SRC-EE_-002` | Protocol | **EE160** | [EE160.pdf](../sources/EE_Elektronik/EE160.pdf) | `PDF` | [`SEN_EE_Elektronik_EE160_Generic.csv`](./EE_Elektronik/EE160/WebdynSunPM/SEN_EE_Elektronik_EE160_Generic.csv) | `236f2b624b3801f0...` |
| `SRC-EE_-003` | Protocol | **EE210_User_Manual** | [EE210_User_Manual.pdf](../sources/EE_Elektronik/EE210_User_Manual.pdf) | `PDF` | [`SEN_EE_Elektronik_EE210_Float32_Generic.csv`](./EE_Elektronik/EE210_Float32/WebdynSunPM/SEN_EE_Elektronik_EE210_Float32_Generic.csv)<br>[`SEN_EE_Elektronik_EE210_Int16_Generic.csv`](./EE_Elektronik/EE210_Int16/WebdynSunPM/SEN_EE_Elektronik_EE210_Int16_Generic.csv) | `8a8a48229ebf53ba...` |
| `SRC-EE_-004` | Protocol | **EE310** | [EE310.pdf](../sources/EE_Elektronik/EE310.pdf) | `PDF` | *Manufacturer reference* | `b8257afd6c256aa0...` |
| `SRC-EE_-005` | Protocol | **EE650** | [EE650.pdf](../sources/EE_Elektronik/EE650.pdf) | `PDF` | [`SEN_EE_Elektronik_EE650_Generic.csv`](./EE_Elektronik/EE650/WebdynSunPM/SEN_EE_Elektronik_EE650_Generic.csv) | `1f4dae9612c0bc6f...` |
| `SRC-EE_-006` | Protocol | **EE800** | [EE800.pdf](../sources/EE_Elektronik/EE800.pdf) | `PDF` | [`SEN_EE_Elektronik_EE800_Generic.csv`](./EE_Elektronik/EE800/WebdynSunPM/SEN_EE_Elektronik_EE800_Generic.csv) | `1ffe80dbe58328a9...` |
| `SRC-EE_-007` | Protocol | **EE872** | [EE872.pdf](../sources/EE_Elektronik/EE872.pdf) | `PDF` | [`SEN_EE_Elektronik_EE872_Generic.csv`](./EE_Elektronik/EE872/WebdynSunPM/SEN_EE_Elektronik_EE872_Generic.csv) | `f1215f57a1985e6a...` |

---

## EKO
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-EKO-001` | Protocol | **RSB-02_Manual20260430V3** | [RSB-02_Manual20260430V3.pdf](../sources/EKO/RSB-02_Manual20260430V3.pdf) | `PDF` | [`SEN_EKO_MS40_Generic.csv`](./EKO/MS40/WebdynSunPM/SEN_EKO_MS40_Generic.csv)<br>[`SEN_EKO_MS80_Generic.csv`](./EKO/MS80/WebdynSunPM/SEN_EKO_MS80_Generic.csv) | `56ed69010b0ab534...` |

---

## Eastron
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `5` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-EAS-001` | Protocol | **Eastron_SDM120_Modbus_Protocol_V2.4** | [Eastron_SDM120_Modbus_Protocol_V2.4.pdf](../sources/Eastron/Eastron_SDM120_Modbus_Protocol_V2.4.pdf) | `PDF` | [`MET_Eastron_SDM120_Modbus_Generic.csv`](./Eastron/SDM120_Modbus/WebdynSunPM/MET_Eastron_SDM120_Modbus_Generic.csv) | `9353b6813b2de3bc...` |
| `SRC-EAS-002` | Protocol | **Eastron_SDM230_Modbus_Protocol** | [Eastron_SDM230_Modbus_Protocol.pdf](../sources/Eastron/Eastron_SDM230_Modbus_Protocol.pdf) | `PDF` | [`MET_Eastron_SDM230_Modbus_Generic.csv`](./Eastron/SDM230_Modbus/WebdynSunPM/MET_Eastron_SDM230_Modbus_Generic.csv) | `054df0b07ea30a3a...` |
| `SRC-EAS-003` | Protocol | **Eastron_SDM630MCT_Modbus_Protocol_V1.7** | [Eastron_SDM630MCT_Modbus_Protocol_V1.7.pdf](../sources/Eastron/Eastron_SDM630MCT_Modbus_Protocol_V1.7.pdf) | `PDF` | [`MET_Eastron_SDM630MCT_Generic.csv`](./Eastron/SDM630MCT/WebdynSunPM/MET_Eastron_SDM630MCT_Generic.csv) | `3f48bbb3bd7ffc55...` |
| `SRC-EAS-004` | Protocol | **Eastron_SDM72D_M_Modbus_Protocol** | [Eastron_SDM72D_M_Modbus_Protocol.pdf](../sources/Eastron/Eastron_SDM72D_M_Modbus_Protocol.pdf) | `PDF` | [`MET_Eastron_SDM72D_M_Generic.csv`](./Eastron/SDM72D_M/WebdynSunPM/MET_Eastron_SDM72D_M_Generic.csv) | `1b4c18526485422b...` |
| `SRC-EAS-005` | Protocol | **SDM630-Modbus_Protocol** | [SDM630-Modbus_Protocol.pdf](../sources/Eastron/SDM630-Modbus_Protocol.pdf) | `PDF` | [`MET_Eastron_SDM630_Modbus_V2_Generic.csv`](./Eastron/SDM630_Modbus_V2/WebdynSunPM/MET_Eastron_SDM630_Modbus_V2_Generic.csv) | `3d52dbcc452ffc9f...` |

---

## EcsOptec
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ECS-001` | Protocol | **HC_Modbus_Protocol_M1PRO_M3PRO_Technical_description_Rev_1_0** | [HC_Modbus_Protocol_M1PRO_M3PRO_Technical_description_Rev_1_0.pdf](../sources/EcsOptec/HC_Modbus_Protocol_M1PRO_M3PRO_Technical_description_Rev_1_0.pdf) | `PDF` | [`MET_EcsOptec_ECS_GENERIC_Generic.csv`](./EcsOptec/ECS_Generic/WebdynSunPM/MET_EcsOptec_ECS_GENERIC_Generic.csv) | `ed2e3affc5623513...` |

---

## Efacec
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-EFA-001` | Protocol | **Exemplo de Mapeamento PV500 Reflexos** | [Exemplo de Mapeamento PV500 Reflexos.xlsx](../sources/Efacec/Exemplo%20de%20Mapeamento%20PV500%20Reflexos.xlsx) | `XLSX` | [`OTH_Efacec_Exemplo_de_Generic.csv`](./Efacec/Exemplo_de/WebdynSunPM/OTH_Efacec_Exemplo_de_Generic.csv)<br>[`OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv`](./Efacec/ntu-pv500.mbmap-0.2.3/WebdynSunPM/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv) | `248a6311d1845b16...` |
| `SRC-EFA-002` | Protocol | **PV250HE_PV375HE_PV500HE -  Communication Protocol_Mod. ESER 100-10-09_20101028** | [PV250HE_PV375HE_PV500HE -  Communication Protocol_Mod. ESER 100-10-09_20101028.pdf](../sources/Efacec/PV250HE_PV375HE_PV500HE%20-%20%20Communication%20Protocol_Mod.%20ESER%20100-10-09_20101028.pdf) | `PDF` | [`INV_Efacec_PV250HE_PV375HE_Generic.csv`](./Efacec/PV250HE_PV375HE/WebdynSunPM/INV_Efacec_PV250HE_PV375HE_Generic.csv) | `aee8b171990949f6...` |
| `SRC-EFA-003` | Protocol | **PV250HE_PV375HE_PV500HE_Operating Manual_Mod. ESER 99-10-08** | [PV250HE_PV375HE_PV500HE_Operating Manual_Mod. ESER 99-10-08.pdf](../sources/Efacec/PV250HE_PV375HE_PV500HE_Operating%20Manual_Mod.%20ESER%2099-10-08.pdf) | `PDF` | [`INV_Efacec_PV250HE_PV375HE_Generic.csv`](./Efacec/PV250HE_PV375HE/WebdynSunPM/INV_Efacec_PV250HE_PV375HE_Generic.csv) | `070c0019afda9acf...` |
| `SRC-EFA-004` | Protocol | **ntu-pv500.mbmap-0.2.3** | [ntu-pv500.mbmap-0.2.3.xlsx](../sources/Efacec/ntu-pv500.mbmap-0.2.3.xlsx) | `XLSX` | [`OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv`](./Efacec/ntu-pv500.mbmap-0.2.3/WebdynSunPM/OTH_Efacec_ntu-pv500.mbmap-0.2.3_Generic.csv) | `e7af2a4c6ee74a44...` |

---

## Eflex4u
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-EFL-001` | Protocol | **Mapping-Modbus-eFLEX-4U** | [Mapping-Modbus-eFLEX-4U.pdf](../sources/Eflex4u/Mapping-Modbus-eFLEX-4U.pdf) | `PDF` | [`MET_Eflex4u_OTMETRIC_EFLEX4U_Generic.csv`](./Eflex4u/OTMETRIC_EFLEX4U/WebdynSunPM/MET_Eflex4u_OTMETRIC_EFLEX4U_Generic.csv) | `c0f23c98ccad982e...` |

---

## Elsner
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ELS-001` | Protocol | **Elsner_P03_3_Modbus_Manual2_0_EN** | [Elsner_P03_3_Modbus_Manual2_0_EN.pdf](../sources/Elsner/Elsner_P03_3_Modbus_Manual2_0_EN.pdf) | `PDF` | [`SEN_Elsner_P03_3_Modbus_GPS_Generic.csv`](./Elsner/P03_3_Modbus_GPS/WebdynSunPM/SEN_Elsner_P03_3_Modbus_GPS_Generic.csv)<br>[`SEN_Elsner_P03_3_Modbus_Generic.csv`](./Elsner/P03_3_Modbus/WebdynSunPM/SEN_Elsner_P03_3_Modbus_Generic.csv) | `9346edd3933f7a2a...` |

---

## Elster
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ELS-002` | Protocol | **A1800 meter comunication PG42-1012A** | [A1800 meter comunication PG42-1012A.pdf](../sources/Elster/A1800%20meter%20comunication%20PG42-1012A.pdf) | `PDF` | [`MET_Elster_A1800_Generic.csv`](./Elster/A1800/WebdynSunPM/MET_Elster_A1800_Generic.csv) | `4fc474c98d35a36e...` |

---

## Emu
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-EMU-001` | Protocol | **1485_Manual_Modbus-Interface_Professional-II_EN** | [1485_Manual_Modbus-Interface_Professional-II_EN.pdf](../sources/Emu/1485_Manual_Modbus-Interface_Professional-II_EN.pdf) | `PDF` | [`MET_Emu_PROFESIONNAL-II_Generic.csv`](./Emu/PROFESIONNAL-II/WebdynSunPM/MET_Emu_PROFESIONNAL-II_Generic.csv) | `21ef64683f654218...` |
| `SRC-EMU-002` | Protocol | **Manual_Modbus-TCP-Interface_Professional_EN** | [Manual_Modbus-TCP-Interface_Professional_EN.pdf](../sources/Emu/Manual_Modbus-TCP-Interface_Professional_EN.pdf) | `PDF` | [`MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv`](./Emu/EMUELECTRONIC_EMUPROFESSIONAL/WebdynSunPM/MET_Emu_EMUELECTRONIC_EMUPROFESSIONAL_Generic.csv) | `508b53dc3c6e1da7...` |

---

## Enerfox
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ENE-001` | Protocol | **table-modbus-fxm-210-xxx** | [table-modbus-fxm-210-xxx.pdf](../sources/Enerfox/table-modbus-fxm-210-xxx.pdf) | `PDF` | [`MET_Enerfox_FXM-210-XXX_Generic.csv`](./Enerfox/FXM-210-XXX/WebdynSunPM/MET_Enerfox_FXM-210-XXX_Generic.csv) | `b86faef2660734b0...` |

---

## Finder
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-FIN-001` | Protocol | **Finder_7M24_7M38_Modbus** | [Finder_7M24_7M38_Modbus.pdf](../sources/Finder/Finder_7M24_7M38_Modbus.pdf) | `PDF` | [`MET_Finder_7M24_Generic.csv`](./Finder/7M24/WebdynSunPM/MET_Finder_7M24_Generic.csv)<br>[`MET_Finder_7M38_Generic.csv`](./Finder/7M38/WebdynSunPM/MET_Finder_7M38_Generic.csv) | `7c7c1fb3c8e2f709...` |
| `SRC-FIN-002` | Protocol | **PRT_Modbus_7E_64_68_78_86EN** | [PRT_Modbus_7E_64_68_78_86EN.pdf](../sources/Finder/PRT_Modbus_7E_64_68_78_86EN.pdf) | `PDF` | [`MET_Finder_7E_78_86_Generic.csv`](./Finder/7E_78_86/WebdynSunPM/MET_Finder_7E_78_86_Generic.csv) | `2080406a36145d4e...` |

---

## FoxESS
- **Standard Protocol**: Modbus RTU (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600 bps | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Holding Registers 30000.. / 40000..) | Word Order: Big-Endian
- **Indexed Documents**: `14` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-FOX-001` | Protocol | **EN-Mini-Qube-datasheet-V1.1-20250523-2** | [EN-Mini-Qube-datasheet-V1.1-20250523-2.pdf](../sources/FoxESS/EN-Mini-Qube-datasheet-V1.1-20250523-2.pdf) | `PDF` | *Manufacturer reference* | `82313f3005e103e5...` |
| `SRC-FOX-002` | Protocol | **EN-V-VL-Series-User-Manual-V1.3** | [EN-V-VL-Series-User-Manual-V1.3.pdf](../sources/FoxESS/EN-V-VL-Series-User-Manual-V1.3.pdf) | `PDF` | *Manufacturer reference* | `f095aa9552d3c65b...` |
| `SRC-FOX-003` | Protocol | **FR-R-Series-Datasheet-4.20** | [FR-R-Series-Datasheet-4.20.pdf](../sources/FoxESS/FR-R-Series-Datasheet-4.20.pdf) | `PDF` | *Manufacturer reference* | `7386c63d3c1500ab...` |
| `SRC-FOX-004` | Protocol | **FoxESS Modbus Protocol--20260701 (V1.05.05.00)** | [FoxESS Modbus Protocol--20260701 (V1.05.05.00).pdf](../sources/FoxESS/FoxESS%20Modbus%20Protocol--20260701%20%28V1.05.05.00%29.pdf) | `PDF` | [`INV_FoxESS_Commercial_V1_05_Generic.csv`](./FoxESS/Commercial_V1_05/WebdynSunPM/INV_FoxESS_Commercial_V1_05_Generic.csv) | `2b1642aa345db58c...` |
| `SRC-FOX-005` | Protocol | **FoxESS RSeries xml file** | [FoxESS RSeries xml file.xml](../sources/FoxESS/FoxESS%20RSeries%20xml%20file.xml) | `XML` | *Manufacturer reference* | `1c694144110cb349...` |
| `SRC-FOX-006` | Protocol | **FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie** | [FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf](../sources/FoxESS/FoxESS-P3-5.0-SH-P3-15.0-SH-Oswiadczenie.pdf) | `PDF` | *Manufacturer reference* | `88854af0b5861fdf...` |
| `SRC-FOX-007` | Protocol | **FoxESS_Modbus_Protocol_V1.05.04.00** | [FoxESS_Modbus_Protocol_V1.05.04.00.pdf](../sources/FoxESS/FoxESS_Modbus_Protocol_V1.05.04.00.pdf) | `PDF` | *Manufacturer reference* | `9eb12cd268a56068...` |
| `SRC-FOX-008` | Protocol | **Fox_ESS_MQ2200_User_Manual** | [Fox_ESS_MQ2200_User_Manual.pdf](../sources/FoxESS/Fox_ESS_MQ2200_User_Manual.pdf) | `PDF` | [`BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv`](./FoxESS/Battery_HV_ECS_EP_Mira/WebdynSunPM/BAT_FoxESS_Battery_HV_ECS_EP_Mira_Generic.csv)<br>[`BAT_FoxESS_G_MAX_Generic.csv`](./FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv)<br>[`INV_FoxESS_Commercial_V1_05_Generic.csv`](./FoxESS/Commercial_V1_05/WebdynSunPM/INV_FoxESS_Commercial_V1_05_Generic.csv)<br>[`INV_FoxESS_H1_G1_AC1_Generic.csv`](./FoxESS/H1_G1_AC1/WebdynSunPM/INV_FoxESS_H1_G1_AC1_Generic.csv)<br>[`INV_FoxESS_H1_G2_P1_Generic.csv`](./FoxESS/H1_G2_P1/WebdynSunPM/INV_FoxESS_H1_G2_P1_Generic.csv)<br>*(+5 more files)* | `6c74e049e49c9b28...` |
| `SRC-FOX-009` | Protocol | **G-MAX Communication Protocol modbusTcp-EN-20250425(1)** | [G-MAX Communication Protocol modbusTcp-EN-20250425(1).xlsx](../sources/FoxESS/G-MAX%20Communication%20Protocol%20modbusTcp-EN-20250425%281%29.xlsx) | `XLSX` | [`BAT_FoxESS_G_MAX_Generic.csv`](./FoxESS/G_MAX/WebdynSunPM/BAT_FoxESS_G_MAX_Generic.csv)<br>[`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](./FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) | `e5f95ce99f907db0...` |
| `SRC-FOX-010` | Protocol | **R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08(20260514)** | [R&V&H3plus&GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08(20260514).pdf](../sources/FoxESS/R%26V%26H3plus%26GmaxPlus-_Sunspec_Modbus_FOXESS_V1.08%2820260514%29.pdf) | `PDF` | [`INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv`](./FoxESS/R_V_H3plus_GmaxPlus/WebdynSunPM/INV_FoxESS_R_V_H3plus_GmaxPlus_Generic.csv) | `3ffe46e16904c7dd...` |
| `SRC-FOX-011` | Protocol | **RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO** | [RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md](../sources/FoxESS/RAPPORT_TECHNIQUE_FOXESS_P3_H3_PRO.md) | `MD` | [`INV_FoxESS_P3_H3_Pro_Generic.csv`](./FoxESS/P3_H3_Pro/WebdynSunPM/INV_FoxESS_P3_H3_Pro_Generic.csv) | `9fb69927dda4a1a4...` |
| `SRC-FOX-012` | Protocol | **RSeries - Sunspec_Modbus_FOXESS_V1.06** | [RSeries - Sunspec_Modbus_FOXESS_V1.06.pdf](../sources/FoxESS/RSeries%20-%20Sunspec_Modbus_FOXESS_V1.06.pdf) | `PDF` | [`INV_FoxESS_R_Series_Generic.csv`](./FoxESS/R_Series/WebdynSunPM/INV_FoxESS_R_Series_Generic.csv) | `4c347d2a950f2b60...` |
| `SRC-FOX-013` | Protocol | **RVH3plus- Sunspec_Modbus_FOXESS_V1.07(20250909)** | [RVH3plus- Sunspec_Modbus_FOXESS_V1.07(20250909).pdf](../sources/FoxESS/RVH3plus-%20Sunspec_Modbus_FOXESS_V1.07%2820250909%29.pdf) | `PDF` | *Manufacturer reference* | `0053358acd70b557...` |
| `SRC-FOX-014` | Protocol | **foxess_modbus_upstream_reference** | [foxess_modbus_upstream_reference.json](../sources/FoxESS/foxess_modbus_upstream_reference.json) | `JSON` | *Manufacturer reference* | `946005c670dec3d5...` |

---

## Fronius
- **Standard Protocol**: SunSpec Modbus RTU / TCP (FC 03, 04)
- **Baudrate & Framing**: 9600, 19200 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: SunSpec 40001 (Float or Int+SF model) | Word Order: Big-Endian (Float32 / int16)
- **Indexed Documents**: `26` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-FRO-001` | Protocol | **Argeno_Register_Map** | [Argeno_Register_Map.xlsx](../sources/Fronius/Argeno_Register_Map.xlsx) | `XLSX` | [`INV_Fronius_Argeno_Controls.csv`](./Fronius/Argeno_Controls/WebdynSunPM/INV_Fronius_Argeno_Controls.csv)<br>[`INV_Fronius_Argeno_DER_700.csv`](./Fronius/Argeno_DER_700/WebdynSunPM/INV_Fronius_Argeno_DER_700.csv)<br>[`INV_Fronius_Argeno_SunSpec_Float.csv`](./Fronius/Argeno_SunSpec_Float/WebdynSunPM/INV_Fronius_Argeno_SunSpec_Float.csv)<br>[`INV_Fronius_Argeno_SunSpec_IntSF.csv`](./Fronius/Argeno_SunSpec_IntSF/WebdynSunPM/INV_Fronius_Argeno_SunSpec_IntSF.csv)<br>[`OTH_Fronius_Argeno_Register_Generic.csv`](./Fronius/Argeno_Register/WebdynSunPM/OTH_Fronius_Argeno_Register_Generic.csv) | `a9a49f61a4780979...` |
| `SRC-FRO-002` | Protocol | **EvtVnd1-4_Primo** | [EvtVnd1-4_Primo.csv](../sources/Fronius/EvtVnd1-4_Primo.csv) | `CSV` | [`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `e5531024a8755005...` |
| `SRC-FRO-003` | Protocol | **EvtVnd1-4_Symo** | [EvtVnd1-4_Symo.csv](../sources/Fronius/EvtVnd1-4_Symo.csv) | `CSV` | [`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `d1181909b9049608...` |
| `SRC-FRO-004` | Protocol | **Fronius Datamanager Modbus TCP & RTU(System monitoring)[42,0410,2049 010-15022017]** | [Fronius Datamanager Modbus TCP & RTU(System monitoring)[42,0410,2049 010-15022017].pdf](../sources/Fronius/Fronius%20Datamanager%20Modbus%20TCP%20%26%20RTU%28System%20monitoring%29%5B42%2C0410%2C2049%20010-15022017%5D.pdf) | `PDF` | *Manufacturer reference* | `dd60bdca293b3b56...` |
| `SRC-FRO-005` | Protocol | **Fronius-TAURO-ECO-50-and-100-3-P-Installation-and-Operation-Manual-EN** | [Fronius-TAURO-ECO-50-and-100-3-P-Installation-and-Operation-Manual-EN.pdf](../sources/Fronius/Fronius-TAURO-ECO-50-and-100-3-P-Installation-and-Operation-Manual-EN.pdf) | `PDF` | [`INV_Fronius_Tauro_50-3-D_Generic.csv`](./Fronius/Tauro_50-3-D/WebdynSunPM/INV_Fronius_Tauro_50-3-D_Generic.csv)<br>[`INV_Fronius_Tauro_ECO_Generic.csv`](./Fronius/Tauro_ECO/WebdynSunPM/INV_Fronius_Tauro_ECO_Generic.csv)<br>[`INV_Fronius_Tauro_Inverter_Generic.csv`](./Fronius/Tauro_Inverter/WebdynSunPM/INV_Fronius_Tauro_Inverter_Generic.csv) | `2a543c8a4a1fd8d5...` |
| `SRC-FRO-006` | Protocol | **Gen24_Primo_Symo_Inverter_Register_Map_Float** | [Gen24_Primo_Symo_Inverter_Register_Map_Float.xlsx](../sources/Fronius/Gen24_Primo_Symo_Inverter_Register_Map_Float.xlsx) | `XLSX` | [`INV_Fronius_Gen24_Primo_Float.csv`](./Fronius/Gen24_Primo_Float/WebdynSunPM/INV_Fronius_Gen24_Primo_Float.csv)<br>[`INV_Fronius_Gen24_Symo_Float.csv`](./Fronius/Gen24_Symo_Float/WebdynSunPM/INV_Fronius_Gen24_Symo_Float.csv)<br>[`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `bcea32ab7dfcc5b2...` |
| `SRC-FRO-007` | Protocol | **Gen24_Primo_Symo_Inverter_Register_Map_Float_storage** | [Gen24_Primo_Symo_Inverter_Register_Map_Float_storage.xlsx](../sources/Fronius/Gen24_Primo_Symo_Inverter_Register_Map_Float_storage.xlsx) | `XLSX` | [`INV_Fronius_Gen24_Primo_Symo_Storage_Float.csv`](./Fronius/Gen24_Primo_Symo_Storage_Float/WebdynSunPM/INV_Fronius_Gen24_Primo_Symo_Storage_Float.csv)<br>[`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `0803c6dfcafdf5ba...` |
| `SRC-FRO-008` | Protocol | **Gen24_Primo_Symo_Inverter_Register_Map_Int&SF** | [Gen24_Primo_Symo_Inverter_Register_Map_Int&SF.xlsx](../sources/Fronius/Gen24_Primo_Symo_Inverter_Register_Map_Int%26SF.xlsx) | `XLSX` | [`INV_Fronius_Gen24_Primo_IntSF.csv`](./Fronius/Gen24_Primo_IntSF/WebdynSunPM/INV_Fronius_Gen24_Primo_IntSF.csv)<br>[`INV_Fronius_Gen24_Symo_IntSF.csv`](./Fronius/Gen24_Symo_IntSF/WebdynSunPM/INV_Fronius_Gen24_Symo_IntSF.csv)<br>[`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `902414a1f1a3ab05...` |
| `SRC-FRO-009` | Protocol | **Gen24_Primo_Symo_Inverter_Register_Map_Int&SF_storage** | [Gen24_Primo_Symo_Inverter_Register_Map_Int&SF_storage.xlsx](../sources/Fronius/Gen24_Primo_Symo_Inverter_Register_Map_Int%26SF_storage.xlsx) | `XLSX` | [`INV_Fronius_Gen24_Primo_Symo_Storage_IntSF.csv`](./Fronius/Gen24_Primo_Symo_Storage_IntSF/WebdynSunPM/INV_Fronius_Gen24_Primo_Symo_Storage_IntSF.csv)<br>[`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `485341911bb3644d...` |
| `SRC-FRO-010` | Protocol | **IG_Sensor_Card_Register_Map_Float_and_Int&SF_v1.0** | [IG_Sensor_Card_Register_Map_Float_and_Int&SF_v1.0.xlsx](../sources/Fronius/IG_Sensor_Card_Register_Map_Float_and_Int%26SF_v1.0.xlsx) | `XLSX` | [`SEN_Fronius_IG_Sensor_Card_SunSpec.csv`](./Fronius/IG_Sensor_Card_SunSpec/WebdynSunPM/SEN_Fronius_IG_Sensor_Card_SunSpec.csv) | `42dd22311ec7512b...` |
| `SRC-FRO-011` | Protocol | **IG_String_Control_Register_Map_Float_and_Int&SF_v1.0** | [IG_String_Control_Register_Map_Float_and_Int&SF_v1.0.xlsx](../sources/Fronius/IG_String_Control_Register_Map_Float_and_Int%26SF_v1.0.xlsx) | `XLSX` | [`OTH_Fronius_IG_String_Control_SunSpec.csv`](./Fronius/IG_String_Control_SunSpec/WebdynSunPM/OTH_Fronius_IG_String_Control_SunSpec.csv)<br>[`OTH_Fronius_IG_String_Generic.csv`](./Fronius/IG_String/WebdynSunPM/OTH_Fronius_IG_String_Generic.csv) | `6ebb162633e84721...` |
| `SRC-FRO-012` | Protocol | **Primo_State_Codes** | [Primo_State_Codes.csv](../sources/Fronius/Primo_State_Codes.csv) | `CSV` | [`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `f7bf2b427fdd0135...` |
| `SRC-FRO-013` | Protocol | **Smart_Meter_Register_Map_Float** | [Smart_Meter_Register_Map_Float.xlsx](../sources/Fronius/Smart_Meter_Register_Map_Float.xlsx) | `XLSX` | [`MET_Fronius_SmartMeter_TS_Generic.csv`](./Fronius/SmartMeter_TS/WebdynSunPM/MET_Fronius_SmartMeter_TS_Generic.csv)<br>[`MET_Fronius_Smart_Meter_1Ph_Float.csv`](./Fronius/Smart_Meter_1Ph_Float/WebdynSunPM/MET_Fronius_Smart_Meter_1Ph_Float.csv)<br>[`MET_Fronius_Smart_Meter_3Ph_Float.csv`](./Fronius/Smart_Meter_3Ph_Float/WebdynSunPM/MET_Fronius_Smart_Meter_3Ph_Float.csv) | `eea65f2c1d15bbae...` |
| `SRC-FRO-014` | Protocol | **Symo_State_Codes** | [Symo_State_Codes.csv](../sources/Fronius/Symo_State_Codes.csv) | `CSV` | [`INV_Fronius_Symo_Primo_Gen24_Generic.csv`](./Fronius/Symo_Primo_Gen24/WebdynSunPM/INV_Fronius_Symo_Primo_Gen24_Generic.csv) | `9f95d5fe5e4361a1...` |
| `SRC-FRO-015` | Protocol | **Tauro_ECO_Inverter_Register_Map_Float** | [Tauro_ECO_Inverter_Register_Map_Float.xlsx](../sources/Fronius/Tauro_ECO_Inverter_Register_Map_Float.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Tauro_50-3-D_Generic.csv`](./Fronius/Tauro_50-3-D/WebdynSunPM/INV_Fronius_Tauro_50-3-D_Generic.csv)<br>[`INV_Fronius_Tauro_ECO_Float.csv`](./Fronius/Tauro_ECO_Float/WebdynSunPM/INV_Fronius_Tauro_ECO_Float.csv)<br>[`INV_Fronius_Tauro_ECO_Generic.csv`](./Fronius/Tauro_ECO/WebdynSunPM/INV_Fronius_Tauro_ECO_Generic.csv)<br>[`INV_Fronius_Tauro_Inverter_Generic.csv`](./Fronius/Tauro_Inverter/WebdynSunPM/INV_Fronius_Tauro_Inverter_Generic.csv) | `d37f95d98fabd7ef...` |
| `SRC-FRO-016` | Protocol | **Tauro_ECO_Inverter_Register_Map_Int&SF** | [Tauro_ECO_Inverter_Register_Map_Int&SF.xlsx](../sources/Fronius/Tauro_ECO_Inverter_Register_Map_Int%26SF.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Tauro_50-3-D_Generic.csv`](./Fronius/Tauro_50-3-D/WebdynSunPM/INV_Fronius_Tauro_50-3-D_Generic.csv)<br>[`INV_Fronius_Tauro_ECO_Generic.csv`](./Fronius/Tauro_ECO/WebdynSunPM/INV_Fronius_Tauro_ECO_Generic.csv)<br>[`INV_Fronius_Tauro_ECO_IntSF.csv`](./Fronius/Tauro_ECO_IntSF/WebdynSunPM/INV_Fronius_Tauro_ECO_IntSF.csv)<br>[`INV_Fronius_Tauro_Inverter_Generic.csv`](./Fronius/Tauro_Inverter/WebdynSunPM/INV_Fronius_Tauro_Inverter_Generic.csv) | `46bce055866baaf2...` |
| `SRC-FRO-017` | Protocol | **Tauro_Inverter_Register_Map_Float** | [Tauro_Inverter_Register_Map_Float.xlsx](../sources/Fronius/Tauro_Inverter_Register_Map_Float.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Tauro_50-3-D_Generic.csv`](./Fronius/Tauro_50-3-D/WebdynSunPM/INV_Fronius_Tauro_50-3-D_Generic.csv)<br>[`INV_Fronius_Tauro_ECO_Generic.csv`](./Fronius/Tauro_ECO/WebdynSunPM/INV_Fronius_Tauro_ECO_Generic.csv)<br>[`INV_Fronius_Tauro_Inverter_Generic.csv`](./Fronius/Tauro_Inverter/WebdynSunPM/INV_Fronius_Tauro_Inverter_Generic.csv)<br>[`INV_Fronius_Tauro_Verto_3MPPT_Float.csv`](./Fronius/Tauro_Verto_3MPPT_Float/WebdynSunPM/INV_Fronius_Tauro_Verto_3MPPT_Float.csv) | `b80541884da817c0...` |
| `SRC-FRO-018` | Protocol | **Tauro_Inverter_Register_Map_Int&SF** | [Tauro_Inverter_Register_Map_Int&SF.xlsx](../sources/Fronius/Tauro_Inverter_Register_Map_Int%26SF.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Tauro_50-3-D_Generic.csv`](./Fronius/Tauro_50-3-D/WebdynSunPM/INV_Fronius_Tauro_50-3-D_Generic.csv)<br>[`INV_Fronius_Tauro_ECO_Generic.csv`](./Fronius/Tauro_ECO/WebdynSunPM/INV_Fronius_Tauro_ECO_Generic.csv)<br>[`INV_Fronius_Tauro_Inverter_Generic.csv`](./Fronius/Tauro_Inverter/WebdynSunPM/INV_Fronius_Tauro_Inverter_Generic.csv)<br>[`INV_Fronius_Tauro_Verto_3MPPT_IntSF.csv`](./Fronius/Tauro_Verto_3MPPT_IntSF/WebdynSunPM/INV_Fronius_Tauro_Verto_3MPPT_IntSF.csv) | `3f70872a5a6cc5b1...` |
| `SRC-FRO-019` | Protocol | **Verto_Inverter_Register_Map_3MPPT_Float** | [Verto_Inverter_Register_Map_3MPPT_Float.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_3MPPT_Float.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Tauro_Verto_3MPPT_Float.csv`](./Fronius/Tauro_Verto_3MPPT_Float/WebdynSunPM/INV_Fronius_Tauro_Verto_3MPPT_Float.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `bbf3e7fb209716ee...` |
| `SRC-FRO-020` | Protocol | **Verto_Inverter_Register_Map_3MPPT_Float_storage** | [Verto_Inverter_Register_Map_3MPPT_Float_storage.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_3MPPT_Float_storage.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Verto_3MPPT_Storage_Float.csv`](./Fronius/Verto_3MPPT_Storage_Float/WebdynSunPM/INV_Fronius_Verto_3MPPT_Storage_Float.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `466e7dfeaebf0a97...` |
| `SRC-FRO-021` | Protocol | **Verto_Inverter_Register_Map_3MPPT_Int&SF** | [Verto_Inverter_Register_Map_3MPPT_Int&SF.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_3MPPT_Int%26SF.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Tauro_Verto_3MPPT_IntSF.csv`](./Fronius/Tauro_Verto_3MPPT_IntSF/WebdynSunPM/INV_Fronius_Tauro_Verto_3MPPT_IntSF.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `516557e0e6c0f791...` |
| `SRC-FRO-022` | Protocol | **Verto_Inverter_Register_Map_3MPPT_Int&SF_storage** | [Verto_Inverter_Register_Map_3MPPT_Int&SF_storage.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_3MPPT_Int%26SF_storage.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Verto_3MPPT_Storage_IntSF.csv`](./Fronius/Verto_3MPPT_Storage_IntSF/WebdynSunPM/INV_Fronius_Verto_3MPPT_Storage_IntSF.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `893d621d0ec82753...` |
| `SRC-FRO-023` | Protocol | **Verto_Inverter_Register_Map_4MPPT_Float** | [Verto_Inverter_Register_Map_4MPPT_Float.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_4MPPT_Float.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Verto_4MPPT_Float.csv`](./Fronius/Verto_4MPPT_Float/WebdynSunPM/INV_Fronius_Verto_4MPPT_Float.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `b20a280d50b25fc7...` |
| `SRC-FRO-024` | Protocol | **Verto_Inverter_Register_Map_4MPPT_Float_storage** | [Verto_Inverter_Register_Map_4MPPT_Float_storage.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_4MPPT_Float_storage.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_Float.csv`](./Fronius/SunSpec_Controls_Float/WebdynSunPM/INV_Fronius_SunSpec_Controls_Float.csv)<br>[`INV_Fronius_Verto_4MPPT_Storage_Float.csv`](./Fronius/Verto_4MPPT_Storage_Float/WebdynSunPM/INV_Fronius_Verto_4MPPT_Storage_Float.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `32307174840672e0...` |
| `SRC-FRO-025` | Protocol | **Verto_Inverter_Register_Map_4MPPT_Int&SF** | [Verto_Inverter_Register_Map_4MPPT_Int&SF.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_4MPPT_Int%26SF.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Verto_4MPPT_IntSF.csv`](./Fronius/Verto_4MPPT_IntSF/WebdynSunPM/INV_Fronius_Verto_4MPPT_IntSF.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `84e7474767238ef0...` |
| `SRC-FRO-026` | Protocol | **Verto_Inverter_Register_Map_4MPPT_Int&SF_storage** | [Verto_Inverter_Register_Map_4MPPT_Int&SF_storage.xlsx](../sources/Fronius/Verto_Inverter_Register_Map_4MPPT_Int%26SF_storage.xlsx) | `XLSX` | [`INV_Fronius_SunSpec_Controls_IntSF.csv`](./Fronius/SunSpec_Controls_IntSF/WebdynSunPM/INV_Fronius_SunSpec_Controls_IntSF.csv)<br>[`INV_Fronius_Verto_4MPPT_Storage_IntSF.csv`](./Fronius/Verto_4MPPT_Storage_IntSF/WebdynSunPM/INV_Fronius_Verto_4MPPT_Storage_IntSF.csv)<br>[`INV_Fronius_Verto_Inverter_Generic.csv`](./Fronius/Verto_Inverter/WebdynSunPM/INV_Fronius_Verto_Inverter_Generic.csv) | `368f752b56e1d4d9...` |

---

## GoodWe
- **Standard Protocol**: Modbus RTU / TCP / SunSpec (FC 03, 06, 16)
- **Baudrate & Framing**: 9600 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based / Register 0x0100.. / 0x8000.. | Word Order: Big-Endian
- **Indexed Documents**: `14` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-GOO-001` | Protocol | **20220125_SCB3000-IEC104 data list_20220223** | [20220125_SCB3000-IEC104 data list_20220223.xlsx](../sources/GoodWe/20220125_SCB3000-IEC104%20data%20list_20220223.xlsx) | `XLSX` | [`COM_GoodWe_SCB3000_Generic.csv`](./GoodWe/SCB3000/WebdynSunPM/COM_GoodWe_SCB3000_Generic.csv) | `2df72e8904e56c01...` |
| `SRC-GOO-002` | Protocol | **EzLogger Pro RS485 104 Protocol Instruction** | [EzLogger Pro RS485 104 Protocol Instruction.pdf](../sources/GoodWe/EzLogger%20Pro%20RS485%20104%20Protocol%20Instruction.pdf) | `PDF` | [`COM_GoodWe_EzLogger_Pro_Generic.csv`](./GoodWe/EzLogger_Pro/WebdynSunPM/COM_GoodWe_EzLogger_Pro_Generic.csv) | `28015e0f15531c4e...` |
| `SRC-GOO-003` | Protocol | **Ezlogger MODBUS Interface Description 0306** | [Ezlogger MODBUS Interface Description 0306.pdf](../sources/GoodWe/Ezlogger%20MODBUS%20Interface%20Description%200306.pdf) | `PDF` | [`COM_GoodWe_EzLogger_Pro_Generic.csv`](./GoodWe/EzLogger_Pro/WebdynSunPM/COM_GoodWe_EzLogger_Pro_Generic.csv) | `a43212a6265c8e3f...` |
| `SRC-GOO-004` | Protocol | **Ezlogger3000 MODBUS Interface Description V1 (002)_old** | [Ezlogger3000 MODBUS Interface Description V1 (002)_old.pdf](../sources/GoodWe/Ezlogger3000%20MODBUS%20Interface%20Description%20V1%20%28002%29_old.pdf) | `PDF` | [`COM_GoodWe_EzLogger_Pro_Generic.csv`](./GoodWe/EzLogger_Pro/WebdynSunPM/COM_GoodWe_EzLogger_Pro_Generic.csv) | `28b8326439183f3c...` |
| `SRC-GOO-005` | Protocol | **Ezlogger3000_Modbustcp_Ezlogger_MODBUS_Interface_Description** | [Ezlogger3000_Modbustcp_Ezlogger_MODBUS_Interface_Description.pdf](../sources/GoodWe/Ezlogger3000_Modbustcp_Ezlogger_MODBUS_Interface_Description.pdf) | `PDF` | [`COM_GoodWe_EzLogger_Pro_Generic.csv`](./GoodWe/EzLogger_Pro/WebdynSunPM/COM_GoodWe_EzLogger_Pro_Generic.csv) | `dfc43ff9c13d9a99...` |
| `SRC-GOO-006` | Protocol | **GOODWE_three_phase_grid-tied_inverter_PICS** | [GOODWE_three_phase_grid-tied_inverter_PICS.xlsx](../sources/GoodWe/GOODWE_three_phase_grid-tied_inverter_PICS.xlsx) | `XLSX` | [`INV_GoodWe_ThreePhase_Controls.csv`](./GoodWe/ThreePhase_Controls/WebdynSunPM/INV_GoodWe_ThreePhase_Controls.csv)<br>[`INV_GoodWe_ThreePhase_Generic.csv`](./GoodWe/ThreePhase/WebdynSunPM/INV_GoodWe_ThreePhase_Generic.csv)<br>[`INV_GoodWe_ThreePhase_SunSpec.csv`](./GoodWe/ThreePhase_SunSpec/WebdynSunPM/INV_GoodWe_ThreePhase_SunSpec.csv) | `4a83942ca18b183f...` |
| `SRC-GOO-007` | Protocol | **GW_Ezlogger Pro_User Manual-EN** | [GW_Ezlogger Pro_User Manual-EN.pdf](../sources/GoodWe/GW_Ezlogger%20Pro_User%20Manual-EN.pdf) | `PDF` | [`COM_GoodWe_EzLogger_Pro_Generic.csv`](./GoodWe/EzLogger_Pro/WebdynSunPM/COM_GoodWe_EzLogger_Pro_Generic.csv) | `3c55a5a4bc9901a1...` |
| `SRC-GOO-008` | Protocol | **GoodWe grid-tied HT-series Modbus Protocol-customer version_V1.3** | [GoodWe grid-tied HT-series Modbus Protocol-customer version_V1.3.pdf](../sources/GoodWe/GoodWe%20grid-tied%20HT-series%20Modbus%20Protocol-customer%20version_V1.3.pdf) | `PDF` | [`INV_GoodWe_HT1100_Generic.csv`](./GoodWe/HT1100/WebdynSunPM/INV_GoodWe_HT1100_Generic.csv)<br>[`INV_GoodWe_HT1500_Generic.csv`](./GoodWe/HT1500/WebdynSunPM/INV_GoodWe_HT1500_Generic.csv)<br>[`INV_GoodWe_HT_Series_Generic.csv`](./GoodWe/HT_Series/WebdynSunPM/INV_GoodWe_HT_Series_Generic.csv) | `f9ff45d92ff20def...` |
| `SRC-GOO-009` | Protocol | **GoodWe grid-tied MTG2SMTSDTG2MSDNSXS Series Modbus Protocol-Costomer Ver1.6** | [GoodWe grid-tied MTG2SMTSDTG2MSDNSXS Series Modbus Protocol-Costomer Ver1.6.pdf](../sources/GoodWe/GoodWe%20grid-tied%20MTG2SMTSDTG2MSDNSXS%20Series%20Modbus%20Protocol-Costomer%20Ver1.6.pdf) | `PDF` | [`INV_GoodWe_MS_DNS_Generic.csv`](./GoodWe/MS_DNS/WebdynSunPM/INV_GoodWe_MS_DNS_Generic.csv)<br>[`INV_GoodWe_MT_series_Generic.csv`](./GoodWe/MT_series/WebdynSunPM/INV_GoodWe_MT_series_Generic.csv)<br>[`INV_GoodWe_SDTG2_Generic.csv`](./GoodWe/SDTG2/WebdynSunPM/INV_GoodWe_SDTG2_Generic.csv)<br>[`INV_GoodWe_SDT_G2_Generic.csv`](./GoodWe/SDT_G2/WebdynSunPM/INV_GoodWe_SDT_G2_Generic.csv) | `162292750f5e1c1b...` |
| `SRC-GOO-010` | Protocol | **GoodWe grid-tied MTG2SMTSDTG2MSDNSXS Series Modbus Protocol-Costomer Version_V1.1 230301 (5)** | [GoodWe grid-tied MTG2SMTSDTG2MSDNSXS Series Modbus Protocol-Costomer Version_V1.1 230301 (5).pdf](../sources/GoodWe/GoodWe%20grid-tied%20MTG2SMTSDTG2MSDNSXS%20Series%20Modbus%20Protocol-Costomer%20Version_V1.1%20230301%20%285%29.pdf) | `PDF` | [`INV_GoodWe_MT_SMT_SDT_G2_V1_1_Generic.csv`](./GoodWe/MT_SMT_SDT_G2_V1_1/WebdynSunPM/INV_GoodWe_MT_SMT_SDT_G2_V1_1_Generic.csv) | `ba3540286013d581...` |
| `SRC-GOO-011` | Protocol | **GoodWe grid-tied SMT60K-G2 SMT80K  GT-series Modubus Protocol-customer version_V1.2_Malik Ding_20251013** | [GoodWe grid-tied SMT60K-G2 SMT80K  GT-series Modubus Protocol-customer version_V1.2_Malik Ding_20251013.pdf](../sources/GoodWe/GoodWe%20grid-tied%20SMT60K-G2%20SMT80K%20%20GT-series%20Modubus%20Protocol-customer%20version_V1.2_Malik%20Ding_20251013.pdf) | `PDF` | [`INV_GoodWe_SMT50K_SMT60K_Generic.csv`](./GoodWe/SMT50K_SMT60K/WebdynSunPM/INV_GoodWe_SMT50K_SMT60K_Generic.csv) | `895823e1dc7ec13a...` |
| `SRC-GOO-012` | Protocol | **Modbus_Protocol_Hybrid_(ARM105)_V2.5_(ES,EM,SBP,BP)** | [Modbus_Protocol_Hybrid_(ARM105)_V2.5_(ES,EM,SBP,BP).pdf](../sources/GoodWe/Modbus_Protocol_Hybrid_%28ARM105%29_V2.5_%28ES%2CEM%2CSBP%2CBP%29.pdf) | `PDF` | [`INV_GoodWe_ES-EM-SBP-BP_Generic.csv`](./GoodWe/ES-EM-SBP-BP/WebdynSunPM/INV_GoodWe_ES-EM-SBP-BP_Generic.csv) | `888b1547a59c9cf1...` |
| `SRC-GOO-013` | Protocol | **Modbus_Protocol_Hybrid_(ARM205)_V1.9(ET,EH,BT,BH,EHB,AES,ABP,BTC) 20210726** | [Modbus_Protocol_Hybrid_(ARM205)_V1.9(ET,EH,BT,BH,EHB,AES,ABP,BTC) 20210726.pdf](../sources/GoodWe/Modbus_Protocol_Hybrid_%28ARM205%29_V1.9%28ET%2CEH%2CBT%2CBH%2CEHB%2CAES%2CABP%2CBTC%29%2020210726.pdf) | `PDF` | [`INV_GoodWe_ET_EH_Generic.csv`](./GoodWe/ET_EH/WebdynSunPM/INV_GoodWe_ET_EH_Generic.csv)<br>[`INV_GoodWe_ET_Series_Generic.csv`](./GoodWe/ET_Series/WebdynSunPM/INV_GoodWe_ET_Series_Generic.csv) | `9d2e03a1cb44b6b6...` |
| `SRC-GOO-014` | Protocol | **on grid errormassage(SMT,MT G2,HT)** | [on grid errormassage(SMT,MT G2,HT).xlsx](../sources/GoodWe/on%20grid%20errormassage%28SMT%2CMT%20G2%2CHT%29.xlsx) | `XLSX` | *Manufacturer reference* | `720e9584f924302b...` |

---

## Greenheiss
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-GRE-001` | Protocol | **GH-I Style & GH-IT 2M Modbus Communication Protocol** | [GH-I Style & GH-IT 2M Modbus Communication Protocol.pdf](../sources/Greenheiss/GH-I%20Style%20%26%20GH-IT%202M%20Modbus%C2%A0Communication%C2%A0Protocol.pdf) | `PDF` | [`INV_Greenheiss_GH-I_Style_Generic.csv`](./Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv) | `f11710d8bfedc7a8...` |
| `SRC-GRE-002` | Protocol | **GH-I Style & GH-IT 2M Modbus Communication Protocol** | [GH-I Style & GH-IT 2M Modbus Communication Protocol.xlsx](../sources/Greenheiss/GH-I%20Style%20%26%20GH-IT%202M%20Modbus%C2%A0Communication%C2%A0Protocol.xlsx) | `XLSX` | [`INV_Greenheiss_GH-I_Style_Generic.csv`](./Greenheiss/GH-I_Style/WebdynSunPM/INV_Greenheiss_GH-I_Style_Generic.csv) | `64b7fdcdebcae219...` |

---

## Growatt
- **Standard Protocol**: Modbus RTU (FC 03, 04, 06)
- **Baudrate & Framing**: 9600, 115200 bps | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Holding Registers 0.. / Input Registers 0..) | Word Order: Big-Endian
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-GRO-001` | Protocol | **Growatt PV Inverter Modbus RS485 RTU Protocol V3 14** | [Growatt PV Inverter Modbus RS485 RTU Protocol V3 14.pdf](../sources/Growatt/Growatt%20PV%20Inverter%20Modbus%20RS485%20RTU%20Protocol%20V3%2014.pdf) | `PDF` | [`INV_Growatt_PV_Inverter_Generic.csv`](./Growatt/PV_Inverter/WebdynSunPM/INV_Growatt_PV_Inverter_Generic.csv) | `599cb825d3e8f83f...` |

---

## Hager
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-HAG-001` | Protocol | **Hager_Modbus_Table_Summary** | [Hager_Modbus_Table_Summary.pdf](../sources/Hager/Hager_Modbus_Table_Summary.pdf) | `PDF` | [`MET_Hager_ECR140D_1P_Generic.csv`](./Hager/ECR140D_1P/WebdynSunPM/MET_Hager_ECR140D_1P_Generic.csv)<br>[`MET_Hager_ECR180T_3x1P_Generic.csv`](./Hager/ECR180T_3x1P/WebdynSunPM/MET_Hager_ECR180T_3x1P_Generic.csv)<br>[`MET_Hager_ECR380D_3P_Generic.csv`](./Hager/ECR380D_3P/WebdynSunPM/MET_Hager_ECR380D_3P_Generic.csv) | `28bb221edf8be0e1...` |

---

## Hoymiles
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-HOY-001` | Protocol | **Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2** | [Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf](../sources/Hoymiles/Technical-Note-Modbus-implementation-using-3Gen-DTU-Pro-V1.2.pdf) | `PDF` | [`COM_Hoymiles_GENERIC_Generic.csv`](./Hoymiles/GENERIC/WebdynSunPM/COM_Hoymiles_GENERIC_Generic.csv)<br>[`INV_Hoymiles_MICRO_Generic.csv`](./Hoymiles/MICRO/WebdynSunPM/INV_Hoymiles_MICRO_Generic.csv)<br>[`MET_Hoymiles_METER_Generic.csv`](./Hoymiles/METER/WebdynSunPM/MET_Hoymiles_METER_Generic.csv) | `cfa8a751dcb878b9...` |

---

## Huawei
- **Standard Protocol**: Modbus RTU / TCP (FC 03, 06, 16)
- **Baudrate & Framing**: 9600, 19200 bps (RS485) / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Holding Registers 30000.. / 40000..) | Word Order: Big-Endian (AB CD)
- **Indexed Documents**: `33` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-HUA-001` | Protocol | **01. Fiche technique LUNA2000-S1** | [01. Fiche technique LUNA2000-S1.pdf](../sources/Huawei/01.%20Fiche%20technique%20LUNA2000-S1.pdf) | `PDF` | [`BAT_Huawei_LUNA2000C_Generic.csv`](./Huawei/LUNA2000C/WebdynSunPM/BAT_Huawei_LUNA2000C_Generic.csv)<br>[`BAT_Huawei_LUNA2000_Generic.csv`](./Huawei/LUNA2000/WebdynSunPM/BAT_Huawei_LUNA2000_Generic.csv) | `2c7233ea0dfd5af1...` |
| `SRC-HUA-002` | Protocol | **DTSU666-H 100 A and 250 A Smart Power Sensor User Manual** | [DTSU666-H 100 A and 250 A Smart Power Sensor User Manual.pdf](../sources/Huawei/DTSU666-H%20100%20A%20and%20250%20A%20Smart%20Power%20Sensor%20User%20Manual.pdf) | `PDF` | [`MET_Huawei_DTSU666_H_Generic.csv`](./Huawei/DTSU666_H/WebdynSunPM/MET_Huawei_DTSU666_H_Generic.csv) | `6333c9370a82ea88...` |
| `SRC-HUA-003` | Protocol | **INV_Huawei_SUN2000MC_V200R023C00InterfaceDefinitions_issue01_2023** | [INV_Huawei_SUN2000MC_V200R023C00InterfaceDefinitions_issue01_2023.csv](../sources/Huawei/INV_Huawei_SUN2000MC_V200R023C00InterfaceDefinitions_issue01_2023.csv) | `CSV` | [`INV_Huawei_INV_Generic.csv`](./Huawei/INV/WebdynSunPM/INV_Huawei_INV_Generic.csv) | `fc7f7a68be38dba4...` |
| `SRC-HUA-004` | Protocol | **LUNA2000C Modbus Port Definitions** | [LUNA2000C Modbus Port Definitions.pdf](../sources/Huawei/LUNA2000C%20Modbus%20Port%20Definitions.pdf) | `PDF` | [`BAT_Huawei_LUNA2000C_Generic.csv`](./Huawei/LUNA2000C/WebdynSunPM/BAT_Huawei_LUNA2000C_Generic.csv)<br>[`BAT_Huawei_LUNA2000_Generic.csv`](./Huawei/LUNA2000/WebdynSunPM/BAT_Huawei_LUNA2000_Generic.csv)<br>[`BAT_Huawei_Luna_2000_Generic.csv`](./Huawei/Luna_2000/WebdynSunPM/BAT_Huawei_Luna_2000_Generic.csv) | `e41c774e2e645eb1...` |
| `SRC-HUA-005` | Protocol | **Manuel d'utilisation Smart Power Control System LUNA2000-100KTL-M1** | [Manuel d'utilisation Smart Power Control System LUNA2000-100KTL-M1.pdf](../sources/Huawei/Manuel%20d%27utilisation%20Smart%20Power%20Control%20System%20LUNA2000-100KTL-M1.pdf) | `PDF` | [`BAT_Huawei_LUNA2000C_Generic.csv`](./Huawei/LUNA2000C/WebdynSunPM/BAT_Huawei_LUNA2000C_Generic.csv)<br>[`BAT_Huawei_LUNA2000_Generic.csv`](./Huawei/LUNA2000/WebdynSunPM/BAT_Huawei_LUNA2000_Generic.csv)<br>[`INV_Huawei_SmartLogger_Generic.csv`](./Huawei/SmartLogger/WebdynSunPM/INV_Huawei_SmartLogger_Generic.csv)<br>[`MET_Huawei_Power_Generic.csv`](./Huawei/Power/WebdynSunPM/MET_Huawei_Power_Generic.csv) | `2099fe56c2604955...` |
| `SRC-HUA-006` | Protocol | **Manuel d'utilisation Smart String ESS LUNA2000-(97KWH-1H1, 129KWH-2H1, 161KWH-2H1, 200KWH-2H1)** | [Manuel d'utilisation Smart String ESS LUNA2000-(97KWH-1H1, 129KWH-2H1, 161KWH-2H1, 200KWH-2H1).pdf](../sources/Huawei/Manuel%20d%27utilisation%20Smart%20String%20ESS%20LUNA2000-%2897KWH-1H1%2C%20129KWH-2H1%2C%20161KWH-2H1%2C%20200KWH-2H1%29.pdf) | `PDF` | [`BAT_Huawei_LUNA2000C_Generic.csv`](./Huawei/LUNA2000C/WebdynSunPM/BAT_Huawei_LUNA2000C_Generic.csv)<br>[`BAT_Huawei_LUNA2000_Generic.csv`](./Huawei/LUNA2000/WebdynSunPM/BAT_Huawei_LUNA2000_Generic.csv)<br>[`INV_Huawei_SmartLogger_Generic.csv`](./Huawei/SmartLogger/WebdynSunPM/INV_Huawei_SmartLogger_Generic.csv) | `0212f1ce5f5ee389...` |
| `SRC-HUA-007` | Protocol | **SUN2000 33-40 KTL MODBUS Interface Definitions** | [SUN2000 33-40 KTL MODBUS Interface Definitions.pdf](../sources/Huawei/SUN2000%2033-40%20KTL%20MODBUS%20Interface%20Definitions.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `58a26caac247eb35...` |
| `SRC-HUA-008` | Protocol | **SUN2000 364233-A MODBUS Interface Definitions-20170731 (002)** | [SUN2000 364233-A MODBUS Interface Definitions-20170731 (002).pdf](../sources/Huawei/SUN2000%20364233-A%20MODBUS%20Interface%20Definitions-20170731%20%28002%29.pdf) | `PDF` | [`INV_Huawei_364233-A_Generic.csv`](./Huawei/364233-A/WebdynSunPM/INV_Huawei_364233-A_Generic.csv)<br>[`INV_Huawei_364233-A_noBF_Generic.csv`](./Huawei/364233-A_noBF/WebdynSunPM/INV_Huawei_364233-A_noBF_Generic.csv)<br>[`INV_Huawei_Modbus_364233-A_Generic.csv`](./Huawei/Modbus_364233-A/WebdynSunPM/INV_Huawei_Modbus_364233-A_Generic.csv)<br>[`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>*(+5 more files)* | `694111e724438408...` |
| `SRC-HUA-009` | Protocol | **SUN2000 8 10121517202328KTL MODBUS Interface Definitions** | [SUN2000 8 10121517202328KTL MODBUS Interface Definitions.pdf](../sources/Huawei/SUN2000%208%2010121517202328KTL%20MODBUS%20Interface%20Definitions.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `00a2123edcbc082f...` |
| `SRC-HUA-010` | Protocol | **SUN2000-(12KTL-25KTL)-M5 Series User Manual** | [SUN2000-(12KTL-25KTL)-M5 Series User Manual.pdf](../sources/Huawei/SUN2000-%2812KTL-25KTL%29-M5%20Series%20User%20Manual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `26913489d6e40588...` |
| `SRC-HUA-011` | Protocol | **SUN2000-(29.9KTL, 33KTL-A, 36KTL, 42KTL) User Manual** | [SUN2000-(29.9KTL, 33KTL-A, 36KTL, 42KTL) User Manual.pdf](../sources/Huawei/SUN2000-%2829.9KTL%2C%2033KTL-A%2C%2036KTL%2C%2042KTL%29%20User%20Manual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `8803ffc1fd34b801...` |
| `SRC-HUA-012` | Protocol | **SUN2000-(30K, 40K)-MC0 Series User Manual** | [SUN2000-(30K, 40K)-MC0 Series User Manual.pdf](../sources/Huawei/SUN2000-%2830K%2C%2040K%29-MC0%20Series%20User%20Manual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `9d481972fb8de195...` |
| `SRC-HUA-013` | Protocol | **SUN2000-(50KTL-M060KTL-M065KTL-M070KTL-INM070KTL-C175KTL-C1) MODBUS Interface Definitions (003)** | [SUN2000-(50KTL-M060KTL-M065KTL-M070KTL-INM070KTL-C175KTL-C1) MODBUS Interface Definitions (003).pdf](../sources/Huawei/SUN2000-%2850KTL-M060KTL-M065KTL-M070KTL-INM070KTL-C175KTL-C1%29%20MODBUS%20Interface%20Definitions%20%28003%29.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `6dd01447c774775a...` |
| `SRC-HUA-014` | Protocol | **SUN2000-(50KTL-ZHM3, 50KTL-M3, 50KTL-BRM3) User Manual** | [SUN2000-(50KTL-ZHM3, 50KTL-M3, 50KTL-BRM3) User Manual.pdf](../sources/Huawei/SUN2000-%2850KTL-ZHM3%2C%2050KTL-M3%2C%2050KTL-BRM3%29%20User%20Manual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `bd1b2c3a864132c7...` |
| `SRC-HUA-015` | Protocol | **SUN2000-(5K-12K)-MAP0 Series User Manual** | [SUN2000-(5K-12K)-MAP0 Series User Manual.pdf](../sources/Huawei/SUN2000-%285K-12K%29-MAP0%20Series%20User%20Manual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `1972763fd5d6c21a...` |
| `SRC-HUA-016` | Protocol | **SUN2000-(90KTL 95KTL 100KTL 105KTL) Series MODBUS Interface Definition** | [SUN2000-(90KTL 95KTL 100KTL 105KTL) Series MODBUS Interface Definition.pdf](../sources/Huawei/SUN2000-%2890KTL%2095KTL%20100KTL%20105KTL%29%20Series%20MODBUS%20Interface%20Definition.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `fe22298ad70d6d03...` |
| `SRC-HUA-017` | Protocol | **SUN2000-100-125KTL-Series-UserManual** | [SUN2000-100-125KTL-Series-UserManual.pdf](../sources/Huawei/SUN2000-100-125KTL-Series-UserManual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+3 more files)* | `6dbdc1f429fde2c2...` |
| `SRC-HUA-018` | Protocol | **SUN2000-100KTL-USH0_User_Manual** | [SUN2000-100KTL-USH0_User_Manual.pdf](../sources/Huawei/SUN2000-100KTL-USH0_User_Manual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `af6aa45ad2e2bd60...` |
| `SRC-HUA-019` | Protocol | **SUN2000-12~25K-MB0 ModbusInterfaceDefinitions_issue01_2023** | [SUN2000-12~25K-MB0 ModbusInterfaceDefinitions_issue01_2023.pdf](../sources/Huawei/SUN2000-12~25K-MB0%20ModbusInterfaceDefinitions_issue01_2023.pdf) | `PDF` | [`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv) | `07a0ce50cd8db105...` |
| `SRC-HUA-020` | Protocol | **SUN2000-20-40KTL-M3-UserManual** | [SUN2000-20-40KTL-M3-UserManual.pdf](../sources/Huawei/SUN2000-20-40KTL-M3-UserManual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `df34a26bbbc8b685...` |
| `SRC-HUA-021` | Protocol | **SUN2000-50K-MC0 User Manual** | [SUN2000-50K-MC0 User Manual.pdf](../sources/Huawei/SUN2000-50K-MC0%20User%20Manual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `b4517a9e7770b27c...` |
| `SRC-HUA-022` | Protocol | **SUN2000-55KTL-60KTL** | [SUN2000-55KTL-60KTL.pdf](../sources/Huawei/SUN2000-55KTL-60KTL.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `dcea8aa0abd4b8bd...` |
| `SRC-HUA-023` | Protocol | **SUN2000-8-20KTL-M2_UserManual** | [SUN2000-8-20KTL-M2_UserManual.pdf](../sources/Huawei/SUN2000-8-20KTL-M2_UserManual.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `99be079a8ef504de...` |
| `SRC-HUA-024` | Protocol | **SUN2000-8_10KTL-LC0_ModbusInterfaceDefinitions_issue01_2023** | [SUN2000-8_10KTL-LC0_ModbusInterfaceDefinitions_issue01_2023.pdf](../sources/Huawei/SUN2000-8_10KTL-LC0_ModbusInterfaceDefinitions_issue01_2023.pdf) | `PDF` | [`INV_Huawei_SUN2000_8_10KTL_LC0_Generic.csv`](./Huawei/SUN2000_8_10KTL_LC0/WebdynSunPM/INV_Huawei_SUN2000_8_10KTL_LC0_Generic.csv) | `300435994d5512a1...` |
| `SRC-HUA-025` | Protocol | **SUN2000C00_MODBUS Protocol** | [SUN2000C00_MODBUS Protocol.xlsm](../sources/Huawei/SUN2000C00_MODBUS%20Protocol.xlsm) | `XLSM` | *Manufacturer reference* | `c734287da6135dca...` |
| `SRC-HUA-026` | Protocol | **SUN2000C11_MODBUS Protocol** | [SUN2000C11_MODBUS Protocol.xlsm](../sources/Huawei/SUN2000C11_MODBUS%20Protocol.xlsm) | `XLSM` | *Manufacturer reference* | `c9a7bf111b054f60...` |
| `SRC-HUA-027` | Protocol | **SUN2000HA (60KTL-HV) MODBUS Interface Definitions** | [SUN2000HA (60KTL-HV) MODBUS Interface Definitions.pdf](../sources/Huawei/SUN2000HA%20%2860KTL-HV%29%20MODBUS%20Interface%20Definitions.pdf) | `PDF` | [`INV_Huawei_MODBUS_60-HV_Generic.csv`](./Huawei/MODBUS_60-HV/WebdynSunPM/INV_Huawei_MODBUS_60-HV_Generic.csv)<br>[`OTH_Huawei_60-HV_Generic.csv`](./Huawei/60-HV/WebdynSunPM/OTH_Huawei_60-HV_Generic.csv) | `8f62fe1535f7486c...` |
| `SRC-HUA-028` | Protocol | **SUN2000L V100R001 MODBUS Interface Definitions(2KTL 3KTL 3.6KTL 4 KTL 5 KTL)** | [SUN2000L V100R001 MODBUS Interface Definitions(2KTL 3KTL 3.6KTL 4 KTL 5 KTL).pdf](../sources/Huawei/SUN2000L%20V100R001%20MODBUS%20Interface%20Definitions%282KTL%203KTL%203.6KTL%204%20KTL%205%20KTL%29.pdf) | `PDF` | [`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv) | `cc7a3130e575d2c7...` |
| `SRC-HUA-029` | Protocol | **SUN2000LC_V100R023C10_ModbusInterfaceDefinitions_issue10_2025** | [SUN2000LC_V100R023C10_ModbusInterfaceDefinitions_issue10_2025.pdf](../sources/Huawei/SUN2000LC_V100R023C10_ModbusInterfaceDefinitions_issue10_2025.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv) | `ad635d997af4775f...` |
| `SRC-HUA-030` | Protocol | **SUN2000MA_V100R001C00_ModbusInterfaceDefinitions_issue08_2024** | [SUN2000MA_V100R001C00_ModbusInterfaceDefinitions_issue08_2024.pdf](../sources/Huawei/SUN2000MA_V100R001C00_ModbusInterfaceDefinitions_issue08_2024.pdf) | `PDF` | [`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv) | `27493fbbeb0eec03...` |
| `SRC-HUA-031` | Protocol | **SUN2000MC_V200R023C00_ModbusInterfaceDefinitions issue01_2023** | [SUN2000MC_V200R023C00_ModbusInterfaceDefinitions issue01_2023.pdf](../sources/Huawei/SUN2000MC_V200R023C00_ModbusInterfaceDefinitions%20issue01_2023.pdf) | `PDF` | [`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv) | `aee1ca1e60069ad4...` |
| `SRC-HUA-032` | Protocol | **SUN2000_33-40ktlMODBUS Interface Definitions** | [SUN2000_33-40ktlMODBUS Interface Definitions.pdf](../sources/Huawei/SUN2000_33-40ktlMODBUS%20Interface%20Definitions.pdf) | `PDF` | [`INV_Huawei_SUN2000LC_Generic.csv`](./Huawei/SUN2000LC/WebdynSunPM/INV_Huawei_SUN2000LC_Generic.csv)<br>[`INV_Huawei_SUN2000L_2_5KTL_Generic.csv`](./Huawei/SUN2000L_2_5KTL/WebdynSunPM/INV_Huawei_SUN2000L_2_5KTL_Generic.csv)<br>[`INV_Huawei_SUN2000MA_MB0_Generic.csv`](./Huawei/SUN2000MA_MB0/WebdynSunPM/INV_Huawei_SUN2000MA_MB0_Generic.csv)<br>[`INV_Huawei_SUN2000MC_Generic.csv`](./Huawei/SUN2000MC/WebdynSunPM/INV_Huawei_SUN2000MC_Generic.csv)<br>[`INV_Huawei_SUN2000_12_25K_MB0_Generic.csv`](./Huawei/SUN2000_12_25K_MB0/WebdynSunPM/INV_Huawei_SUN2000_12_25K_MB0_Generic.csv)<br>*(+2 more files)* | `578b92b4235b6ec6...` |
| `SRC-HUA-033` | Protocol | **SmartLogger V300R024C00SPC100 ModBus Interface Definitions_19092024** | [SmartLogger V300R024C00SPC100 ModBus Interface Definitions_19092024.pdf](../sources/Huawei/SmartLogger%20V300R024C00SPC100%20ModBus%20Interface%20Definitions_19092024.pdf) | `PDF` | [`INV_Huawei_SmartLogger_Generic.csv`](./Huawei/SmartLogger/WebdynSunPM/INV_Huawei_SmartLogger_Generic.csv) | `3f7f74d8dbfc48db...` |

---

## Hukseflux
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-HUK-001` | Protocol | **Hukseflux_SR20-D2_Doc_EN** | [Hukseflux_SR20-D2_Doc_EN.pdf](../sources/Hukseflux/Hukseflux_SR20-D2_Doc_EN.pdf) | `PDF` | [`SEN_Hukseflux_SR20-D2_Generic.csv`](./Hukseflux/SR20-D2/WebdynSunPM/SEN_Hukseflux_SR20-D2_Generic.csv)<br>[`SEN_Hukseflux_SR20_D2_Generic.csv`](./Hukseflux/SR20_D2/WebdynSunPM/SEN_Hukseflux_SR20_D2_Generic.csv) | `3f83a760931f9102...` |
| `SRC-HUK-002` | Protocol | **Hukseflux_SR20-D2_Doc_FR** | [Hukseflux_SR20-D2_Doc_FR.pdf](../sources/Hukseflux/Hukseflux_SR20-D2_Doc_FR.pdf) | `PDF` | [`SEN_Hukseflux_SR20-D2_Generic.csv`](./Hukseflux/SR20-D2/WebdynSunPM/SEN_Hukseflux_SR20-D2_Generic.csv)<br>[`SEN_Hukseflux_SR20_D2_Generic.csv`](./Hukseflux/SR20_D2/WebdynSunPM/SEN_Hukseflux_SR20_D2_Generic.csv) | `dfa6460731f2d6fb...` |
| `SRC-HUK-003` | Protocol | **SR30_manual_v1803** | [SR30_manual_v1803.pdf](../sources/Hukseflux/SR30_manual_v1803.pdf) | `PDF` | [`SEN_Hukseflux_SR30_Generic.csv`](./Hukseflux/SR30/WebdynSunPM/SEN_Hukseflux_SR30_Generic.csv) | `2ae4a06afd35b61d...` |
| `SRC-HUK-004` | Protocol | **sr20-d2** | [sr20-d2.pdf](../sources/Hukseflux/sr20-d2.pdf) | `PDF` | [`SEN_Hukseflux_SR20-D2_Generic.csv`](./Hukseflux/SR20-D2/WebdynSunPM/SEN_Hukseflux_SR20-D2_Generic.csv)<br>[`SEN_Hukseflux_SR20_D2_Generic.csv`](./Hukseflux/SR20_D2/WebdynSunPM/SEN_Hukseflux_SR20_D2_Generic.csv) | `ffbb6ead949fbfda...` |

---

## Hypercharger
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-HYP-001` | Protocol | **EN_HYC_XX_MAN_Load_management_manual_v2.3** | [EN_HYC_XX_MAN_Load_management_manual_v2.3.pdf](../sources/Hypercharger/EN_HYC_XX_MAN_Load_management_manual_v2.3.pdf) | `PDF` | [`OTH_Hypercharger_by_alpitronic_Generic.csv`](./Hypercharger/by_alpitronic/WebdynSunPM/OTH_Hypercharger_by_alpitronic_Generic.csv) | `f81911c3effe34d2...` |

---

## Hyxi
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-HYX-001` | Protocol | **hyxipower-RS485_MODBUS-HYX-S(100~120)K-T en** | [hyxipower-RS485_MODBUS-HYX-S(100~120)K-T en.pdf](../sources/Hyxi/hyxipower-RS485_MODBUS-HYX-S%28100~120%29K-T%20en.pdf) | `PDF` | [`INV_Hyxi_HYXIPOWER_8-50K_Generic.csv`](./Hyxi/HYXIPOWER_8-50K/WebdynSunPM/INV_Hyxi_HYXIPOWER_8-50K_Generic.csv) | `66d339e137d3d364...` |
| `SRC-HYX-002` | Protocol | **hyxipower-RS485_MODBUS-HYX-S(8~50)K-T.en** | [hyxipower-RS485_MODBUS-HYX-S(8~50)K-T.en.pdf](../sources/Hyxi/hyxipower-RS485_MODBUS-HYX-S%288~50%29K-T.en.pdf) | `PDF` | [`INV_Hyxi_HYXIPOWER_8-50K_Generic.csv`](./Hyxi/HYXIPOWER_8-50K/WebdynSunPM/INV_Hyxi_HYXIPOWER_8-50K_Generic.csv) | `21d993c5d0e71431...` |

---

## ICPDAS
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ICP-001` | Protocol | **ICPDAS_M7000_Modbus_DIO_Manual** | [ICPDAS_M7000_Modbus_DIO_Manual.pdf](../sources/ICPDAS/ICPDAS_M7000_Modbus_DIO_Manual.pdf) | `PDF` | [`OTH_ICPDAS_M-7000_Generic.csv`](./ICPDAS/M-7000/WebdynSunPM/OTH_ICPDAS_M-7000_Generic.csv) | `1890243e678ba400...` |

---

## IME
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-IME-001` | Protocol | **NEMO96HD_Protokoll** | [NEMO96HD_Protokoll.pdf](../sources/IME/NEMO96HD_Protokoll.pdf) | `PDF` | [`MET_IME_Nemo_96HD_Generic.csv`](./IME/Nemo_96HD/WebdynSunPM/MET_IME_Nemo_96HD_Generic.csv)<br>[`MET_Imesys_NEMO_96HDLe_Generic.csv`](./Imesys/NEMO_96HDLe/WebdynSunPM/MET_Imesys_NEMO_96HDLe_Generic.csv) | `11e0f08b6221dd90...` |
| `SRC-IME-002` | Protocol | **PR139FR** | [PR139FR.pdf](../sources/IME/PR139FR.pdf) | `PDF` | [`MET_IME_Nemo_96HDLe_Generic.csv`](./IME/Nemo_96HDLe/WebdynSunPM/MET_IME_Nemo_96HDLe_Generic.csv)<br>[`MET_Imesys_NEMO_96HDLe_Generic.csv`](./Imesys/NEMO_96HDLe/WebdynSunPM/MET_Imesys_NEMO_96HDLe_Generic.csv)<br>[`OTH_Imesys_PR139FR_Generic.csv`](./Imesys/PR139FR/WebdynSunPM/OTH_Imesys_PR139FR_Generic.csv) | `0435382818290ecc...` |
| `SRC-IME-003` | Protocol | **PR_CE4DF3DTCL1FR** | [PR_CE4DF3DTCL1FR.pdf](../sources/IME/PR_CE4DF3DTCL1FR.pdf) | `PDF` | [`MET_IME_CE4DF3DTMID_Generic.csv`](./IME/CE4DF3DTMID/WebdynSunPM/MET_IME_CE4DF3DTMID_Generic.csv)<br>[`MET_IME_CE4TBDTMID_Generic.csv`](./IME/CE4TBDTMID/WebdynSunPM/MET_IME_CE4TBDTMID_Generic.csv)<br>[`MET_IME_GENERIC_Generic.csv`](./IME/Generic/WebdynSunPM/MET_IME_GENERIC_Generic.csv)<br>[`MET_IME_IM-MFD4ORFCDT1_Generic.csv`](./IME/IM-MFD4ORFCDT1/WebdynSunPM/MET_IME_IM-MFD4ORFCDT1_Generic.csv) | `297f303a604187e6...` |

---

## Inepro
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-INE-001` | Protocol | **Modbus register map - Inepro PRO1MOD_PRO380MOD** | [Modbus register map - Inepro PRO1MOD_PRO380MOD.pdf](../sources/Inepro/Modbus%20register%20map%20-%20Inepro%20PRO1MOD_PRO380MOD.pdf) | `PDF` | [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](./Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv)<br>[`MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv`](./Inepro/PRO380-MOD-CT_Inepro/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv) | `d3199a3178ba9beb...` |
| `SRC-INE-002` | Protocol | **PRO380-Modbus table** | [PRO380-Modbus table.pdf](../sources/Inepro/PRO380-Modbus%20table.pdf) | `PDF` | [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](./Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv)<br>[`MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv`](./Inepro/PRO380-MOD-CT_Inepro/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv)<br>[`MET_SolarLog_POLIER_PROMOD380_Generic.csv`](./SolarLog/POLIER_PROMOD380/WebdynSunPM/MET_SolarLog_POLIER_PROMOD380_Generic.csv) | `c3a9af2e54468063...` |
| `SRC-INE-003` | Protocol | **PRO380-user-manual-V2 18v6** | [PRO380-user-manual-V2 18v6.pdf](../sources/Inepro/PRO380-user-manual-V2%2018v6.pdf) | `PDF` | [`MET_Inepro_PRO380-MOD-CT_Generic.csv`](./Inepro/PRO380-MOD-CT/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Generic.csv)<br>[`MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv`](./Inepro/PRO380-MOD-CT_Inepro/WebdynSunPM/MET_Inepro_PRO380-MOD-CT_Inepro_Generic.csv)<br>[`MET_SolarLog_PRO380_WORK_Generic.csv`](./SolarLog/PRO380_WORK/WebdynSunPM/MET_SolarLog_PRO380_WORK_Generic.csv) | `32a391b92bc34a87...` |

---

## IngenieurBuro
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `7` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ING-001` | Protocol | **MODBUS_Si-RS485-TC-2T-v** | [MODBUS_Si-RS485-TC-2T-v.csv](../sources/IngenieurBuro/MODBUS_Si-RS485-TC-2T-v.csv) | `CSV` | [`SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv`](./IngenieurBuro/MODBUS_Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](./IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485TC-2T-v-MB_Generic.csv`](./IngenieurBuro/Si-RS485TC-2T-v-MB/WebdynSunPM/SEN_IngenieurBuro_Si-RS485TC-2T-v-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485TC-3T-MB_Generic.csv`](./IngenieurBuro/Si-RS485TC-3T-MB/WebdynSunPM/SEN_IngenieurBuro_Si-RS485TC-3T-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TA-RS485-MB_Generic.csv`](./IngenieurBuro/TA-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TA-RS485-MB_Generic.csv)<br>*(+2 more files)* | `d72886701b9b6051...` |
| `SRC-ING-002` | Protocol | **Si-RS485-Selection** | [Si-RS485-Selection.pdf](../sources/IngenieurBuro/Si-RS485-Selection.pdf) | `PDF` | [`SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv`](./IngenieurBuro/MODBUS_Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](./IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv)<br>[`SEN_IngenieurBuro_TA-RS485-MB_Generic.csv`](./IngenieurBuro/TA-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TA-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TM-RS485-MB_Generic.csv`](./IngenieurBuro/TM-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TM-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TX-RS485-MB_Generic.csv`](./IngenieurBuro/Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TX-RS485-MB_Generic.csv) | `5a4b48d929998330...` |
| `SRC-ING-003` | Protocol | **Si-Sensoren_RS485_E** | [Si-Sensoren_RS485_E.pdf](../sources/IngenieurBuro/Si-Sensoren_RS485_E.pdf) | `PDF` | [`SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv`](./IngenieurBuro/MODBUS_Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](./IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv)<br>[`SEN_IngenieurBuro_TA-RS485-MB_Generic.csv`](./IngenieurBuro/TA-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TA-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TM-RS485-MB_Generic.csv`](./IngenieurBuro/TM-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TM-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TX-RS485-MB_Generic.csv`](./IngenieurBuro/Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TX-RS485-MB_Generic.csv) | `8bdcd1cc26b4ad68...` |
| `SRC-ING-004` | Protocol | **Specification_Si-RS485_MODBUS_FW152_20150824** | [Specification_Si-RS485_MODBUS_FW152_20150824.pdf](../sources/IngenieurBuro/Specification_Si-RS485_MODBUS_FW152_20150824.pdf) | `PDF` | [`SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv`](./IngenieurBuro/MODBUS_Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](./IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv)<br>[`SEN_IngenieurBuro_TA-RS485-MB_Generic.csv`](./IngenieurBuro/TA-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TA-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TM-RS485-MB_Generic.csv`](./IngenieurBuro/TM-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TM-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TX-RS485-MB_Generic.csv`](./IngenieurBuro/Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TX-RS485-MB_Generic.csv) | `709341d3ba48ea04...` |
| `SRC-ING-005` | Protocol | **Specification_Tx-RS485_MODBUS** | [Specification_Tx-RS485_MODBUS.pdf](../sources/IngenieurBuro/Specification_Tx-RS485_MODBUS.pdf) | `PDF` | [`SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv`](./IngenieurBuro/MODBUS_Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](./IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv)<br>[`SEN_IngenieurBuro_TA-RS485-MB_Generic.csv`](./IngenieurBuro/TA-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TA-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TM-RS485-MB_Generic.csv`](./IngenieurBuro/TM-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TM-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TX-RS485-MB_Generic.csv`](./IngenieurBuro/Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TX-RS485-MB_Generic.csv) | `d588e98b64dce702...` |
| `SRC-ING-006` | Protocol | **Specification_Tx-RS485_MT** | [Specification_Tx-RS485_MT.pdf](../sources/IngenieurBuro/Specification_Tx-RS485_MT.pdf) | `PDF` | [`SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv`](./IngenieurBuro/MODBUS_Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](./IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv)<br>[`SEN_IngenieurBuro_TA-RS485-MB_Generic.csv`](./IngenieurBuro/TA-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TA-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TM-RS485-MB_Generic.csv`](./IngenieurBuro/TM-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TM-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TX-RS485-MB_Generic.csv`](./IngenieurBuro/Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TX-RS485-MB_Generic.csv) | `b1247ea34c1b6ca0...` |
| `SRC-ING-007` | Protocol | **Tx-RS485-Modbus_SPEC_EN** | [Tx-RS485-Modbus_SPEC_EN.pdf](../sources/IngenieurBuro/Tx-RS485-Modbus_SPEC_EN.pdf) | `PDF` | [`SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv`](./IngenieurBuro/MODBUS_Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_MODBUS_Tx-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv`](./IngenieurBuro/Si-RS485-TC-2T-v/WebdynSunPM/SEN_IngenieurBuro_Si-RS485-TC-2T-v_Generic.csv)<br>[`SEN_IngenieurBuro_TA-RS485-MB_Generic.csv`](./IngenieurBuro/TA-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TA-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TM-RS485-MB_Generic.csv`](./IngenieurBuro/TM-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TM-RS485-MB_Generic.csv)<br>[`SEN_IngenieurBuro_TX-RS485-MB_Generic.csv`](./IngenieurBuro/Tx-RS485-MB/WebdynSunPM/SEN_IngenieurBuro_TX-RS485-MB_Generic.csv) | `9de9ab8f9a96ead2...` |

---

## Ingeteam
- **Standard Protocol**: Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600, 19200 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 0x0000..) | Word Order: Big-Endian
- **Indexed Documents**: `5` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ING-008` | Protocol | **AAA0030IMB02_G** | [AAA0030IMB02_G.pdf](../sources/Ingeteam/AAA0030IMB02_G.pdf) | `PDF` | [`INV_Ingeteam_AAA0030IMB02_Generic.csv`](./Ingeteam/AAA0030IMB02/WebdynSunPM/INV_Ingeteam_AAA0030IMB02_Generic.csv) | `3766eb2e574e5914...` |
| `SRC-ING-009` | Protocol | **AAA0030IMB02_O** | [AAA0030IMB02_O.pdf](../sources/Ingeteam/AAA0030IMB02_O.pdf) | `PDF` | [`INV_Ingeteam_AAA0030IMB02_Generic.csv`](./Ingeteam/AAA0030IMB02/WebdynSunPM/INV_Ingeteam_AAA0030IMB02_Generic.csv) | `59d6e8a9bbfac7c2...` |
| `SRC-ING-010` | Protocol | **AAS1100IMB08_I_Protocole Modbus** | [AAS1100IMB08_I_Protocole Modbus.pdf](../sources/Ingeteam/AAS1100IMB08_I_Protocole%20Modbus.pdf) | `PDF` | [`OTH_Ingeteam_Modbus_Map_Generic.csv`](./Ingeteam/Modbus_Map/WebdynSunPM/OTH_Ingeteam_Modbus_Map_Generic.csv) | `8d4f87e9af7ae884...` |
| `SRC-ING-011` | Protocol | **Modbus_Map_Rapid_Fusion_EN** | [Modbus_Map_Rapid_Fusion_EN.xlsx](../sources/Ingeteam/Modbus_Map_Rapid_Fusion_EN.xlsx) | `XLSX` | [`OTH_Ingeteam_Rapid_Fusion_EVSE_Generic.csv`](./Ingeteam/Rapid_Fusion_EVSE/WebdynSunPM/OTH_Ingeteam_Rapid_Fusion_EVSE_Generic.csv) | `d13aae6a3efaacd1...` |
| `SRC-ING-012` | Protocol | **Protocole_Entrées monitorées-Ingecon Sun Power Max** | [Protocole_Entrées monitorées-Ingecon Sun Power Max.pdf](../sources/Ingeteam/Protocole_Entr%C3%A9es%20monitor%C3%A9es-Ingecon%20Sun%20Power%20Max.pdf) | `PDF` | [`INV_Ingeteam_Modbus_PowerMax_Generic.csv`](./Ingeteam/Modbus_PowerMax/WebdynSunPM/INV_Ingeteam_Modbus_PowerMax_Generic.csv) | `73fda92bfa7a693e...` |

---

## Janitza
- **Standard Protocol**: Modbus RTU / TCP (FC 03, 04)
- **Baudrate & Framing**: 19200, 38400, 115200 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 19000.. / 200..) | Word Order: Big-Endian (Float32)
- **Indexed Documents**: `7` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-JAN-001` | Protocol | **Janitza-Manual-UMG104-Modbus-address-and-formulary-en** | [Janitza-Manual-UMG104-Modbus-address-and-formulary-en.pdf](../sources/Janitza/Janitza-Manual-UMG104-Modbus-address-and-formulary-en.pdf) | `PDF` | [`MET_Janitza_UMG104_Generic.csv`](./Janitza/UMG104/WebdynSunPM/MET_Janitza_UMG104_Generic.csv) | `eda9a10611368828...` |
| `SRC-JAN-002` | Protocol | **Janitza_UMG96-PA_Modbus_Address_List** | [Janitza_UMG96-PA_Modbus_Address_List.pdf](../sources/Janitza/Janitza_UMG96-PA_Modbus_Address_List.pdf) | `PDF` | [`MET_Janitza_UMG96-PA_Generic.csv`](./Janitza/UMG96-PA/WebdynSunPM/MET_Janitza_UMG96-PA_Generic.csv)<br>[`MET_Janitza_UMG96RM_Generic.csv`](./Janitza/UMG96RM/WebdynSunPM/MET_Janitza_UMG96RM_Generic.csv) | `42bce9f68af46685...` |
| `SRC-JAN-003` | Protocol | **Modbus Adress-list and formulary UMG96RM** | [Modbus Adress-list and formulary UMG96RM.pdf](../sources/Janitza/Modbus%20Adress-list%20and%20formulary%20UMG96RM.pdf) | `PDF` | [`MET_Janitza_UMG96RM_Generic.csv`](./Janitza/UMG96RM/WebdynSunPM/MET_Janitza_UMG96RM_Generic.csv) | `957a8873028748b0...` |
| `SRC-JAN-004` | Protocol | **UMG604_PRO_Modbus_adresses_02_2026** | [UMG604_PRO_Modbus_adresses_02_2026.pdf](../sources/Janitza/UMG604_PRO_Modbus_adresses_02_2026.pdf) | `PDF` | [`MET_Janitza_UMG604-PRO_Generic.csv`](./Janitza/UMG604-PRO/WebdynSunPM/MET_Janitza_UMG604-PRO_Generic.csv)<br>[`MET_Janitza_UMG604PRO_COMPLET_Generic.csv`](./Janitza/UMG604PRO_COMPLET/WebdynSunPM/MET_Janitza_UMG604PRO_COMPLET_Generic.csv)<br>[`MET_Janitza_UMG604_Generic.csv`](./Janitza/UMG604/WebdynSunPM/MET_Janitza_UMG604_Generic.csv) | `2c88c28fbd88ed0c...` |
| `SRC-JAN-005` | Protocol | **UMG604_PRO_Modbus_adresses_07_2025** | [UMG604_PRO_Modbus_adresses_07_2025.pdf](../sources/Janitza/UMG604_PRO_Modbus_adresses_07_2025.pdf) | `PDF` | [`MET_Janitza_UMG604-PRO_Generic.csv`](./Janitza/UMG604-PRO/WebdynSunPM/MET_Janitza_UMG604-PRO_Generic.csv)<br>[`MET_Janitza_UMG604PRO_COMPLET_Generic.csv`](./Janitza/UMG604PRO_COMPLET/WebdynSunPM/MET_Janitza_UMG604PRO_COMPLET_Generic.csv)<br>[`MET_Janitza_UMG604_Generic.csv`](./Janitza/UMG604/WebdynSunPM/MET_Janitza_UMG604_Generic.csv) | `568e2cd93494edfa...` |
| `SRC-JAN-006` | Protocol | **janitza-bhb-umg604pro-en** | [janitza-bhb-umg604pro-en.pdf](../sources/Janitza/janitza-bhb-umg604pro-en.pdf) | `PDF` | [`MET_Janitza_UMG604-PRO_Generic.csv`](./Janitza/UMG604-PRO/WebdynSunPM/MET_Janitza_UMG604-PRO_Generic.csv)<br>[`MET_Janitza_UMG604PRO_COMPLET_Generic.csv`](./Janitza/UMG604PRO_COMPLET/WebdynSunPM/MET_Janitza_UMG604PRO_COMPLET_Generic.csv)<br>[`MET_Janitza_UMG604_Generic.csv`](./Janitza/UMG604/WebdynSunPM/MET_Janitza_UMG604_Generic.csv) | `02273a51b868c020...` |
| `SRC-JAN-007` | Protocol | **jmodbusanitza-mal-umg604pro-en** | [jmodbusanitza-mal-umg604pro-en.pdf](../sources/Janitza/jmodbusanitza-mal-umg604pro-en.pdf) | `PDF` | [`MET_Janitza_UMG604-PRO_Generic.csv`](./Janitza/UMG604-PRO/WebdynSunPM/MET_Janitza_UMG604-PRO_Generic.csv)<br>[`MET_Janitza_UMG604PRO_COMPLET_Generic.csv`](./Janitza/UMG604PRO_COMPLET/WebdynSunPM/MET_Janitza_UMG604PRO_COMPLET_Generic.csv)<br>[`MET_Janitza_UMG604_Generic.csv`](./Janitza/UMG604/WebdynSunPM/MET_Janitza_UMG604_Generic.csv) | `90a28c00aeb6300e...` |

---

## Jema
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-JEM-001` | Protocol | **(Pour des onduleurs IFX1050 et IFX 700) JAE7151-IFX1050-JAE7153-IFX700 communications protocol EN RevG** | [(Pour des onduleurs IFX1050 et IFX 700) JAE7151-IFX1050-JAE7153-IFX700 communications protocol EN RevG.pdf](../sources/Jema/%28Pour%20des%20onduleurs%20IFX1050%20et%20IFX%20700%29%20JAE7151-IFX1050-JAE7153-IFX700%20communications%20protocol%20EN%20RevG.pdf) | `PDF` | [`INV_Jema_Generic_revG_Generic.csv`](./Jema/Generic_revG/WebdynSunPM/INV_Jema_Generic_revG_Generic.csv) | `4baeb85928f5fbc6...` |
| `SRC-JEM-002` | Protocol | **(Pour des onduleurs IFX3 1050) JAE7151-IFX1050 table de communication FR RevD** | [(Pour des onduleurs IFX3 1050) JAE7151-IFX1050 table de communication FR RevD.pdf](../sources/Jema/%28Pour%20des%20onduleurs%20IFX3%201050%29%20JAE7151-IFX1050%20table%20de%20communication%20FR%20RevD.pdf) | `PDF` | [`INV_Jema_IFX3_1050_Generic.csv`](./Jema/IFX3_1050/WebdynSunPM/INV_Jema_IFX3_1050_Generic.csv) | `31dc5651946ed4cd...` |

---

## KEBA
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KEB-001` | Protocol | **KEBA_KeContact_P30_Modbus_Guide** | [KEBA_KeContact_P30_Modbus_Guide.pdf](../sources/KEBA/KEBA_KeContact_P30_Modbus_Guide.pdf) | `PDF` | [`OTH_KEBA_KeContact_P30_Generic.csv`](./KEBA/KeContact_P30/WebdynSunPM/OTH_KEBA_KeContact_P30_Generic.csv) | `b54ff1dd2036d69b...` |

---

## Kaco
- **Standard Protocol**: Modbus RTU / SunSpec (FC 03, 04, 16)
- **Baudrate & Framing**: 9600, 19200 bps (RS485) / SunSpec TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based / SunSpec 40000.. | Word Order: Big-Endian
- **Indexed Documents**: `6` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KAC-001` | Protocol | **APL_Modbus-Protocol_12_220315_en** | [APL_Modbus-Protocol_12_220315_en.pdf](../sources/Kaco/APL_Modbus-Protocol_12_220315_en.pdf) | `PDF` | *Manufacturer reference* | `81ce778eeef4ac47...` |
| `SRC-KAC-002` | Protocol | **APL_RS485protocol_KACO_Communication between inverter and data logger_en_211209** | [APL_RS485protocol_KACO_Communication between inverter and data logger_en_211209.pdf](../sources/Kaco/APL_RS485protocol_KACO_Communication%20between%20inverter%20and%20data%20logger_en_211209.pdf) | `PDF` | [`INV_Kaco_SunSpec_inverter_Generic.csv`](./Kaco/SunSpec_inverter/WebdynSunPM/INV_Kaco_SunSpec_inverter_Generic.csv) | `dbaf16843ec7eac9...` |
| `SRC-KAC-003` | Protocol | **NX1 Modbus** | [NX1 Modbus.pdf](../sources/Kaco/NX1%20Modbus.pdf) | `PDF` | [`INV_Kaco_NX1-NX3_Modbus_Generic.csv`](./Kaco/NX1-NX3_Modbus/WebdynSunPM/INV_Kaco_NX1-NX3_Modbus_Generic.csv)<br>[`INV_Kaco_NX1-NX3_Series_Generic.csv`](./Kaco/NX1-NX3_Series/WebdynSunPM/INV_Kaco_NX1-NX3_Series_Generic.csv)<br>[`INV_Kaco_NX1_Generic.csv`](./Kaco/NX1/WebdynSunPM/INV_Kaco_NX1_Generic.csv) | `c094fa0d55159547...` |
| `SRC-KAC-004` | Protocol | **SUNSPEC_NX3_G2_G3_1xx_7xx** | [SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx](../sources/Kaco/SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx) | `XLSX` | [`INV_Kaco_NX1-NX3_Modbus_Generic.csv`](./Kaco/NX1-NX3_Modbus/WebdynSunPM/INV_Kaco_NX1-NX3_Modbus_Generic.csv)<br>[`INV_Kaco_NX1-NX3_Series_Generic.csv`](./Kaco/NX1-NX3_Series/WebdynSunPM/INV_Kaco_NX1-NX3_Series_Generic.csv)<br>[`INV_Kaco_NX3_G2_G3_Controls.csv`](./Kaco/NX3_G2_G3_Controls/WebdynSunPM/INV_Kaco_NX3_G2_G3_Controls.csv)<br>[`INV_Kaco_NX3_G2_G3_SunSpec.csv`](./Kaco/NX3_G2_G3_SunSpec/WebdynSunPM/INV_Kaco_NX3_G2_G3_SunSpec.csv)<br>[`INV_Kaco_NX3_G2_Generic.csv`](./Kaco/NX3_G2/WebdynSunPM/INV_Kaco_NX3_G2_Generic.csv)<br>*(+1 more files)* | `ac7190aca7aec508...` |
| `SRC-KAC-005` | Protocol | **sunspec_information_model_reference** | [sunspec_information_model_reference.xlsx](../sources/Kaco/sunspec_information_model_reference.xlsx) | `XLSX` | [`INV_Kaco_sunspec_information_Generic.csv`](./Kaco/sunspec_information/WebdynSunPM/INV_Kaco_sunspec_information_Generic.csv) | `4562ec163aedc995...` |
| `SRC-KAC-006` | Protocol | **sunspec_information_model_reference_kaco** | [sunspec_information_model_reference_kaco.xlsx](../sources/Kaco/sunspec_information_model_reference_kaco.xlsx) | `XLSX` | [`INV_Kaco_sunspec_information_Generic.csv`](./Kaco/sunspec_information/WebdynSunPM/INV_Kaco_sunspec_information_Generic.csv) | `8c5ec06241d935e2...` |

---

## Kamstrup
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KAM-001` | Protocol | **Kamstrup_MULTICAL_Modbus_Datagrams** | [Kamstrup_MULTICAL_Modbus_Datagrams.pdf](../sources/Kamstrup/Kamstrup_MULTICAL_Modbus_Datagrams.pdf) | `PDF` | [`MET_Kamstrup_MULTICAL_403_603_803_Generic.csv`](./Kamstrup/MULTICAL_403_603_803/WebdynSunPM/MET_Kamstrup_MULTICAL_403_603_803_Generic.csv)<br>[`MET_Kamstrup_MULTICAL_803_Extended_Generic.csv`](./Kamstrup/MULTICAL_803_Extended/WebdynSunPM/MET_Kamstrup_MULTICAL_803_Extended_Generic.csv) | `cae0674c5e956f73...` |

---

## Kehua
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `8` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KEH-001` | Protocol | **KEHUA SPH singlephased series communication protocol** | [KEHUA SPH singlephased series communication protocol.pdf](../sources/Kehua/KEHUA%20SPH%20singlephased%20series%20communication%20protocol.pdf) | `PDF` | [`INV_Kehua_Modbus_SinglePhase_Generic.csv`](./Kehua/Modbus_SinglePhase/WebdynSunPM/INV_Kehua_Modbus_SinglePhase_Generic.csv)<br>[`INV_Kehua_SinglePhase_Generic.csv`](./Kehua/SinglePhase/WebdynSunPM/INV_Kehua_SinglePhase_Generic.csv)<br>[`OTH_Kehua_SinglePhase_Work_Generic.csv`](./Kehua/SinglePhase_Work/WebdynSunPM/OTH_Kehua_SinglePhase_Work_Generic.csv) | `6b572808d13396ea...` |
| `SRC-KEH-002` | Protocol | **KEHUA SPI threephased series communication protocol** | [KEHUA SPI threephased series communication protocol.pdf](../sources/Kehua/KEHUA%20SPI%20threephased%20series%20communication%20protocol.pdf) | `PDF` | [`INV_Kehua_SPI_100K-250K-B_Generic.csv`](./Kehua/SPI_100K-250K-B/WebdynSunPM/INV_Kehua_SPI_100K-250K-B_Generic.csv)<br>[`INV_Kehua_ThreePhase_Generic.csv`](./Kehua/ThreePhase/WebdynSunPM/INV_Kehua_ThreePhase_Generic.csv)<br>[`INV_Kehua_ThreePhase_nondefinitif_Generic.csv`](./Kehua/ThreePhase_nondefinitif/WebdynSunPM/INV_Kehua_ThreePhase_nondefinitif_Generic.csv) | `e2ad4243cc4b469c...` |
| `SRC-KEH-003` | Protocol | **SPI-B (Central Inverter) Modbus Communication Protocol 002** | [SPI-B (Central Inverter) Modbus Communication Protocol 002.pdf](../sources/Kehua/SPI-B%20%28Central%20Inverter%29%20Modbus%20Communication%20Protocol%20002.pdf) | `PDF` | [`INV_Kehua_SPI_100K-250K-B_Generic.csv`](./Kehua/SPI_100K-250K-B/WebdynSunPM/INV_Kehua_SPI_100K-250K-B_Generic.csv) | `dbed45e0d3f689f6...` |
| `SRC-KEH-004` | Protocol | **SPI100K - SPI250K-B-H series String PV Grid tied Inverter Monitor Protocol V2.0** | [SPI100K - SPI250K-B-H series String PV Grid tied Inverter Monitor Protocol V2.0.pdf](../sources/Kehua/SPI100K%20-%20SPI250K-B-H%20series%20String%20PV%20Grid%20tied%20Inverter%20Monitor%20Protocol%20V2.0.pdf) | `PDF` | [`INV_Kehua_SPI100-250K-B_Generic.csv`](./Kehua/SPI100-250K-B/WebdynSunPM/INV_Kehua_SPI100-250K-B_Generic.csv) | `3d7a164e8e4e36bf...` |
| `SRC-KEH-005` | Protocol | **SPI5-60K-B Three-phase PV Grid-connected String Inverter Monitoring Protocol 011** | [SPI5-60K-B Three-phase PV Grid-connected String Inverter Monitoring Protocol 011.pdf](../sources/Kehua/SPI5-60K-B%20Three-phase%20PV%20Grid-connected%20String%20Inverter%20Monitoring%20Protocol%20011.pdf) | `PDF` | [`INV_Kehua_SPI_100K-250K-B_Generic.csv`](./Kehua/SPI_100K-250K-B/WebdynSunPM/INV_Kehua_SPI_100K-250K-B_Generic.csv)<br>[`INV_Kehua_ThreePhase_Generic.csv`](./Kehua/ThreePhase/WebdynSunPM/INV_Kehua_ThreePhase_Generic.csv)<br>[`INV_Kehua_ThreePhase_nondefinitif_Generic.csv`](./Kehua/ThreePhase_nondefinitif/WebdynSunPM/INV_Kehua_ThreePhase_nondefinitif_Generic.csv) | `a8195affa8bfe127...` |
| `SRC-KEH-006` | Protocol | **Single-phase PV energy storage converter monitoring protocol 004** | [Single-phase PV energy storage converter monitoring protocol 004.pdf](../sources/Kehua/Single-phase%20PV%20energy%20storage%20converter%20monitoring%20protocol%20004.pdf) | `PDF` | [`INV_Kehua_Modbus_SinglePhase_Generic.csv`](./Kehua/Modbus_SinglePhase/WebdynSunPM/INV_Kehua_Modbus_SinglePhase_Generic.csv)<br>[`INV_Kehua_SinglePhase_Generic.csv`](./Kehua/SinglePhase/WebdynSunPM/INV_Kehua_SinglePhase_Generic.csv)<br>[`OTH_Kehua_SinglePhase_Work_Generic.csv`](./Kehua/SinglePhase_Work/WebdynSunPM/OTH_Kehua_SinglePhase_Work_Generic.csv) | `4d74d9f02deb1787...` |
| `SRC-KEH-007` | Protocol | **Three-phase Power Conversion System Modbus Monitor Protocol_004** | [Three-phase Power Conversion System Modbus Monitor Protocol_004.pdf](../sources/Kehua/Three-phase%20Power%20Conversion%20System%20Modbus%20Monitor%20Protocol_004.pdf) | `PDF` | [`INV_Kehua_ThreePhase_Generic.csv`](./Kehua/ThreePhase/WebdynSunPM/INV_Kehua_ThreePhase_Generic.csv)<br>[`INV_Kehua_ThreePhase_nondefinitif_Generic.csv`](./Kehua/ThreePhase_nondefinitif/WebdynSunPM/INV_Kehua_ThreePhase_nondefinitif_Generic.csv) | `7537b48a73a23263...` |
| `SRC-KEH-008` | Protocol | **manual_SPI-B_Series_5k-20k** | [manual_SPI-B_Series_5k-20k.pdf](../sources/Kehua/manual_SPI-B_Series_5k-20k.pdf) | `PDF` | [`INV_Kehua_SPI_100K-250K-B_Generic.csv`](./Kehua/SPI_100K-250K-B/WebdynSunPM/INV_Kehua_SPI_100K-250K-B_Generic.csv) | `0d9602c83e9be97a...` |

---

## Kerneli
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KER-001` | Protocol | **ST1N2435_eng** | [ST1N2435_eng.pdf](../sources/Kerneli/ST1N2435_eng.pdf) | `PDF` | [`INV_Kerneli_Sistemi_ST124-22_Generic.csv`](./Kerneli/Sistemi_ST124-22/WebdynSunPM/INV_Kerneli_Sistemi_ST124-22_Generic.csv)<br>[`OTH_Kerneli_Sistemi_ST1_Generic.csv`](./Kerneli/Sistemi_ST1/WebdynSunPM/OTH_Kerneli_Sistemi_ST1_Generic.csv) | `0b4f40a96a724176...` |

---

## KippZonen
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `9` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KIP-001` | Protocol | **Capture** | [Capture.PNG](../sources/KippZonen/Capture.PNG) | `PNG` | [`SEN_KippZonen_RT1_Generic.csv`](./KippZonen/RT1/WebdynSunPM/SEN_KippZonen_RT1_Generic.csv) | `8220e27042502792...` |
| `SRC-KIP-002` | Protocol | **DustIQ_hand-out_V1808** | [DustIQ_hand-out_V1808.pdf](../sources/KippZonen/DustIQ_hand-out_V1808.pdf) | `PDF` | [`SEN_KippZonen_DustIQ_Generic.csv`](./KippZonen/DustIQ/WebdynSunPM/SEN_KippZonen_DustIQ_Generic.csv) | `a58ebfbc3020276c...` |
| `SRC-KIP-003` | Protocol | **KippZonen_Manual_RT1** | [KippZonen_Manual_RT1.pdf](../sources/KippZonen/KippZonen_Manual_RT1.pdf) | `PDF` | [`SEN_KippZonen_RT1_Generic.csv`](./KippZonen/RT1/WebdynSunPM/SEN_KippZonen_RT1_Generic.csv) | `5fc7914f2981881a...` |
| `SRC-KIP-004` | Protocol | **KippZonen_Manual_Smart_Pyranometers(05-2020)** | [KippZonen_Manual_Smart_Pyranometers(05-2020).pdf](../sources/KippZonen/KippZonen_Manual_Smart_Pyranometers%2805-2020%29.pdf) | `PDF` | [`SEN_KippZonen_IDsite_SMP_Generic.csv`](./KippZonen/IDsite_SMP/WebdynSunPM/SEN_KippZonen_IDsite_SMP_Generic.csv)<br>[`SEN_KippZonen_SMP10_Generic.csv`](./KippZonen/SMP10/WebdynSunPM/SEN_KippZonen_SMP10_Generic.csv)<br>[`SEN_KippZonen_SMP_full_Generic.csv`](./KippZonen/SMP_full/WebdynSunPM/SEN_KippZonen_SMP_full_Generic.csv) | `ec1d79e3d31d79d4...` |
| `SRC-KIP-005` | Protocol | **SmartExplorer_software_manual** | [SmartExplorer_software_manual.pdf](../sources/KippZonen/SmartExplorer_software_manual.pdf) | `PDF` | [`SEN_KippZonen_DustIQ_Generic.csv`](./KippZonen/DustIQ/WebdynSunPM/SEN_KippZonen_DustIQ_Generic.csv)<br>[`SEN_KippZonen_IDsite_SMP_Generic.csv`](./KippZonen/IDsite_SMP/WebdynSunPM/SEN_KippZonen_IDsite_SMP_Generic.csv)<br>[`SEN_KippZonen_K_SMP12_Generic.csv`](./KippZonen/K_SMP12/WebdynSunPM/SEN_KippZonen_K_SMP12_Generic.csv)<br>[`SEN_KippZonen_RT1_Generic.csv`](./KippZonen/RT1/WebdynSunPM/SEN_KippZonen_RT1_Generic.csv)<br>[`SEN_KippZonen_SMP10_Generic.csv`](./KippZonen/SMP10/WebdynSunPM/SEN_KippZonen_SMP10_Generic.csv)<br>*(+2 more files)* | `3ba8f02905af986f...` |
| `SRC-KIP-006` | Protocol | **Smart_Pyranometer_SMP12_-_Communications_Manual_V01-0324** | [Smart_Pyranometer_SMP12_-_Communications_Manual_V01-0324.pdf](../sources/KippZonen/Smart_Pyranometer_SMP12_-_Communications_Manual_V01-0324.pdf) | `PDF` | [`SEN_KippZonen_K_SMP12_Generic.csv`](./KippZonen/K_SMP12/WebdynSunPM/SEN_KippZonen_K_SMP12_Generic.csv)<br>[`SEN_KippZonen_SMP12_Generic.csv`](./KippZonen/SMP12/WebdynSunPM/SEN_KippZonen_SMP12_Generic.csv) | `0f8bf73fe0bfed68...` |
| `SRC-KIP-007` | Protocol | **User_manual_DustIQ_0386900_model_201807-01** | [User_manual_DustIQ_0386900_model_201807-01.pdf](../sources/KippZonen/User_manual_DustIQ_0386900_model_201807-01.pdf) | `PDF` | [`SEN_KippZonen_DustIQ_Generic.csv`](./KippZonen/DustIQ/WebdynSunPM/SEN_KippZonen_DustIQ_Generic.csv) | `8423ba0d15c3a4e8...` |
| `SRC-KIP-008` | Protocol | **cablageSMP** | [cablageSMP.PNG](../sources/KippZonen/cablageSMP.PNG) | `PNG` | [`SEN_KippZonen_IDsite_SMP_Generic.csv`](./KippZonen/IDsite_SMP/WebdynSunPM/SEN_KippZonen_IDsite_SMP_Generic.csv)<br>[`SEN_KippZonen_K_SMP12_Generic.csv`](./KippZonen/K_SMP12/WebdynSunPM/SEN_KippZonen_K_SMP12_Generic.csv)<br>[`SEN_KippZonen_SMP10_Generic.csv`](./KippZonen/SMP10/WebdynSunPM/SEN_KippZonen_SMP10_Generic.csv)<br>[`SEN_KippZonen_SMP12_Generic.csv`](./KippZonen/SMP12/WebdynSunPM/SEN_KippZonen_SMP12_Generic.csv)<br>[`SEN_KippZonen_SMP_full_Generic.csv`](./KippZonen/SMP_full/WebdynSunPM/SEN_KippZonen_SMP_full_Generic.csv) | `8483e9863dfe1979...` |
| `SRC-KIP-009` | Protocol | **configModbusSMP** | [configModbusSMP.PNG](../sources/KippZonen/configModbusSMP.PNG) | `PNG` | [`SEN_KippZonen_IDsite_SMP_Generic.csv`](./KippZonen/IDsite_SMP/WebdynSunPM/SEN_KippZonen_IDsite_SMP_Generic.csv)<br>[`SEN_KippZonen_K_SMP12_Generic.csv`](./KippZonen/K_SMP12/WebdynSunPM/SEN_KippZonen_K_SMP12_Generic.csv)<br>[`SEN_KippZonen_SMP10_Generic.csv`](./KippZonen/SMP10/WebdynSunPM/SEN_KippZonen_SMP10_Generic.csv)<br>[`SEN_KippZonen_SMP12_Generic.csv`](./KippZonen/SMP12/WebdynSunPM/SEN_KippZonen_SMP12_Generic.csv)<br>[`SEN_KippZonen_SMP_full_Generic.csv`](./KippZonen/SMP_full/WebdynSunPM/SEN_KippZonen_SMP_full_Generic.csv) | `43dd7118c058c379...` |

---

## Kostal
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `7` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KOS-001` | Protocol | **BA_KOSTAL-Interface-description-MODBUS_PIKO-CI** | [BA_KOSTAL-Interface-description-MODBUS_PIKO-CI.pdf](../sources/Kostal/BA_KOSTAL-Interface-description-MODBUS_PIKO-CI.pdf) | `PDF` | [`INV_Kostal_PIKOCI_Generic.csv`](./Kostal/PIKOCI/WebdynSunPM/INV_Kostal_PIKOCI_Generic.csv)<br>[`INV_Kostal_PIKO_CI_Generic.csv`](./Kostal/PIKO_CI/WebdynSunPM/INV_Kostal_PIKO_CI_Generic.csv) | `5ac3611247e2045b...` |
| `SRC-KOS-002` | Protocol | **BA_KOSTAL-Interface-description-MODBUS_SunSpec_PIKO-CI** | [BA_KOSTAL-Interface-description-MODBUS_SunSpec_PIKO-CI.pdf](../sources/Kostal/BA_KOSTAL-Interface-description-MODBUS_SunSpec_PIKO-CI.pdf) | `PDF` | [`INV_Kostal_PIKOCI_Generic.csv`](./Kostal/PIKOCI/WebdynSunPM/INV_Kostal_PIKOCI_Generic.csv)<br>[`INV_Kostal_PIKO_CI_Generic.csv`](./Kostal/PIKO_CI/WebdynSunPM/INV_Kostal_PIKO_CI_Generic.csv) | `be17306d0bb55591...` |
| `SRC-KOS-003` | Protocol | **BA_PIKO-CI_KOSTAL-Interface-description-Modbus-Sunspec** | [BA_PIKO-CI_KOSTAL-Interface-description-Modbus-Sunspec.pdf](../sources/Kostal/BA_PIKO-CI_KOSTAL-Interface-description-Modbus-Sunspec.pdf) | `PDF` | [`INV_Kostal_PIKOCI_Generic.csv`](./Kostal/PIKOCI/WebdynSunPM/INV_Kostal_PIKOCI_Generic.csv)<br>[`INV_Kostal_PIKO_CI_Generic.csv`](./Kostal/PIKO_CI/WebdynSunPM/INV_Kostal_PIKO_CI_Generic.csv) | `5501205bf7e5ac00...` |
| `SRC-KOS-004` | Protocol | **BA_PIKO-IQ+PLENTICORE_KOSTAL-Interface-description-Modbus-Sunspec** | [BA_PIKO-IQ+PLENTICORE_KOSTAL-Interface-description-Modbus-Sunspec.pdf](../sources/Kostal/BA_PIKO-IQ%2BPLENTICORE_KOSTAL-Interface-description-Modbus-Sunspec.pdf) | `PDF` | [`INV_Kostal_PIKO_CI_Generic.csv`](./Kostal/PIKO_CI/WebdynSunPM/INV_Kostal_PIKO_CI_Generic.csv)<br>[`INV_Kostal_PLENTICORE_Generic.csv`](./Kostal/PLENTICORE/WebdynSunPM/INV_Kostal_PLENTICORE_Generic.csv) | `0c67f87cfe89e244...` |
| `SRC-KOS-005` | Protocol | **KOSTAL_SunSpecInformationModelReference** | [KOSTAL_SunSpecInformationModelReference.xlsx](../sources/Kostal/KOSTAL_SunSpecInformationModelReference.xlsx) | `XLSX` | [`OTH_Kostal_SunSpecInformationModelReference_Generic.csv`](./Kostal/SunSpecInformationModelReference/WebdynSunPM/OTH_Kostal_SunSpecInformationModelReference_Generic.csv) | `34c652502edb96ae...` |
| `SRC-KOS-006` | Protocol | **PIKO CI events code-V1.1-20240516** | [PIKO CI events code-V1.1-20240516.xlsx](../sources/Kostal/PIKO%20CI%20events%20code-V1.1-20240516.xlsx) | `XLSX` | [`INV_Kostal_PIKOCI_Generic.csv`](./Kostal/PIKOCI/WebdynSunPM/INV_Kostal_PIKOCI_Generic.csv)<br>[`INV_Kostal_PIKO_CI_Generic.csv`](./Kostal/PIKO_CI/WebdynSunPM/INV_Kostal_PIKO_CI_Generic.csv) | `74a0c27719a0a6ce...` |
| `SRC-KOS-007` | Protocol | **PIKO CI events code-V1.2-20240516 via modbus** | [PIKO CI events code-V1.2-20240516 via modbus.xlsx](../sources/Kostal/PIKO%20CI%20events%20code-V1.2-20240516%20via%20modbus.xlsx) | `XLSX` | [`INV_Kostal_PIKOCI_Generic.csv`](./Kostal/PIKOCI/WebdynSunPM/INV_Kostal_PIKOCI_Generic.csv)<br>[`INV_Kostal_PIKO_CI_Generic.csv`](./Kostal/PIKO_CI/WebdynSunPM/INV_Kostal_PIKO_CI_Generic.csv) | `4e49d7fecedb0752...` |

---

## Kstar
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-KST-001` | Protocol | **3_KSG1－250KInverterModbusCommunicationProtocol3.6** | [3_KSG1－250KInverterModbusCommunicationProtocol3.6.pdf](../sources/Kstar/3_KSG1%EF%BC%8D250KInverterModbusCommunicationProtocol3.6.pdf) | `PDF` | [`INV_Kstar_KIG1-250K_Generic.csv`](./Kstar/KIG1-250K/WebdynSunPM/INV_Kstar_KIG1-250K_Generic.csv)<br>[`INV_Kstar_KSG1-250K_Generic.csv`](./Kstar/KSG1-250K/WebdynSunPM/INV_Kstar_KSG1-250K_Generic.csv) | `e10931717484d843...` |
| `SRC-KST-002` | Protocol | **KSG1_250K inverter MODBUS communication protocol V3.7 standard 20240614 (English)** | [KSG1_250K inverter MODBUS communication protocol V3.7 standard 20240614 (English).pdf](../sources/Kstar/KSG1_250K%20inverter%20MODBUS%20communication%20protocol%20V3.7%20standard%2020240614%20%28English%29.pdf) | `PDF` | [`INV_Kstar_KIG1-250K_Generic.csv`](./Kstar/KIG1-250K/WebdynSunPM/INV_Kstar_KIG1-250K_Generic.csv) | `546181135533b0d2...` |
| `SRC-KST-003` | Protocol | **KSTAR_KSG1－60K Inverter Modbus Communication Protocol** | [KSTAR_KSG1－60K Inverter Modbus Communication Protocol.pdf](../sources/Kstar/KSTAR_KSG1%EF%BC%8D60K%20Inverter%20Modbus%20Communication%20Protocol.pdf) | `PDF` | [`INV_Kstar_KSG_1_60K_Generic.csv`](./Kstar/KSG_1_60K/WebdynSunPM/INV_Kstar_KSG_1_60K_Generic.csv) | `96dd4162f60f15bd...` |

---

## LSI
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-LSI-001` | Protocol | **INSTUM_01242_en** | [INSTUM_01242_en.pdf](../sources/LSI/INSTUM_01242_en.pdf) | `PDF` | [`SEN_LSI_DPA870_873_Generic.csv`](./LSI/DPA870_873/WebdynSunPM/SEN_LSI_DPA870_873_Generic.csv)<br>[`SEN_LSI_SRL_LSILASTEM_Generic.csv`](./LSI/SRL_LSILASTEM/WebdynSunPM/SEN_LSI_SRL_LSILASTEM_Generic.csv) | `2aa524617749eebc...` |

---

## Lacecal
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-LAC-001` | Protocol | **Lacecal-ITR-2.0-manual** | [Lacecal-ITR-2.0-manual.pdf](../sources/Lacecal/Lacecal-ITR-2.0-manual.pdf) | `PDF` | [`MET_Lacecal_ITR2_0_Generic.csv`](./Lacecal/ITR2_0/WebdynSunPM/MET_Lacecal_ITR2_0_Generic.csv) | `927717dd17c563c8...` |

---

## Lambrecht
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-LAM-001` | Protocol | **Lambrecht_uSonic_Modbus_Manual** | [Lambrecht_uSonic_Modbus_Manual.pdf](../sources/Lambrecht/Lambrecht_uSonic_Modbus_Manual.pdf) | `PDF` | [`SEN_Lambrecht_uSonic_Modbus_Generic.csv`](./Lambrecht/uSonic_Modbus/WebdynSunPM/SEN_Lambrecht_uSonic_Modbus_Generic.csv) | `d32b7acdb77f9a52...` |

---

## Legrand
- **Standard Protocol**: Modbus RTU (FC 03, 04)
- **Baudrate & Framing**: 19200 bps | 8 data bits, None/Even parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 0x0800..) | Word Order: Big-Endian
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-LEG-001` | Protocol | **F02226EN-00(table de registres)** | [F02226EN-00(table de registres).pdf](../sources/Legrand/F02226EN-00%28table%20de%20registres%29.pdf) | `PDF` | *Manufacturer reference* | `e3c886875323fea0...` |
| `SRC-LEG-002` | Protocol | **ModbusTable_EMS_414922-24-25-27_3PN** | [ModbusTable_EMS_414922-24-25-27_3PN.pdf](../sources/Legrand/ModbusTable_EMS_414922-24-25-27_3PN.pdf) | `PDF` | [`MET_Legrand_EMSCX3_Generic.csv`](./Legrand/EMSCX3/WebdynSunPM/MET_Legrand_EMSCX3_Generic.csv)<br>[`MET_Legrand_EMS_414922-24-25-27_Generic.csv`](./Legrand/EMS_414922-24-25-27/WebdynSunPM/MET_Legrand_EMS_414922-24-25-27_Generic.csv) | `dfca7a22cf814876...` |
| `SRC-LEG-003` | Protocol | **cs141_modbus -UPS LEGRAND-TRIMOD_webdyn** | [cs141_modbus -UPS LEGRAND-TRIMOD_webdyn.pdf](../sources/Legrand/cs141_modbus%20-UPS%20LEGRAND-TRIMOD_webdyn.pdf) | `PDF` | [`INV_Legrand_Trimod_Generic.csv`](./Legrand/Trimod/WebdynSunPM/INV_Legrand_Trimod_Generic.csv) | `45be8954cf91f107...` |
| `SRC-LEG-004` | Protocol | **modbus412051 LEGRAND EMDX** | [modbus412051 LEGRAND EMDX.pdf](../sources/Legrand/modbus412051%20LEGRAND%20EMDX.pdf) | `PDF` | [`MET_Legrand_EMDX_Generic.csv`](./Legrand/EMDX/WebdynSunPM/MET_Legrand_EMDX_Generic.csv) | `3579ecbb8d246de0...` |

---

## Lettel
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `11` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-LET-001` | Protocol | **MAP4-345M_MODBUS_Communication_Protocol** | [MAP4-345M_MODBUS_Communication_Protocol.pdf](../sources/Lettel/MAP4-345M_MODBUS_Communication_Protocol.pdf) | `PDF` | [`MET_Lettel_MAP4-34RJ_Generic.csv`](./Lettel/MAP4-34RJ/WebdynSunPM/MET_Lettel_MAP4-34RJ_Generic.csv)<br>[`MET_Lettel_MAP4_345M_Generic.csv`](./Lettel/MAP4_345M/WebdynSunPM/MET_Lettel_MAP4_345M_Generic.csv)<br>[`OTH_Lettel_map4-345m_table_Generic.csv`](./Lettel/map4-345m_table/WebdynSunPM/OTH_Lettel_map4-345m_table_Generic.csv) | `1ba8b00fb75b1e47...` |
| `SRC-LET-002` | Protocol | **map4-3415_table_modbus_fr** | [map4-3415_table_modbus_fr.pdf](../sources/Lettel/map4-3415_table_modbus_fr.pdf) | `PDF` | [`MET_Lettel_MAP4-34RJ_Generic.csv`](./Lettel/MAP4-34RJ/WebdynSunPM/MET_Lettel_MAP4-34RJ_Generic.csv)<br>[`MET_Lettel_MAP4_345M_Generic.csv`](./Lettel/MAP4_345M/WebdynSunPM/MET_Lettel_MAP4_345M_Generic.csv)<br>[`OTH_Lettel_map4-345m_table_Generic.csv`](./Lettel/map4-345m_table/WebdynSunPM/OTH_Lettel_map4-345m_table_Generic.csv) | `6d8c47c652e2f7c8...` |
| `SRC-LET-003` | Protocol | **map4-345m_table_modbus_fr** | [map4-345m_table_modbus_fr.pdf](../sources/Lettel/map4-345m_table_modbus_fr.pdf) | `PDF` | [`MET_Lettel_MAP4-34RJ_Generic.csv`](./Lettel/MAP4-34RJ/WebdynSunPM/MET_Lettel_MAP4-34RJ_Generic.csv)<br>[`MET_Lettel_MAP4_345M_Generic.csv`](./Lettel/MAP4_345M/WebdynSunPM/MET_Lettel_MAP4_345M_Generic.csv)<br>[`OTH_Lettel_map4-345m_table_Generic.csv`](./Lettel/map4-345m_table/WebdynSunPM/OTH_Lettel_map4-345m_table_Generic.csv) | `25508444f47f20df...` |
| `SRC-LET-004` | Protocol | **map4-345m_table_modbus_fr** | [map4-345m_table_modbus_fr.xlsx](../sources/Lettel/map4-345m_table_modbus_fr.xlsx) | `XLSX` | [`MET_Lettel_MAP4-34RJ_Generic.csv`](./Lettel/MAP4-34RJ/WebdynSunPM/MET_Lettel_MAP4-34RJ_Generic.csv)<br>[`MET_Lettel_MAP4_345M_Generic.csv`](./Lettel/MAP4_345M/WebdynSunPM/MET_Lettel_MAP4_345M_Generic.csv)<br>[`OTH_Lettel_map4-345m_table_Generic.csv`](./Lettel/map4-345m_table/WebdynSunPM/OTH_Lettel_map4-345m_table_Generic.csv) | `100b375e30591ae0...` |
| `SRC-LET-005` | Protocol | **map4-34rj_table_modbus_en** | [map4-34rj_table_modbus_en.pdf](../sources/Lettel/map4-34rj_table_modbus_en.pdf) | `PDF` | [`MET_Lettel_MAP4-34RJ_Generic.csv`](./Lettel/MAP4-34RJ/WebdynSunPM/MET_Lettel_MAP4-34RJ_Generic.csv)<br>[`MET_Lettel_MAP4_345M_Generic.csv`](./Lettel/MAP4_345M/WebdynSunPM/MET_Lettel_MAP4_345M_Generic.csv)<br>[`OTH_Lettel_map4-345m_table_Generic.csv`](./Lettel/map4-345m_table/WebdynSunPM/OTH_Lettel_map4-345m_table_Generic.csv) | `6f05e3c670c1fccd...` |
| `SRC-LET-006` | Protocol | **mct4_table_modbus_en** | [mct4_table_modbus_en.pdf](../sources/Lettel/mct4_table_modbus_en.pdf) | `PDF` | [`MET_Lettel_MCT4-45_Generic.csv`](./Lettel/MCT4-45/WebdynSunPM/MET_Lettel_MCT4-45_Generic.csv) | `92e7a1feba9afbbd...` |
| `SRC-LET-007` | Protocol | **mct4_table_modbus_fr (1)** | [mct4_table_modbus_fr (1).pdf](../sources/Lettel/mct4_table_modbus_fr%20%281%29.pdf) | `PDF` | [`MET_Lettel_MCT4-45_Generic.csv`](./Lettel/MCT4-45/WebdynSunPM/MET_Lettel_MCT4-45_Generic.csv) | `f16f7bcb5aa6a479...` |
| `SRC-LET-008` | Protocol | **mct4_table_modbus_fr[283335]** | [mct4_table_modbus_fr[283335].pdf](../sources/Lettel/mct4_table_modbus_fr%5B283335%5D.pdf) | `PDF` | [`MET_Lettel_MCT4-45_Generic.csv`](./Lettel/MCT4-45/WebdynSunPM/MET_Lettel_MCT4-45_Generic.csv) | `61c241e08df9c566...` |
| `SRC-LET-009` | Protocol | **mcx2_table_modbus_fr** | [mcx2_table_modbus_fr.pdf](../sources/Lettel/mcx2_table_modbus_fr.pdf) | `PDF` | [`MET_Lettel_MCX2_Generic.csv`](./Lettel/MCX2/WebdynSunPM/MET_Lettel_MCX2_Generic.csv) | `8f636d57c284eaae...` |
| `SRC-LET-010` | Protocol | **mcx4-34v_table_modbus_en** | [mcx4-34v_table_modbus_en.pdf](../sources/Lettel/mcx4-34v_table_modbus_en.pdf) | `PDF` | [`MET_Lettel_MCX4-34V_Generic.csv`](./Lettel/MCX4-34V/WebdynSunPM/MET_Lettel_MCX4-34V_Generic.csv)<br>[`MET_Lettel_MCX4-34_Generic.csv`](./Lettel/MCX4-34/WebdynSunPM/MET_Lettel_MCX4-34_Generic.csv) | `694c4b619ae92441...` |
| `SRC-LET-011` | Protocol | **mcx4-34v_table_modbus_fr** | [mcx4-34v_table_modbus_fr.pdf](../sources/Lettel/mcx4-34v_table_modbus_fr.pdf) | `PDF` | [`MET_Lettel_MCX4-34V_Generic.csv`](./Lettel/MCX4-34V/WebdynSunPM/MET_Lettel_MCX4-34V_Generic.csv)<br>[`MET_Lettel_MCX4-34_Generic.csv`](./Lettel/MCX4-34/WebdynSunPM/MET_Lettel_MCX4-34_Generic.csv) | `59fb6837e9ff0078...` |

---

## Lovato
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-LOV-001` | Protocol | **Lovato_DMG_Series_Modbus_I317** | [Lovato_DMG_Series_Modbus_I317.pdf](../sources/Lovato/Lovato_DMG_Series_Modbus_I317.pdf) | `PDF` | [`MET_Lovato_DMG_Series_Generic.csv`](./Lovato/DMG_Series/WebdynSunPM/MET_Lovato_DMG_Series_Generic.csv) | `08fcb9a2d4737647...` |

---

## Lufft
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-LUF-001` | Protocol | **Lufft_WS200_WS600_UMB_Operating_Manual_EN** | [Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf](../sources/Lufft/Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf) | `PDF` | [`MET_Lufft_WS600_Generic.csv`](./Lufft/WS600/WebdynSunPM/MET_Lufft_WS600_Generic.csv)<br>[`SEN_Lufft_WS100_UMB_Generic.csv`](./Lufft/WS100_UMB/WebdynSunPM/SEN_Lufft_WS100_UMB_Generic.csv)<br>[`SEN_Lufft_WS200_UMB_Generic.csv`](./Lufft/WS200_UMB/WebdynSunPM/SEN_Lufft_WS200_UMB_Generic.csv)<br>[`SEN_Lufft_WS300_UMB_Generic.csv`](./Lufft/WS300_UMB/WebdynSunPM/SEN_Lufft_WS300_UMB_Generic.csv)<br>[`SEN_Lufft_WS301_UMB_Generic.csv`](./Lufft/WS301_UMB/WebdynSunPM/SEN_Lufft_WS301_UMB_Generic.csv)<br>*(+7 more files)* | `43f8504f76014f8a...` |
| `SRC-LUF-002` | Protocol | **Manual_WS10_FR** | [Manual_WS10_FR.pdf](../sources/Lufft/Manual_WS10_FR.pdf) | `PDF` | [`SEN_Lufft_WS10_Generic.csv`](./Lufft/WS10/WebdynSunPM/SEN_Lufft_WS10_Generic.csv) | `4bc233e2f52aa95b...` |

---

## MCI
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MCI-001` | Protocol | **RI-D140-C-COMM-V01** | [RI-D140-C-COMM-V01.pdf](../sources/MCI/RI-D140-C-COMM-V01.pdf) | `PDF` | [`MET_MCI_RI-D140-C_Generic.csv`](./MCI/RI-D140-C/WebdynSunPM/MET_MCI_RI-D140-C_Generic.csv) | `6323746c9db45a6f...` |
| `SRC-MCI-002` | Protocol | **ins-CONTAX-D-6041-BUS** | [ins-CONTAX-D-6041-BUS.pdf](../sources/MCI/ins-CONTAX-D-6041-BUS.pdf) | `PDF` | [`OTH_MCI_contax_d_Generic.csv`](./MCI/contax_d/WebdynSunPM/OTH_MCI_contax_d_Generic.csv) | `8215319a6a27fece...` |

---

## MarsRenewable
- **Standard Protocol**: Modbus TCP (FC 03, 04, 06, 16)
- **Baudrate & Framing**: TCP Port 502 | Modbus TCP encapsulation
- **Addressing & Endianness**: 0-based | Word Order: Big-Endian
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MAR-001` | Protocol | **MarsLocalController_IO List_ModbusTCP_V7.0** | [MarsLocalController_IO List_ModbusTCP_V7.0.xlsx](../sources/MarsRenewable/MarsLocalController_IO%20List_ModbusTCP_V7.0.xlsx) | `XLSX` | [`COM_MarsRenewable_LocalController_EMS_Generic.csv`](./MarsRenewable/LocalController_EMS/WebdynSunPM/COM_MarsRenewable_LocalController_EMS_Generic.csv) | `a7604630355335c4...` |

---

## Maximet
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MAX-001` | Protocol | **1957-ps-021-maximet-manual-iss14** | [1957-ps-021-maximet-manual-iss14.pdf](../sources/Maximet/1957-ps-021-maximet-manual-iss14.pdf) | `PDF` | [`SEN_Maximet_GMX600_Generic.csv`](./Maximet/GMX600/WebdynSunPM/SEN_Maximet_GMX600_Generic.csv) | `30d38e0ee7b94700...` |

---

## Measurlogic
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MEA-001` | Protocol | **Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A** | [Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf](../sources/Measurlogic/Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf) | `PDF` | [`MET_Measurlogic_DTS_AC_Series_Generic.csv`](./Measurlogic/DTS_AC_Series/WebdynSunPM/MET_Measurlogic_DTS_AC_Series_Generic.csv)<br>[`MET_Measurlogic_DTS_DC_Series_Generic.csv`](./Measurlogic/DTS_DC_Series/WebdynSunPM/MET_Measurlogic_DTS_DC_Series_Generic.csv) | `e2473393515369c5...` |
| `SRC-MEA-002` | Protocol | **Measurlogic-DTS-Modbus-Map-R23D-1** | [Measurlogic-DTS-Modbus-Map-R23D-1.pdf](../sources/Measurlogic/Measurlogic-DTS-Modbus-Map-R23D-1.pdf) | `PDF` | [`MET_Measurlogic_DTS_AC_Series_Generic.csv`](./Measurlogic/DTS_AC_Series/WebdynSunPM/MET_Measurlogic_DTS_AC_Series_Generic.csv)<br>[`MET_Measurlogic_DTS_DC_Series_Generic.csv`](./Measurlogic/DTS_DC_Series/WebdynSunPM/MET_Measurlogic_DTS_DC_Series_Generic.csv) | `e6c1b36d09f52ce2...` |

---

## MeierNT
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MEI-001` | Protocol | **ADL-SR_ModBus-Registers_Customer_EN** | [ADL-SR_ModBus-Registers_Customer_EN.pdf](../sources/MeierNT/ADL-SR_ModBus-Registers_Customer_EN.pdf) | `PDF` | [`SEN_MeierNT_ADL-SR_Generic.csv`](./MeierNT/ADL-SR/WebdynSunPM/SEN_MeierNT_ADL-SR_Generic.csv)<br>[`SEN_MeierNT_MEIER_ADL-SR_Generic.csv`](./MeierNT/MEIER_ADL-SR/WebdynSunPM/SEN_MeierNT_MEIER_ADL-SR_Generic.csv) | `ac5d5e2661e73065...` |

---

## MitsubishiElectric
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MIT-001` | Protocol | **Mitsubishi_FR_E800_Communication_Manual** | [Mitsubishi_FR_E800_Communication_Manual.pdf](../sources/MitsubishiElectric/Mitsubishi_FR_E800_Communication_Manual.pdf) | `PDF` | [`OTH_MitsubishiElectric_FR_E800_VFD_Generic.csv`](./MitsubishiElectric/FR_E800_VFD/WebdynSunPM/OTH_MitsubishiElectric_FR_E800_VFD_Generic.csv) | `b36cc84b3913680f...` |

---

## Morningstar
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MOR-001` | Protocol | **Morningstar_SunSaver_MPPT_Modbus_v11_EN** | [Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf](../sources/Morningstar/Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf) | `PDF` | [`OTH_Morningstar_SunSaver_MPPT_Generic.csv`](./Morningstar/SunSaver_MPPT/WebdynSunPM/OTH_Morningstar_SunSaver_MPPT_Generic.csv) | `5fa76468db542653...` |
| `SRC-MOR-002` | Protocol | **TriStar_MPPT_Modbus_Specification** | [TriStar_MPPT_Modbus_Specification.pdf](../sources/Morningstar/TriStar_MPPT_Modbus_Specification.pdf) | `PDF` | [`OTH_Morningstar_TriStar_MPPT_Generic.csv`](./Morningstar/TriStar_MPPT/WebdynSunPM/OTH_Morningstar_TriStar_MPPT_Generic.csv) | `175cffda01cb2159...` |

---

## Moxa
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-MOX-001` | Protocol | **Moxa_ioLogik_E1200_User_Manual** | [Moxa_ioLogik_E1200_User_Manual.pdf](../sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf) | `PDF` | [`OTH_Moxa_ioLogik_E1210_Generic.csv`](./Moxa/ioLogik_E1210/WebdynSunPM/OTH_Moxa_ioLogik_E1210_Generic.csv)<br>[`OTH_Moxa_ioLogik_E1212_Generic.csv`](./Moxa/ioLogik_E1212/WebdynSunPM/OTH_Moxa_ioLogik_E1212_Generic.csv)<br>[`OTH_Moxa_ioLogik_E1213_Generic.csv`](./Moxa/ioLogik_E1213/WebdynSunPM/OTH_Moxa_ioLogik_E1213_Generic.csv)<br>[`OTH_Moxa_ioLogik_E1214_Generic.csv`](./Moxa/ioLogik_E1214/WebdynSunPM/OTH_Moxa_ioLogik_E1214_Generic.csv)<br>[`OTH_Moxa_ioLogik_E1240_Generic.csv`](./Moxa/ioLogik_E1240/WebdynSunPM/OTH_Moxa_ioLogik_E1240_Generic.csv)<br>*(+3 more files)* | `eb88ec09f6ed7a74...` |

---

## NIBE
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-NIB-001` | Protocol | **NIBE_Modbus_S_Series_M12676EN** | [NIBE_Modbus_S_Series_M12676EN.pdf](../sources/NIBE/NIBE_Modbus_S_Series_M12676EN.pdf) | `PDF` | [`COM_NIBE_SMO_S40_Controller_Generic.csv`](./NIBE/SMO_S40_Controller/WebdynSunPM/COM_NIBE_SMO_S40_Controller_Generic.csv)<br>[`OTH_NIBE_F2040_HeatPump_Generic.csv`](./NIBE/F2040_HeatPump/WebdynSunPM/OTH_NIBE_F2040_HeatPump_Generic.csv)<br>[`OTH_NIBE_S1155_S1255_HeatPump_Generic.csv`](./NIBE/S1155_S1255_HeatPump/WebdynSunPM/OTH_NIBE_S1155_S1255_HeatPump_Generic.csv) | `132820fb83849019...` |

---

## ORNO
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ORN-001` | Protocol | **ORNO_OR-WE-514_515_Modbus** | [ORNO_OR-WE-514_515_Modbus.pdf](../sources/ORNO/ORNO_OR-WE-514_515_Modbus.pdf) | `PDF` | [`MET_ORNO_OR_WE_514_515_Generic.csv`](./ORNO/OR_WE_514_515/WebdynSunPM/MET_ORNO_OR_WE_514_515_Generic.csv) | `6a9d42d0ea28a40d...` |

---

## PDL
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-PDL-001` | Protocol | **Elite_440_Modbus_Mapping** | [Elite_440_Modbus_Mapping.xlsx](../sources/PDL/Elite_440_Modbus_Mapping.xlsx) | `XLSX` | [`MET_PDL_Elite440_Generic.csv`](./PDL/Elite440/WebdynSunPM/MET_PDL_Elite440_Generic.csv) | `ed3b14d783a9b631...` |

---

## PQPlus
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-PQP-001` | Protocol | **14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96** | [14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv](../sources/PQPlus/14178-PM_MODBUS_RTU_CPT_PQPLUS_UMD96.csv) | `CSV` | [`MET_AEberle_14178-PM_MODBUS_Generic.csv`](./AEberle/14178-PM_MODBUS/WebdynSunPM/MET_AEberle_14178-PM_MODBUS_Generic.csv)<br>[`MET_PQPlus_UMD96_Generic.csv`](./PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) | `e20ce8c459407b27...` |
| `SRC-PQP-002` | Protocol | **pqplus-com-protokoll-modbus_3_0** | [pqplus-com-protokoll-modbus_3_0.pdf](../sources/PQPlus/pqplus-com-protokoll-modbus_3_0.pdf) | `PDF` | [`MET_AEberle_14178-PM_MODBUS_Generic.csv`](./AEberle/14178-PM_MODBUS/WebdynSunPM/MET_AEberle_14178-PM_MODBUS_Generic.csv)<br>[`MET_PQPlus_UMD96_Generic.csv`](./PQPlus/UMD96/WebdynSunPM/MET_PQPlus_UMD96_Generic.csv) | `766db730562de093...` |

---

## Panasonic
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-PAN-001` | Protocol | **kw8m_akw8115_users_e** | [kw8m_akw8115_users_e.pdf](../sources/Panasonic/kw8m_akw8115_users_e.pdf) | `PDF` | [`MET_Panasonic_AKW8115_Generic.csv`](./Panasonic/AKW8115/WebdynSunPM/MET_Panasonic_AKW8115_Generic.csv) | `500ea117230b83b4...` |

---

## PhoenixContact
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-PHO-001` | Protocol | **Phoenix-Contact-EEM-EM375-Energy-Meters-With-MID-Approval-User-Manual** | [Phoenix-Contact-EEM-EM375-Energy-Meters-With-MID-Approval-User-Manual.pdf](../sources/PhoenixContact/Phoenix-Contact-EEM-EM375-Energy-Meters-With-MID-Approval-User-Manual.pdf) | `PDF` | [`MET_PhoenixContact_EEM_EM375_Generic.csv`](./PhoenixContact/EEM_EM375/WebdynSunPM/MET_PhoenixContact_EEM_EM375_Generic.csv) | `ce5a4445617485a6...` |

---

## Pixii
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-PIX-001` | Protocol | **U8022_06ENG_2v20_Configuration_Guide_Pixii_Powershaper_Modbus_Mapping** | [U8022_06ENG_2v20_Configuration_Guide_Pixii_Powershaper_Modbus_Mapping.pdf](../sources/Pixii/U8022_06ENG_2v20_Configuration_Guide_Pixii_Powershaper_Modbus_Mapping.pdf) | `PDF` | [`BAT_Pixii_PowerShaper_Generic.csv`](./Pixii/PowerShaper/WebdynSunPM/BAT_Pixii_PowerShaper_Generic.csv) | `bc3f9d3e7e35f201...` |

---

## Polier
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-POL-001` | Protocol | **mtr5lmod-compteur-electrique-polier** | [mtr5lmod-compteur-electrique-polier.pdf](../sources/Polier/mtr5lmod-compteur-electrique-polier.pdf) | `PDF` | [`MET_Polier_MTR5LMOD_Generic.csv`](./Polier/MTR5LMOD/WebdynSunPM/MET_Polier_MTR5LMOD_Generic.csv) | `aa546ee4cafbf230...` |
| `SRC-POL-002` | Protocol | **mtr5lmod-table-modbus-1** | [mtr5lmod-table-modbus-1.xlsx](../sources/Polier/mtr5lmod-table-modbus-1.xlsx) | `XLSX` | [`MET_Polier_MTR5LMOD_Generic.csv`](./Polier/MTR5LMOD/WebdynSunPM/MET_Polier_MTR5LMOD_Generic.csv) | `6f914d15652b9314...` |

---

## RayleighInstruments
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-RAY-001` | Protocol | **RI-F400-C-COMM-V01** | [RI-F400-C-COMM-V01.pdf](../sources/RayleighInstruments/RI-F400-C-COMM-V01.pdf) | `PDF` | [`MET_RayleighInstruments_RI_F400_C_Generic.csv`](./RayleighInstruments/RI_F400_C/WebdynSunPM/MET_RayleighInstruments_RI_F400_C_Generic.csv) | `c009dc6c1988e521...` |

---

## Refusol
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-REF-001` | Protocol | **Datasheet REFU 100K** | [Datasheet REFU 100K.pdf](../sources/Refusol/Datasheet%20REFU%20100K.pdf) | `PDF` | [`INV_Refusol_GENERIC_Generic.csv`](./Refusol/Generic/WebdynSunPM/INV_Refusol_GENERIC_Generic.csv)<br>[`OTH_Refusol_REFU-Modbus_Protocol_Generic.csv`](./Refusol/REFU-Modbus_Protocol/WebdynSunPM/OTH_Refusol_REFU-Modbus_Protocol_Generic.csv) | `267293817bab5dbd...` |

---

## SAJ
- **Standard Protocol**: Modbus RTU (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600 bps | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 0x3000.. / 0x4000..) | Word Order: Big-Endian
- **Indexed Documents**: `6` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SAJ-001` | Protocol | **CM2 Smart CI BESS Datasheet-New-EN** | [CM2 Smart CI BESS Datasheet-New-EN.pdf](../sources/SAJ/CM2%20Smart%20CI%20BESS%20Datasheet-New-EN.pdf) | `PDF` | [`OTH_SAJ_CM2-_Generic.csv`](./SAJ/CM2-/WebdynSunPM/OTH_SAJ_CM2-_Generic.csv) | `15489da578601277...` |
| `SRC-SAJ-002` | Protocol | **H2-3~6K-S2 single phase communication protocol -2022.12.02-EN** | [H2-3~6K-S2 single phase communication protocol -2022.12.02-EN.pdf](../sources/SAJ/H2-3~6K-S2%20single%20phase%20communication%20protocol%20-2022.12.02-EN.pdf) | `PDF` | [`INV_SAJ_H2_3_6K_S2_Generic.csv`](./SAJ/H2_3_6K_S2/WebdynSunPM/INV_SAJ_H2_3_6K_S2_Generic.csv) | `5a07485335e123aa...` |
| `SRC-SAJ-003` | Protocol | **Modbus protocol for SAJ CM2-EMS Module-EN-2026.02** | [Modbus protocol for SAJ CM2-EMS Module-EN-2026.02.xlsx](../sources/SAJ/Modbus%20protocol%20for%20SAJ%20CM2-EMS%20Module-EN-2026.02.xlsx) | `XLSX` | [`OTH_SAJ_CM2-_Generic.csv`](./SAJ/CM2-/WebdynSunPM/OTH_SAJ_CM2-_Generic.csv) | `7ff9d0ae06b337a3...` |
| `SRC-SAJ-004` | Protocol | **SAJ_MODBUS-communication protocol-R5R6C6 V7.2 (004)** | [SAJ_MODBUS-communication protocol-R5R6C6 V7.2 (004).pdf](../sources/SAJ/SAJ_MODBUS-communication%20protocol-R5R6C6%20V7.2%20%28004%29.pdf) | `PDF` | [`INV_SAJ_PLUS_R5_Generic.csv`](./SAJ/PLUS_R5/WebdynSunPM/INV_SAJ_PLUS_R5_Generic.csv)<br>[`INV_SAJ_R5_R6_Generic.csv`](./SAJ/R5_R6/WebdynSunPM/INV_SAJ_R5_R6_Generic.csv)<br>[`INV_SAJ_R6_Generic.csv`](./SAJ/R6/WebdynSunPM/INV_SAJ_R6_Generic.csv) | `05f83b64cf6a23f1...` |
| `SRC-SAJ-005` | Protocol | **Suntrio-TL Modbus protocal** | [Suntrio-TL Modbus protocal.pdf](../sources/SAJ/Suntrio-TL%20Modbus%20protocal.pdf) | `PDF` | [`INV_SAJ_sunTrioTL_Generic.csv`](./SAJ/sunTrioTL/WebdynSunPM/INV_SAJ_sunTrioTL_Generic.csv) | `f7d8fc69aef1826d...` |
| `SRC-SAJ-006` | Protocol | **Sununo Plus User Manual-2020-9-08 V0.2** | [Sununo Plus User Manual-2020-9-08 V0.2.pdf](../sources/SAJ/Sununo%20Plus%20User%20Manual-2020-9-08%20V0.2.pdf) | `PDF` | [`INV_SAJ_SunUno-Trio_Generic.csv`](./SAJ/SunUno-Trio/WebdynSunPM/INV_SAJ_SunUno-Trio_Generic.csv)<br>[`INV_SAJ_Sununo_Plus_Generic.csv`](./SAJ/Sununo_Plus/WebdynSunPM/INV_SAJ_Sununo_Plus_Generic.csv) | `a05221fc6b0e5343...` |

---

## SMA
- **Standard Protocol**: SMA Speedwire / Modbus TCP / SunSpec (FC 03, 04)
- **Baudrate & Framing**: 19200 bps (RS485) / TCP 502 | 8 data bits, None/Even parity, 1 stop bit
- **Addressing & Endianness**: 0-based / Register 30001.. | Word Order: Big-Endian (MSW first)
- **Indexed Documents**: `20` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SMA-001` | Protocol | **CORE2_STP_110-60_Sunspec_Modbus_Model_PICS_Overview_V12** | [CORE2_STP_110-60_Sunspec_Modbus_Model_PICS_Overview_V12.xlsx](../sources/SMA/CORE2_STP_110-60_Sunspec_Modbus_Model_PICS_Overview_V12.xlsx) | `XLSX` | [`INV_SMA_CORE2_STP_110_60_Controls.csv`](./SMA/CORE2_STP_110_60_Controls/WebdynSunPM/INV_SMA_CORE2_STP_110_60_Controls.csv)<br>[`INV_SMA_CORE2_STP_110_60_SunSpec.csv`](./SMA/CORE2_STP_110_60_SunSpec/WebdynSunPM/INV_SMA_CORE2_STP_110_60_SunSpec.csv)<br>[`INV_SMA_Sunny_Tripower_Core2_Generic.csv`](./SMA/Sunny_Tripower_Core2/WebdynSunPM/INV_SMA_Sunny_Tripower_Core2_Generic.csv) | `79ef8ca3157873a4...` |
| `SRC-SMA-002` | Protocol | **CORE2_Sunspec_Modbus_Model_prelim210114 (1)** | [CORE2_Sunspec_Modbus_Model_prelim210114 (1).xlsx](../sources/SMA/CORE2_Sunspec_Modbus_Model_prelim210114%20%281%29.xlsx) | `XLSX` | [`INV_SMA_Sunny_Tripower_Core2_Generic.csv`](./SMA/Sunny_Tripower_Core2/WebdynSunPM/INV_SMA_Sunny_Tripower_Core2_Generic.csv) | `99381836c026b57c...` |
| `SRC-SMA-003` | Protocol | **ClusterController-BA-fr-16** | [ClusterController-BA-fr-16.pdf](../sources/SMA/ClusterController-BA-fr-16.pdf) | `PDF` | [`COM_SMA_ClusterController_Generic.csv`](./SMA/ClusterController/WebdynSunPM/COM_SMA_ClusterController_Generic.csv) | `f9d9eca5341de1eb...` |
| `SRC-SMA-004` | Protocol | **ClusterController_MODBUS-TI-en-17** | [ClusterController_MODBUS-TI-en-17.pdf](../sources/SMA/ClusterController_MODBUS-TI-en-17.pdf) | `PDF` | [`COM_SMA_ClusterController_Generic.csv`](./SMA/ClusterController/WebdynSunPM/COM_SMA_ClusterController_Generic.csv) | `2720c97559f24fe7...` |
| `SRC-SMA-005` | Protocol | **SMA-Modbus-general-TI-en-10** | [SMA-Modbus-general-TI-en-10.pdf](../sources/SMA/SMA-Modbus-general-TI-en-10.pdf) | `PDF` | *Manufacturer reference* | `2e1e8910de1e7c29...` |
| `SRC-SMA-006` | Protocol | **SMA_Modbus-TI-en-15** | [SMA_Modbus-TI-en-15.pdf](../sources/SMA/SMA_Modbus-TI-en-15.pdf) | `PDF` | [`INV_SMA_Sunny_Tripower_Core2_Generic.csv`](./SMA/Sunny_Tripower_Core2/WebdynSunPM/INV_SMA_Sunny_Tripower_Core2_Generic.csv) | `e4bf8d97f891aed6...` |
| `SRC-SMA-007` | Protocol | **SMA_Modbus-TI-en-22** | [SMA_Modbus-TI-en-22.xlsx](../sources/SMA/SMA_Modbus-TI-en-22.xlsx) | `XLSX` | [`BAT_SMA_SBS2_5_1VL_40_Generic.csv`](./SMA/SBS2_5_1VL_40/WebdynSunPM/BAT_SMA_SBS2_5_1VL_40_Generic.csv)<br>[`BAT_SMA_SB_3600_5000SE_10_Generic.csv`](./SMA/SB_3600_5000SE_10/WebdynSunPM/BAT_SMA_SB_3600_5000SE_10_Generic.csv)<br>[`BAT_SMA_SI_30_80H_11_Generic.csv`](./SMA/SI_30_80H_11/WebdynSunPM/BAT_SMA_SI_30_80H_11_Generic.csv)<br>[`INV_SMA_SB_n000TL_JP_22_Generic.csv`](./SMA/SB_n000TL_JP_22/WebdynSunPM/INV_SMA_SB_n000TL_JP_22_Generic.csv)<br>[`INV_SMA_SB_n000TL_US_22_Generic.csv`](./SMA/SB_n000TL_US_22/WebdynSunPM/INV_SMA_SB_n000TL_US_22_Generic.csv)<br>*(+12 more files)* | `cbd315ef834060c4...` |
| `SRC-SMA-016` | Protocol | **STP125-70** | [SMA-Modbus-TI-de-10.pdf](../sources/SMA/STP125-70/SMA-Modbus-TI-de-10.pdf) | `PDF` | *Manufacturer reference* | `1a86423f40bb17fe...` |
| `SRC-SMA-017` | Protocol | **STP125-70** | [SMA-Modbus-TI-en-10.pdf](../sources/SMA/STP125-70/SMA-Modbus-TI-en-10.pdf) | `PDF` | *Manufacturer reference* | `cd2acca7d960b099...` |
| `SRC-SMA-018` | Protocol | **STP125-70** | [parameterlist_de.html](../sources/SMA/STP125-70/parameterlist_de.html) | `HTML` | *Manufacturer reference* | `96e2c993a358ad1b...` |
| `SRC-SMA-019` | Protocol | **STP125-70** | [parameterlist_en.html](../sources/SMA/STP125-70/parameterlist_en.html) | `HTML` | [`INV_SMA_STP_125_70_Generic.csv`](./SMA/STP_125_70/WebdynSunPM/INV_SMA_STP_125_70_Generic.csv) | `9b31ccd191ce6ca7...` |
| `SRC-SMA-020` | Protocol | **STP125-70** | [parameterlist_fr.html](../sources/SMA/STP125-70/parameterlist_fr.html) | `HTML` | *Manufacturer reference* | `baa4ff02bfec280c...` |
| `SRC-SMA-008` | Protocol | **SUNNY TRIPOWER 125** | [SUNNY TRIPOWER 125.pdf](../sources/SMA/SUNNY%20TRIPOWER%20125.pdf) | `PDF` | [`INV_SMA_Sunny_Boy_Generic.csv`](./SMA/Sunny_Boy/WebdynSunPM/INV_SMA_Sunny_Boy_Generic.csv)<br>[`INV_SMA_Sunny_Central_Generic.csv`](./SMA/SUNNY_CENTRAL/WebdynSunPM/INV_SMA_Sunny_Central_Generic.csv)<br>[`INV_SMA_Sunny_Central_Storage_Generic.csv`](./SMA/Sunny_Central_Storage/WebdynSunPM/INV_SMA_Sunny_Central_Storage_Generic.csv)<br>[`INV_SMA_Sunny_Tripower_Core2_Generic.csv`](./SMA/Sunny_Tripower_Core2/WebdynSunPM/INV_SMA_Sunny_Tripower_Core2_Generic.csv)<br>[`INV_SMA_Sunny_Tripower_SHP_Generic.csv`](./SMA/Sunny_Tripower_SHP/WebdynSunPM/INV_SMA_Sunny_Tripower_SHP_Generic.csv)<br>*(+1 more files)* | `d02c88bce69281cb...` |
| `SRC-SMA-009` | Protocol | **SUNNY TRIPOWER X60 (STP 50-80 - STP 60-80)** | [SUNNY TRIPOWER X60 (STP 50-80 - STP 60-80).pdf](../sources/SMA/SUNNY%20TRIPOWER%20X60%20%28STP%2050-80%20-%20STP%2060-80%29.pdf) | `PDF` | [`INV_SMA_Sunny_Boy_Generic.csv`](./SMA/Sunny_Boy/WebdynSunPM/INV_SMA_Sunny_Boy_Generic.csv)<br>[`INV_SMA_Sunny_Central_Generic.csv`](./SMA/SUNNY_CENTRAL/WebdynSunPM/INV_SMA_Sunny_Central_Generic.csv)<br>[`INV_SMA_Sunny_Central_Storage_Generic.csv`](./SMA/Sunny_Central_Storage/WebdynSunPM/INV_SMA_Sunny_Central_Storage_Generic.csv)<br>[`INV_SMA_Sunny_Tripower_Core2_Generic.csv`](./SMA/Sunny_Tripower_Core2/WebdynSunPM/INV_SMA_Sunny_Tripower_Core2_Generic.csv)<br>[`INV_SMA_Sunny_Tripower_SHP_Generic.csv`](./SMA/Sunny_Tripower_SHP/WebdynSunPM/INV_SMA_Sunny_Tripower_SHP_Generic.csv)<br>*(+1 more files)* | `a102abf3bd4220ca...` |
| `SRC-SMA-010` | Protocol | **WEBBOX-MODBUS-TB-en-19** | [WEBBOX-MODBUS-TB-en-19.pdf](../sources/SMA/WEBBOX-MODBUS-TB-en-19.pdf) | `PDF` | [`INV_SMA_Webbox_Generic.csv`](./SMA/Webbox/WebdynSunPM/INV_SMA_Webbox_Generic.csv) | `c249f177b75c0fc2...` |
| `SRC-SMA-011` | Protocol | **WEBBOX_SC-COM-MODBUS-TD-en-16** | [WEBBOX_SC-COM-MODBUS-TD-en-16.pdf](../sources/SMA/WEBBOX_SC-COM-MODBUS-TD-en-16.pdf) | `PDF` | [`COM_SMA_ClusterController_Generic.csv`](./SMA/ClusterController/WebdynSunPM/COM_SMA_ClusterController_Generic.csv)<br>[`COM_SMA_ComGateway_Generic.csv`](./SMA/ComGateway/WebdynSunPM/COM_SMA_ComGateway_Generic.csv)<br>[`COM_SMA_DataManager_M_Generic.csv`](./SMA/DataManager_M/WebdynSunPM/COM_SMA_DataManager_M_Generic.csv)<br>[`INV_SMA_Webbox_Generic.csv`](./SMA/Webbox/WebdynSunPM/INV_SMA_Webbox_Generic.csv) | `23a634b5e12902c0...` |
| `SRC-SMA-012` | Protocol | **WPM01DC8D_SMA_STPX_S4E** | [WPM01DC8D_SMA_STPX_S4E.csv](../sources/SMA/WPM01DC8D_SMA_STPX_S4E.csv) | `CSV` | [`INV_SMA_Sunny_Tripower_X_Generic.csv`](./SMA/Sunny_Tripower_X/WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv) | `259dd9b4576239d5...` |
| `SRC-SMA-013` | Protocol | **parameterlist_fr** | [parameterlist_fr.html](../sources/SMA/parameterlist_fr.html) | `HTML` | *Manufacturer reference* | `f8a2d172a250294f...` |
| `SRC-SMA-014` | Protocol | **parameterlist_fr_STP50-41** | [parameterlist_fr_STP50-41.html](../sources/SMA/parameterlist_fr_STP50-41.html) | `HTML` | [`INV_SMA_STP_50_41_Generic.csv`](./SMA/STP_50_41/WebdynSunPM/INV_SMA_STP_50_41_Generic.csv)<br>[`INV_SMA_Sunny_Tripower_X_Generic.csv`](./SMA/Sunny_Tripower_X/WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv) | `5d42a221a5a79f5d...` |
| `SRC-SMA-015` | Protocol | **parameterlist_fr_V3_16_20_R** | [parameterlist_fr_V3_16_20_R.html](../sources/SMA/parameterlist_fr_V3_16_20_R.html) | `HTML` | [`INV_SMA_Sunny_Tripower_X_Generic.csv`](./SMA/Sunny_Tripower_X/WebdynSunPM/INV_SMA_Sunny_Tripower_X_Generic.csv) | `d33b351ea5b058f1...` |

---

## SRegeltechnik
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SRE-001` | Protocol | **rtm-1-modbus__gb** | [rtm-1-modbus__gb.pdf](../sources/SRegeltechnik/rtm-1-modbus__gb.pdf) | `PDF` | [`SEN_SRegeltechnik_S_REGELTECHNIK_Generic.csv`](./SRegeltechnik/S_REGELTECHNIK/WebdynSunPM/SEN_SRegeltechnik_S_REGELTECHNIK_Generic.csv)<br>[`SEN_Termasgard_RTM1_Generic.csv`](./Termasgard/RTM1/WebdynSunPM/SEN_Termasgard_RTM1_Generic.csv) | `761a67a6fc3d4c61...` |

---

## Saci
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SAC-001` | Protocol | **SACI_ENG_M1DL3_RS485_MANUAL** | [SACI_ENG_M1DL3_RS485_MANUAL.pdf](../sources/Saci/SACI_ENG_M1DL3_RS485_MANUAL.pdf) | `PDF` | [`MET_Saci_MDL3-MID_M1DL3T-MID_Generic.csv`](./Saci/MDL3-MID_M1DL3T-MID/WebdynSunPM/MET_Saci_MDL3-MID_M1DL3T-MID_Generic.csv) | `d2cdfa2df46b0b0d...` |

---

## Salicru
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SAL-001` | Protocol | **IN73901** | [IN73901.pdf](../sources/Salicru/IN73901.pdf) | `PDF` | [`INV_Salicru_EQUINOX2_Generic.csv`](./Salicru/EQUINOX2/WebdynSunPM/INV_Salicru_EQUINOX2_Generic.csv) | `7c09a1ce1c30361c...` |

---

## Schneider
- **Standard Protocol**: Modbus RTU / TCP (FC 03, 04)
- **Baudrate & Framing**: 19200, 38400 bps / TCP 502 | 8 data bits, Even/No parity, 1 stop bit
- **Addressing & Endianness**: 1-based (Register 3001.. / 4001..) | Word Order: Big-Endian (AB CD)
- **Indexed Documents**: `20` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SCH-001` | Protocol | **AN20180607_Conext-CL125-Modbus-Application-Note-inc-Modbus-Map-976-0405-01-01_Rev-A_ENG** | [AN20180607_Conext-CL125-Modbus-Application-Note-inc-Modbus-Map-976-0405-01-01_Rev-A_ENG.pdf](../sources/Schneider/AN20180607_Conext-CL125-Modbus-Application-Note-inc-Modbus-Map-976-0405-01-01_Rev-A_ENG.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `9f54df9db0ee76f2...` |
| `SRC-SCH-002` | Protocol | **CL-Series-Modbus-Interface-Guide_990-91443** | [CL-Series-Modbus-Interface-Guide_990-91443.pdf](../sources/Schneider/CL-Series-Modbus-Interface-Guide_990-91443.pdf) | `PDF` | [`INV_Schneider_30-33-50-CL_Generic.csv`](./Schneider/30-33-50-CL/WebdynSunPM/INV_Schneider_30-33-50-CL_Generic.csv)<br>[`INV_Schneider_CL30-33-50_Generic.csv`](./Schneider/CL30-33-50/WebdynSunPM/INV_Schneider_CL30-33-50_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `dc7110da7aa536d6...` |
| `SRC-SCH-003` | Protocol | **Conext-CL-60-Modbus-Registers-Map** | [Conext-CL-60-Modbus-Registers-Map.pdf](../sources/Schneider/Conext-CL-60-Modbus-Registers-Map.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `3f42f6102cdcca55...` |
| `SRC-SCH-004` | Protocol | **Conext-CL_Modbus-Registers-Map_Rev1.5** | [Conext-CL_Modbus-Registers-Map_Rev1.5.pdf](../sources/Schneider/Conext-CL_Modbus-Registers-Map_Rev1.5.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `bfcf85406df27736...` |
| `SRC-SCH-005` | Protocol | **Conext-RL-Using-Modbus-Application-Note** | [Conext-RL-Using-Modbus-Application-Note.pdf](../sources/Schneider/Conext-RL-Using-Modbus-Application-Note.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `cf8fd0c6148934a0...` |
| `SRC-SCH-006` | Protocol | **Conext-RL_installation-demarrage** | [Conext-RL_installation-demarrage.pdf](../sources/Schneider/Conext-RL_installation-demarrage.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `b1fb5b0cc1b60174...` |
| `SRC-SCH-007` | Protocol | **Conext-TL-Using-Modbus-Application-Note** | [Conext-TL-Using-Modbus-Application-Note.pdf](../sources/Schneider/Conext-TL-Using-Modbus-Application-Note.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `d2289135a84ff461...` |
| `SRC-SCH-008` | Protocol | **Energy-Meters_A9MEM3555 table de registre** | [Energy-Meters_A9MEM3555 table de registre.pdf](../sources/Schneider/Energy-Meters_A9MEM3555%20table%20de%20registre.pdf) | `PDF` | [`MET_Schneider_IEM_3xxx_Generic.csv`](./Schneider/IEM_3xxx/WebdynSunPM/MET_Schneider_IEM_3xxx_Generic.csv)<br>[`MET_Schneider_iEM3X00_Generic.csv`](./Schneider/iEM3X00/WebdynSunPM/MET_Schneider_iEM3X00_Generic.csv) | `0bc0683f8b42e277...` |
| `SRC-SCH-009` | Protocol | **ION9000_Modbus_Map_004.005.000** | [ION9000_Modbus_Map_004.005.000.xlsx](../sources/Schneider/ION9000_Modbus_Map_004.005.000.xlsx) | `XLSX` | [`MET_Schneider_PM5000_IEM3000_Generic.csv`](./Schneider/PM5000_IEM3000/WebdynSunPM/MET_Schneider_PM5000_IEM3000_Generic.csv)<br>[`OTH_Schneider_ION9000_Modbus_Generic.csv`](./Schneider/ION9000_Modbus/WebdynSunPM/OTH_Schneider_ION9000_Modbus_Generic.csv)<br>[`OTH_Schneider_PM8000_Modbus_Generic.csv`](./Schneider/PM8000_Modbus/WebdynSunPM/OTH_Schneider_PM8000_Modbus_Generic.csv) | `fd046c845dc43a11...` |
| `SRC-SCH-010` | Protocol | **Onduleurs triphasés raccordés au réseau Conext CL Conext CL 20000E Conext CL 25000E** | [Onduleurs triphasés raccordés au réseau Conext CL Conext CL 20000E Conext CL 25000E.pdf](../sources/Schneider/Onduleurs%20triphas%C3%A9s%20raccord%C3%A9s%20au%20r%C3%A9seau%20Conext%20CL%20Conext%20CL%2020000E%20Conext%20CL%2025000E.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `1dfc326ac1d66059...` |
| `SRC-SCH-011` | Protocol | **PM5100_PM5300_PMC Register List** | [PM5100_PM5300_PMC Register List.xls](../sources/Schneider/PM5100_PM5300_PMC%20Register%20List.xls) | `XLS` | [`MET_Schneider_PMC_Generic.csv`](./Schneider/PMC/WebdynSunPM/MET_Schneider_PMC_Generic.csv) | `0f4b9cd06688f3cc...` |
| `SRC-SCH-012` | Protocol | **PM51xx_PM53xx_PMC Register List_v2011_v2021_R01** | [PM51xx_PM53xx_PMC Register List_v2011_v2021_R01.xls](../sources/Schneider/PM51xx_PM53xx_PMC%20Register%20List_v2011_v2021_R01.xls) | `XLS` | [`MET_Schneider_PM5110_Generic.csv`](./Schneider/PM5110/WebdynSunPM/MET_Schneider_PM5110_Generic.csv)<br>[`MET_Schneider_PM53xx_Generic.csv`](./Schneider/PM53xx/WebdynSunPM/MET_Schneider_PM53xx_Generic.csv) | `4895b7c5a5caa8fa...` |
| `SRC-SCH-013` | Protocol | **PM5560_PM5563_PM5563RD_ModbusRegisterList_v2.3.0** | [PM5560_PM5563_PM5563RD_ModbusRegisterList_v2.3.0.xlsx](../sources/Schneider/PM5560_PM5563_PM5563RD_ModbusRegisterList_v2.3.0.xlsx) | `XLSX` | [`OTH_Schneider_PM5560_PM5563_Generic.csv`](./Schneider/PM5560_PM5563/WebdynSunPM/OTH_Schneider_PM5560_PM5563_Generic.csv) | `086689adea7d5713...` |
| `SRC-SCH-014` | Protocol | **PM8000_Modbus_Map** | [PM8000_Modbus_Map.xlsx](../sources/Schneider/PM8000_Modbus_Map.xlsx) | `XLSX` | [`OTH_Schneider_PM8000_Modbus_Generic.csv`](./Schneider/PM8000_Modbus/WebdynSunPM/OTH_Schneider_PM8000_Modbus_Generic.csv) | `e710e03b3885900a...` |
| `SRC-SCH-015` | Protocol | **Quick_start_Sepam_serie48** | [Quick_start_Sepam_serie48.pdf](../sources/Schneider/Quick_start_Sepam_serie48.pdf) | `PDF` | [`MET_Schneider_SEPAM_S48_Generic.csv`](./Schneider/SEPAM_S48/WebdynSunPM/MET_Schneider_SEPAM_S48_Generic.csv) | `9fe9f1ce87f50d43...` |
| `SRC-SCH-017` | Protocol | **Sepam** | [Sepam.pdf](../sources/Schneider/Sepam.pdf) | `PDF` | [`MET_Schneider_SEPAM_S48_Generic.csv`](./Schneider/SEPAM_S48/WebdynSunPM/MET_Schneider_SEPAM_S48_Generic.csv) | `37d572ce6a1521b4...` |
| `SRC-SCH-016` | Protocol | **Sepam série 48 Manuel d'utilisation 2017 SEPED303006FR** | [Sepam série 48 Manuel d'utilisation 2017 SEPED303006FR.pdf](../sources/Schneider/Sepam%20s%C3%A9rie%2048%20Manuel%20d%27utilisation%202017%20SEPED303006FR.pdf) | `PDF` | [`MET_Schneider_SEPAM_S48_Generic.csv`](./Schneider/SEPAM_S48/WebdynSunPM/MET_Schneider_SEPAM_S48_Generic.csv) | `f1c467e945530922...` |
| `SRC-SCH-018` | Protocol | **TP20170101_Conext-Core-XC-Using-Modbus-App-NoteAP-XC-095** | [TP20170101_Conext-Core-XC-Using-Modbus-App-NoteAP-XC-095.pdf](../sources/Schneider/TP20170101_Conext-Core-XC-Using-Modbus-App-NoteAP-XC-095.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `e1a57359fdd4954f...` |
| `SRC-SCH-019` | Protocol | **ZZ4894_FicheConextRL** | [ZZ4894_FicheConextRL.pdf](../sources/Schneider/ZZ4894_FicheConextRL.pdf) | `PDF` | [`INV_Schneider_CONEXT_CORE_Generic.csv`](./Schneider/CONEXT_CORE/WebdynSunPM/INV_Schneider_CONEXT_CORE_Generic.csv)<br>[`INV_Schneider_Conext_CL_Generic.csv`](./Schneider/Conext_CL/WebdynSunPM/INV_Schneider_Conext_CL_Generic.csv) | `b6128da1340dbdb1...` |
| `SRC-SCH-020` | Protocol | **iem2050_series_user_manual_table** | [iem2050_series_user_manual_table.pdf](../sources/Schneider/iem2050_series_user_manual_table.pdf) | `PDF` | [`MET_Schneider_IEM2050_Generic.csv`](./Schneider/IEM2050/WebdynSunPM/MET_Schneider_IEM2050_Generic.csv) | `3c7f0cb6621c5fdb...` |

---

## Seven
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SEV-001` | Protocol | **3S-IS_Irradiance-Sensor_Modbus-Map_v1** | [3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf](../sources/Seven/3S-IS_Irradiance-Sensor_Modbus-Map_v1.pdf) | `PDF` | [`SEN_Seven_3S-IS_8.0_Generic.csv`](./Seven/3S-IS_8.0/WebdynSunPM/SEN_Seven_3S-IS_8.0_Generic.csv)<br>[`SEN_Seven_3S-IS_8_Generic.csv`](./Seven/3S-IS_8/WebdynSunPM/SEN_Seven_3S-IS_8_Generic.csv)<br>[`SEN_Seven_3S-IS_Generic.csv`](./Seven/3S-IS/WebdynSunPM/SEN_Seven_3S-IS_Generic.csv)<br>[`SEN_Seven_SEVENSENSORSOLUTION_3SIS_Generic.csv`](./Seven/SEVENSENSORSOLUTION_3SIS/WebdynSunPM/SEN_Seven_SEVENSENSORSOLUTION_3SIS_Generic.csv) | `6ed2de5368e2cf3d...` |

---

## Shelly
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SHE-001` | Protocol | **Shelly_Gen2_Modbus_EM_EM1_Official_Docs** | [Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html](../sources/Shelly/Shelly_Gen2_Modbus_EM_EM1_Official_Docs.html) | `HTML` | [`MET_Shelly_Pro_3EM_Generic.csv`](./Shelly/Pro_3EM/WebdynSunPM/MET_Shelly_Pro_3EM_Generic.csv)<br>[`MET_Shelly_Pro_EM_50_Generic.csv`](./Shelly/Pro_EM_50/WebdynSunPM/MET_Shelly_Pro_EM_50_Generic.csv) | `a7beeaf79754cfd3...` |
| `SRC-SHE-002` | Protocol | **Shelly_Gen2_Switch_Official_Docs** | [Shelly_Gen2_Switch_Official_Docs.html](../sources/Shelly/Shelly_Gen2_Switch_Official_Docs.html) | `HTML` | [`OTH_Shelly_Pro_Switch_Generic.csv`](./Shelly/Pro_Switch/WebdynSunPM/OTH_Shelly_Pro_Switch_Generic.csv) | `c7d4c575b0847242...` |

---

## Siel
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SIE-001` | Protocol | **IV346E REV10 D Instruction Manual SOLEIL DSPX** | [IV346E REV10 D Instruction Manual SOLEIL DSPX.pdf](../sources/Siel/IV346E%20REV10%20D%20Instruction%20Manual%20SOLEIL%20DSPX.pdf) | `PDF` | [`INV_Siel_DSP-DSPX_Generic.csv`](./Siel/DSP-DSPX/WebdynSunPM/INV_Siel_DSP-DSPX_Generic.csv)<br>[`INV_Siel_DSPX_Generic.csv`](./Siel/DSPX/WebdynSunPM/INV_Siel_DSPX_Generic.csv) | `18e5c02770225bb5...` |

---

## Siemens
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SIE-002` | Protocol | **GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING** | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.pdf](../sources/Siemens/GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.pdf) | `PDF` | [`INV_Siemens_GAMESA_Proteus_Generic.csv`](./Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv)<br>[`OTH_Siemens_GD458914_R6_Generic.csv`](./Siemens/GD458914_R6/WebdynSunPM/OTH_Siemens_GD458914_R6_Generic.csv) | `ac4eb86300da92f8...` |
| `SRC-SIE-003` | Protocol | **GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING** | [GD458914_R6_PROTEUS PV-INV-EN-ICD MONITORING.xlsx](../sources/Siemens/GD458914_R6_PROTEUS%20PV-INV-EN-ICD%20MONITORING.xlsx) | `XLSX` | [`INV_Siemens_GAMESA_Proteus_Generic.csv`](./Siemens/GAMESA_Proteus/WebdynSunPM/INV_Siemens_GAMESA_Proteus_Generic.csv)<br>[`OTH_Siemens_GD458914_R6_Generic.csv`](./Siemens/GD458914_R6/WebdynSunPM/OTH_Siemens_GD458914_R6_Generic.csv) | `fcbc35fbb2928e4f...` |
| `SRC-SIE-004` | Protocol | **Manual Monichek_EN** | [Manual Monichek_EN.pdf](../sources/Siemens/Manual%20Monichek_EN.pdf) | `PDF` | [`OTH_Siemens_DCMonitor_Monichek_Generic.csv`](./Siemens/DCMonitor_Monichek/WebdynSunPM/OTH_Siemens_DCMonitor_Monichek_Generic.csv) | `44d50356188fede4...` |
| `SRC-SIE-005` | Protocol | **Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03** | [Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf](../sources/Siemens/Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf) | `PDF` | [`MET_Siemens_SENTRON_PAC4200_Generic.csv`](./Siemens/SENTRON_PAC4200/WebdynSunPM/MET_Siemens_SENTRON_PAC4200_Generic.csv) | `32191cd4394b525d...` |

---

## Sigenergy
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SIG-001` | Protocol | **Sigenergy_Modbus_Protocol_EN_V2.9** | [Sigenergy_Modbus_Protocol_EN_V2.9.pdf](../sources/Sigenergy/Sigenergy_Modbus_Protocol_EN_V2.9.pdf) | `PDF` | [`BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv`](./Sigenergy/SigenStor_Plant_ESS/WebdynSunPM/BAT_Sigenergy_SigenStor_Plant_ESS_Generic.csv) | `1e4306bcf46735f8...` |

---

## Sinapsi
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SIN-001` | Protocol | **MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2** | [MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf](../sources/Sinapsi/MOD_05_B_OF_TCP_MODBUS_SERVER_SL_Rev2.pdf) | `PDF` | [`COM_Sinapsi_TCP_Modbus_Server_Generic.csv`](./Sinapsi/TCP_Modbus_Server/WebdynSunPM/COM_Sinapsi_TCP_Modbus_Server_Generic.csv) | `faf0da906e043412...` |

---

## Smappee
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SMA-021` | Protocol | **Smappee Infinity Modbus energy meter registers** | [Smappee Infinity Modbus energy meter registers.xlsx](../sources/Smappee/Smappee%20Infinity%20Modbus%20energy%20meter%20registers.xlsx) | `XLSX` | [`MET_Smappee_Infinity_Generic.csv`](./Smappee/Infinity/WebdynSunPM/MET_Smappee_Infinity_Generic.csv) | `94ef9fea4ac8461c...` |

---

## Socomec
- **Standard Protocol**: JBUS / Modbus RTU / TCP (FC 03)
- **Baudrate & Framing**: 9600, 19200, 38400 bps / TCP 502 | 8 data bits, None/Even parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Hex/Dec addresses) | Word Order: Big-Endian (MSW first)
- **Indexed Documents**: `28` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SOC-001` | Protocol | **542520b_QS_diris_b30** | [542520b_QS_diris_b30.pdf](../sources/Socomec/542520b_QS_diris_b30.pdf) | `PDF` | [`MET_Socomec_B30_Generic.csv`](./Socomec/B30/WebdynSunPM/MET_Socomec_B30_Generic.csv)<br>[`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `452b51456e6f3e64...` |
| `SRC-SOC-002` | Protocol | **542522a_QS_diris_mod_option** | [542522a_QS_diris_mod_option.pdf](../sources/Socomec/542522a_QS_diris_mod_option.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `7878898aa904f0a8...` |
| `SRC-SOC-003` | Protocol | **542869d_nmo_diris_b30_FR** | [542869d_nmo_diris_b30_FR.pdf](../sources/Socomec/542869d_nmo_diris_b30_FR.pdf) | `PDF` | [`MET_Socomec_B30_Generic.csv`](./Socomec/B30/WebdynSunPM/MET_Socomec_B30_Generic.csv)<br>[`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `6d2454c058184a18...` |
| `SRC-SOC-004` | Protocol | **COUNTIS-P44-P46_QUICK-START-GUIDE_2025-12-11-17-18-18_552772_MULTI_PLURI** | [COUNTIS-P44-P46_QUICK-START-GUIDE_2025-12-11-17-18-18_552772_MULTI_PLURI.pdf](../sources/Socomec/COUNTIS-P44-P46_QUICK-START-GUIDE_2025-12-11-17-18-18_552772_MULTI_PLURI.pdf) | `PDF` | [`MET_Socomec_Countis_E2x_Generic.csv`](./Socomec/Countis_E2x/WebdynSunPM/MET_Socomec_Countis_E2x_Generic.csv)<br>[`MET_Socomec_Countis_E5x_Generic.csv`](./Socomec/Countis_E5x/WebdynSunPM/MET_Socomec_Countis_E5x_Generic.csv)<br>[`MET_Socomec_Countis_P44_Generic.csv`](./Socomec/Countis_P44/WebdynSunPM/MET_Socomec_Countis_P44_Generic.csv) | `99eaf86ac9e941ec...` |
| `SRC-SOC-005` | Protocol | **Countis_P44_Modbus_Registers** | [Countis_P44_Modbus_Registers.pdf](../sources/Socomec/Countis_P44_Modbus_Registers.pdf) | `PDF` | [`MET_Socomec_Countis_E2x_Generic.csv`](./Socomec/Countis_E2x/WebdynSunPM/MET_Socomec_Countis_E2x_Generic.csv)<br>[`MET_Socomec_Countis_E5x_Generic.csv`](./Socomec/Countis_E5x/WebdynSunPM/MET_Socomec_Countis_E5x_Generic.csv)<br>[`MET_Socomec_Countis_P44_Generic.csv`](./Socomec/Countis_P44/WebdynSunPM/MET_Socomec_Countis_P44_Generic.csv) | `17ef4c3c291694b6...` |
| `SRC-SOC-006` | Protocol | **DIRIS B-30 - Client** | [DIRIS B-30 - Client.pdf](../sources/Socomec/DIRIS%20B-30%20-%20Client.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `3be7716124dbd78e...` |
| `SRC-SOC-007` | Protocol | **DIRIS Digiware I-35 DC** | [DIRIS Digiware I-35 DC.pdf](../sources/Socomec/DIRIS%20Digiware%20I-35%20DC.pdf) | `PDF` | [`MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv`](./Socomec/DIRIS_Digiware_I35DC/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv)<br>[`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `fdaed02aef615095...` |
| `SRC-SOC-008` | Protocol | **DIRIS Digiware U-20 - Client** | [DIRIS Digiware U-20 - Client.pdf](../sources/Socomec/DIRIS%20Digiware%20U-20%20-%20Client.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `5a2b047472ea7b3d...` |
| `SRC-SOC-009` | Protocol | **DIRIS-A-10---MULTI-FUNCTION-METERS_COMMUNICATION-TABLE_2023-02_CMT_EN (1)** | [DIRIS-A-10---MULTI-FUNCTION-METERS_COMMUNICATION-TABLE_2023-02_CMT_EN (1).html](../sources/Socomec/DIRIS-A-10---MULTI-FUNCTION-METERS_COMMUNICATION-TABLE_2023-02_CMT_EN%20%281%29.html) | `HTML` | [`MET_Socomec_DIRIS_A20_Generic.csv`](./Socomec/DIRIS_A20/WebdynSunPM/MET_Socomec_DIRIS_A20_Generic.csv)<br>[`MET_Socomec_DIRIS_A30_Generic.csv`](./Socomec/DIRIS_A30/WebdynSunPM/MET_Socomec_DIRIS_A30_Generic.csv)<br>[`MET_Socomec_DIRIS_A40_Generic.csv`](./Socomec/DIRIS_A40/WebdynSunPM/MET_Socomec_DIRIS_A40_Generic.csv)<br>[`MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv`](./Socomec/DIRIS_Digiware_I30AC_MID/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv)<br>[`MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv`](./Socomec/DIRIS_Digiware_I35DC/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv)<br>*(+4 more files)* | `ebe5844f4f7a0fdd...` |
| `SRC-SOC-010` | Protocol | **DIRIS-A-40_COMMUNICATION-TABLE_2019-03_CMT_EN** | [DIRIS-A-40_COMMUNICATION-TABLE_2019-03_CMT_EN.html](../sources/Socomec/DIRIS-A-40_COMMUNICATION-TABLE_2019-03_CMT_EN.html) | `HTML` | [`MET_Socomec_DIRIS_A40_Generic.csv`](./Socomec/DIRIS_A40/WebdynSunPM/MET_Socomec_DIRIS_A40_Generic.csv) | `b4611aa8378664d3...` |
| `SRC-SOC-011` | Protocol | **DIRIS-A-40_INSTALLATION-AND-OPERATING-MANUAL_2018-01_545802B_FR** | [DIRIS-A-40_INSTALLATION-AND-OPERATING-MANUAL_2018-01_545802B_FR.pdf](../sources/Socomec/DIRIS-A-40_INSTALLATION-AND-OPERATING-MANUAL_2018-01_545802B_FR.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `014ddc7f185d7d3b...` |
| `SRC-SOC-012` | Protocol | **DIRIS-A20-HTML_COMMUNICATION-TABLE_2018-01_CMT_EN** | [DIRIS-A20-HTML_COMMUNICATION-TABLE_2018-01_CMT_EN.html](../sources/Socomec/DIRIS-A20-HTML_COMMUNICATION-TABLE_2018-01_CMT_EN.html) | `HTML` | [`MET_Socomec_DIRIS_A20_Generic.csv`](./Socomec/DIRIS_A20/WebdynSunPM/MET_Socomec_DIRIS_A20_Generic.csv) | `4d72d35c2e9a95ed...` |
| `SRC-SOC-013` | Protocol | **DIRIS-A30_COMMUNICATION-TABLE_2018-01_CMT_EN** | [DIRIS-A30_COMMUNICATION-TABLE_2018-01_CMT_EN.html](../sources/Socomec/DIRIS-A30_COMMUNICATION-TABLE_2018-01_CMT_EN.html) | `HTML` | [`MET_Socomec_DIRIS_A30_Generic.csv`](./Socomec/DIRIS_A30/WebdynSunPM/MET_Socomec_DIRIS_A30_Generic.csv) | `155f31cb7876b18b...` |
| `SRC-SOC-014` | Protocol | **DIRIS-B-10-1.5.0_COMMUNICATION-TABLE_2022-05_CMT_EN** | [DIRIS-B-10-1.5.0_COMMUNICATION-TABLE_2022-05_CMT_EN.html](../sources/Socomec/DIRIS-B-10-1.5.0_COMMUNICATION-TABLE_2022-05_CMT_EN.html) | `HTML` | [`MET_Socomec_DIRIS_A20_Generic.csv`](./Socomec/DIRIS_A20/WebdynSunPM/MET_Socomec_DIRIS_A20_Generic.csv)<br>[`MET_Socomec_DIRIS_A30_Generic.csv`](./Socomec/DIRIS_A30/WebdynSunPM/MET_Socomec_DIRIS_A30_Generic.csv)<br>[`MET_Socomec_DIRIS_A40_Generic.csv`](./Socomec/DIRIS_A40/WebdynSunPM/MET_Socomec_DIRIS_A40_Generic.csv)<br>[`MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv`](./Socomec/DIRIS_Digiware_I30AC_MID/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv)<br>[`MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv`](./Socomec/DIRIS_Digiware_I35DC/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv)<br>*(+4 more files)* | `e6efc918509d9b40...` |
| `SRC-SOC-015` | Protocol | **DIRIS-B-30-1.10.0_COMMUNICATION-TABLE_2022-05_CMT_EN** | [DIRIS-B-30-1.10.0_COMMUNICATION-TABLE_2022-05_CMT_EN.html](../sources/Socomec/DIRIS-B-30-1.10.0_COMMUNICATION-TABLE_2022-05_CMT_EN.html) | `HTML` | [`MET_Socomec_DIRIS_A20_Generic.csv`](./Socomec/DIRIS_A20/WebdynSunPM/MET_Socomec_DIRIS_A20_Generic.csv)<br>[`MET_Socomec_DIRIS_A30_Generic.csv`](./Socomec/DIRIS_A30/WebdynSunPM/MET_Socomec_DIRIS_A30_Generic.csv)<br>[`MET_Socomec_DIRIS_A40_Generic.csv`](./Socomec/DIRIS_A40/WebdynSunPM/MET_Socomec_DIRIS_A40_Generic.csv)<br>[`MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv`](./Socomec/DIRIS_Digiware_I30AC_MID/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv)<br>[`MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv`](./Socomec/DIRIS_Digiware_I35DC/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I35DC_Generic.csv)<br>*(+4 more files)* | `eb438976da56e35a...` |
| `SRC-SOC-016` | Protocol | **DIRIS-DIGIWARE---SYSTEME-DE-SURVEILLANCE-DE-L_ENERGIE-ELECTRIQUE_BROCHURE_2024-11_DOC0066005FR_FR** | [DIRIS-DIGIWARE---SYSTEME-DE-SURVEILLANCE-DE-L_ENERGIE-ELECTRIQUE_BROCHURE_2024-11_DOC0066005FR_FR.pdf](../sources/Socomec/DIRIS-DIGIWARE---SYSTEME-DE-SURVEILLANCE-DE-L_ENERGIE-ELECTRIQUE_BROCHURE_2024-11_DOC0066005FR_FR.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `e4fa6b368e24a4dd...` |
| `SRC-SOC-017` | Protocol | **DIRIS-DIGIWARE-I-30AC-MID---CURRENT-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-02_CMT-HTML-CLIENT_EN (1)** | [DIRIS-DIGIWARE-I-30AC-MID---CURRENT-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-02_CMT-HTML-CLIENT_EN (1).html](../sources/Socomec/DIRIS-DIGIWARE-I-30AC-MID---CURRENT-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-02_CMT-HTML-CLIENT_EN%20%281%29.html) | `HTML` | [`MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv`](./Socomec/DIRIS_Digiware_I30AC_MID/WebdynSunPM/MET_Socomec_DIRIS_Digiware_I30AC_MID_Generic.csv) | `d34f2262fd1797bf...` |
| `SRC-SOC-018` | Protocol | **DIRIS-DIGIWARE-I30-HTML-CLIENT_COMMUNICATION-TABL** | [DIRIS-DIGIWARE-I30-HTML-CLIENT_COMMUNICATION-TABL.pdf](../sources/Socomec/DIRIS-DIGIWARE-I30-HTML-CLIENT_COMMUNICATION-TABL.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv)<br>[`MET_Socomec_I30_Generic.csv`](./Socomec/I30/WebdynSunPM/MET_Socomec_I30_Generic.csv) | `c6ba55f526f56ae0...` |
| `SRC-SOC-019` | Protocol | **DIRIS-DIGIWARE-I33-HTML-CLIENT_COMMUNICATION-TABL** | [DIRIS-DIGIWARE-I33-HTML-CLIENT_COMMUNICATION-TABL.pdf](../sources/Socomec/DIRIS-DIGIWARE-I33-HTML-CLIENT_COMMUNICATION-TABL.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv)<br>[`MET_Socomec_I33_Generic.csv`](./Socomec/I33/WebdynSunPM/MET_Socomec_I33_Generic.csv) | `fba1a566ee02d21a...` |
| `SRC-SOC-020` | Protocol | **DIRIS-DIGIWARE-M-&-D_COMMUNICATION-TABLE_2025-01_CMT-SNMP-OID-LIST_EN** | [DIRIS-DIGIWARE-M-&-D_COMMUNICATION-TABLE_2025-01_CMT-SNMP-OID-LIST_EN.xlsx](../sources/Socomec/DIRIS-DIGIWARE-M-%26-D_COMMUNICATION-TABLE_2025-01_CMT-SNMP-OID-LIST_EN.xlsx) | `XLSX` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `063210b6a7735bf4...` |
| `SRC-SOC-021` | Protocol | **DIRIS-DIGIWARE-M-50_M-70---PASSERELLE-DE-COMMUNICATION-MULTIFONCTION_INSTALLATION-AND-OPERATING-MANUAL_2025-03_548751E_FR_26** | [DIRIS-DIGIWARE-M-50_M-70---PASSERELLE-DE-COMMUNICATION-MULTIFONCTION_INSTALLATION-AND-OPERATING-MANUAL_2025-03_548751E_FR_26.pdf](../sources/Socomec/DIRIS-DIGIWARE-M-50_M-70---PASSERELLE-DE-COMMUNICATION-MULTIFONCTION_INSTALLATION-AND-OPERATING-MANUAL_2025-03_548751E_FR_26.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `f85afbb7b6cfe6a8...` |
| `SRC-SOC-022` | Protocol | **DIRIS-DIGIWARE-M-X0_FCC-SDOC_DECLARATION-OF-CONFORMITY_2023-04_COD-23-124434_EN-US_0** | [DIRIS-DIGIWARE-M-X0_FCC-SDOC_DECLARATION-OF-CONFORMITY_2023-04_COD-23-124434_EN-US_0.pdf](../sources/Socomec/DIRIS-DIGIWARE-M-X0_FCC-SDOC_DECLARATION-OF-CONFORMITY_2023-04_COD-23-124434_EN-US_0.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `85b7545802803c8e...` |
| `SRC-SOC-023` | Protocol | **DIRIS-DIGIWARE-U-31DC---VOLTAGE-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-01_CMT_EN_0 (2)** | [DIRIS-DIGIWARE-U-31DC---VOLTAGE-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-01_CMT_EN_0 (2).html](../sources/Socomec/DIRIS-DIGIWARE-U-31DC---VOLTAGE-MEASUREMENT-MODULE_COMMUNICATION-TABLE_2025-01_CMT_EN_0%20%282%29.html) | `HTML` | [`MET_Socomec_DIRIS_Digiware_U31DC_Generic.csv`](./Socomec/DIRIS_Digiware_U31DC/WebdynSunPM/MET_Socomec_DIRIS_Digiware_U31DC_Generic.csv) | `6916a1eb1818136b...` |
| `SRC-SOC-024` | Protocol | **DIRIS-M_INSTALLATION-AND-OPERATING-MANUAL_2017-08_870355E_FR-FR** | [DIRIS-M_INSTALLATION-AND-OPERATING-MANUAL_2017-08_870355E_FR-FR.pdf](../sources/Socomec/DIRIS-M_INSTALLATION-AND-OPERATING-MANUAL_2017-08_870355E_FR-FR.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `347d28c41ce14df8...` |
| `SRC-SOC-025` | Protocol | **FSP 11 59912 - Countis E35E36E45E46 Mbus Tables Indice D** | [FSP 11 59912 - Countis E35E36E45E46 Mbus Tables Indice D.xlsx](../sources/Socomec/FSP%2011%2059912%20-%20Countis%20E35E36E45E46%20Mbus%20Tables%20Indice%20D.xlsx) | `XLSX` | [`MET_Socomec_Countis_E2x_Generic.csv`](./Socomec/Countis_E2x/WebdynSunPM/MET_Socomec_Countis_E2x_Generic.csv)<br>[`MET_Socomec_Countis_E5x_Generic.csv`](./Socomec/Countis_E5x/WebdynSunPM/MET_Socomec_Countis_E5x_Generic.csv)<br>[`MET_Socomec_Countis_P44_Generic.csv`](./Socomec/Countis_P44/WebdynSunPM/MET_Socomec_Countis_P44_Generic.csv) | `1fa1d370148af6e1...` |
| `SRC-SOC-026` | Protocol | **MODBUS tables of Countis_E23** | [MODBUS tables of Countis_E23.pdf](../sources/Socomec/MODBUS%20tables%20of%20Countis_E23.pdf) | `PDF` | [`MET_Socomec_Countis_E2x_Generic.csv`](./Socomec/Countis_E2x/WebdynSunPM/MET_Socomec_Countis_E2x_Generic.csv)<br>[`MET_Socomec_Countis_E5x_Generic.csv`](./Socomec/Countis_E5x/WebdynSunPM/MET_Socomec_Countis_E5x_Generic.csv)<br>[`MET_Socomec_Countis_P44_Generic.csv`](./Socomec/Countis_P44/WebdynSunPM/MET_Socomec_Countis_P44_Generic.csv) | `1de919561f1aa71c...` |
| `SRC-SOC-027` | Protocol | **Note Technique_DIRIS Digiware Communication** | [Note Technique_DIRIS Digiware Communication.pdf](../sources/Socomec/Note%20Technique_DIRIS%20Digiware%20Communication.pdf) | `PDF` | [`MET_Socomec_Diris_A_Generic.csv`](./Socomec/Diris_A/WebdynSunPM/MET_Socomec_Diris_A_Generic.csv)<br>[`MET_Socomec_Diris_B_Generic.csv`](./Socomec/Diris_B/WebdynSunPM/MET_Socomec_Diris_B_Generic.csv)<br>[`MET_Socomec_Diris_Digiware_Generic.csv`](./Socomec/Diris_Digiware/WebdynSunPM/MET_Socomec_Diris_Digiware_Generic.csv) | `17829197d4093654...` |
| `SRC-SOC-028` | Protocol | **modbus countis e43** | [modbus countis e43.pdf](../sources/Socomec/modbus%20countis%20e43.pdf) | `PDF` | [`MET_Socomec_Countis_E2x_Generic.csv`](./Socomec/Countis_E2x/WebdynSunPM/MET_Socomec_Countis_E2x_Generic.csv)<br>[`MET_Socomec_Countis_E5x_Generic.csv`](./Socomec/Countis_E5x/WebdynSunPM/MET_Socomec_Countis_E5x_Generic.csv)<br>[`MET_Socomec_Countis_P44_Generic.csv`](./Socomec/Countis_P44/WebdynSunPM/MET_Socomec_Countis_P44_Generic.csv) | `aaa1d9508cf9efd2...` |

---

## SofarSolar
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `9` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SOF-001` | Protocol | **SOFAR 1-40KTL G1 Modbus Protocol 2020-07-27** | [SOFAR 1-40KTL G1 Modbus Protocol 2020-07-27.pdf](../sources/SofarSolar/SOFAR%201-40KTL%20G1%20Modbus%20Protocol%202020-07-27.pdf) | `PDF` | [`INV_SofarSolar_1-40KTL_Generic.csv`](./SofarSolar/1-40KTL/WebdynSunPM/INV_SofarSolar_1-40KTL_Generic.csv)<br>[`INV_SofarSolar_50-70KTL_Generic.csv`](./SofarSolar/50-70KTL/WebdynSunPM/INV_SofarSolar_50-70KTL_Generic.csv)<br>[`INV_SofarSolar_GENERIC_Generic.csv`](./SofarSolar/GENERIC/WebdynSunPM/INV_SofarSolar_GENERIC_Generic.csv)<br>[`INV_SofarSolar_HYDG3_Generic.csv`](./SofarSolar/HYDG3/WebdynSunPM/INV_SofarSolar_HYDG3_Generic.csv)<br>[`INV_SofarSolar_HYD_G3_Generic.csv`](./SofarSolar/HYD_G3/WebdynSunPM/INV_SofarSolar_HYD_G3_Generic.csv)<br>*(+4 more files)* | `180f31c79ab82fcd...` |
| `SRC-SOF-002` | Protocol | **SOFAR 50-70KTL Modbus Protocol 2020-07-27** | [SOFAR 50-70KTL Modbus Protocol 2020-07-27.pdf](../sources/SofarSolar/SOFAR%2050-70KTL%20Modbus%20Protocol%202020-07-27.pdf) | `PDF` | [`INV_SofarSolar_50-70KTL_Generic.csv`](./SofarSolar/50-70KTL/WebdynSunPM/INV_SofarSolar_50-70KTL_Generic.csv) | `47107b22649a3cef...` |
| `SRC-SOF-003` | Protocol | **SOFAR HYD-3PH and SOFAR -G3 Modbus Protocol 2021-10-14_Client** | [SOFAR HYD-3PH and SOFAR -G3 Modbus Protocol 2021-10-14_Client.xlsx](../sources/SofarSolar/SOFAR%20HYD-3PH%20and%20SOFAR%20-G3%20Modbus%20Protocol%202021-10-14_Client.xlsx) | `XLSX` | [`INV_SofarSolar_1-40KTL_Generic.csv`](./SofarSolar/1-40KTL/WebdynSunPM/INV_SofarSolar_1-40KTL_Generic.csv)<br>[`INV_SofarSolar_50-70KTL_Generic.csv`](./SofarSolar/50-70KTL/WebdynSunPM/INV_SofarSolar_50-70KTL_Generic.csv)<br>[`INV_SofarSolar_GENERIC_Generic.csv`](./SofarSolar/GENERIC/WebdynSunPM/INV_SofarSolar_GENERIC_Generic.csv)<br>[`INV_SofarSolar_HYDG3_Generic.csv`](./SofarSolar/HYDG3/WebdynSunPM/INV_SofarSolar_HYDG3_Generic.csv)<br>[`INV_SofarSolar_HYD_G3_Generic.csv`](./SofarSolar/HYD_G3/WebdynSunPM/INV_SofarSolar_HYD_G3_Generic.csv)<br>*(+4 more files)* | `8aff5b8661f24412...` |
| `SRC-SOF-004` | Protocol | **SOFAR Modbus Protocol HYD 3...6K-ES and ME3000-SP** | [SOFAR Modbus Protocol HYD 3...6K-ES and ME3000-SP.pdf](../sources/SofarSolar/SOFAR%20Modbus%20Protocol%20HYD%203...6K-ES%20and%20ME3000-SP.pdf) | `PDF` | [`INV_SofarSolar_1-40KTL_Generic.csv`](./SofarSolar/1-40KTL/WebdynSunPM/INV_SofarSolar_1-40KTL_Generic.csv)<br>[`INV_SofarSolar_50-70KTL_Generic.csv`](./SofarSolar/50-70KTL/WebdynSunPM/INV_SofarSolar_50-70KTL_Generic.csv)<br>[`INV_SofarSolar_GENERIC_Generic.csv`](./SofarSolar/GENERIC/WebdynSunPM/INV_SofarSolar_GENERIC_Generic.csv)<br>[`INV_SofarSolar_HYDG3_Generic.csv`](./SofarSolar/HYDG3/WebdynSunPM/INV_SofarSolar_HYDG3_Generic.csv)<br>[`INV_SofarSolar_HYD_G3_Generic.csv`](./SofarSolar/HYD_G3/WebdynSunPM/INV_SofarSolar_HYD_G3_Generic.csv)<br>*(+4 more files)* | `2dc56957c66a9c26...` |
| `SRC-SOF-005` | Protocol | **SOFAR Modbus Protocol HYD 3...6K-ES and ME3000-SP_V1_07_EN** | [SOFAR Modbus Protocol HYD 3...6K-ES and ME3000-SP_V1_07_EN.pdf](../sources/SofarSolar/SOFAR%20Modbus%20Protocol%20HYD%203...6K-ES%20and%20ME3000-SP_V1_07_EN.pdf) | `PDF` | [`INV_SofarSolar_1-40KTL_Generic.csv`](./SofarSolar/1-40KTL/WebdynSunPM/INV_SofarSolar_1-40KTL_Generic.csv)<br>[`INV_SofarSolar_50-70KTL_Generic.csv`](./SofarSolar/50-70KTL/WebdynSunPM/INV_SofarSolar_50-70KTL_Generic.csv)<br>[`INV_SofarSolar_GENERIC_Generic.csv`](./SofarSolar/GENERIC/WebdynSunPM/INV_SofarSolar_GENERIC_Generic.csv)<br>[`INV_SofarSolar_HYDG3_Generic.csv`](./SofarSolar/HYDG3/WebdynSunPM/INV_SofarSolar_HYDG3_Generic.csv)<br>[`INV_SofarSolar_HYD_G3_Generic.csv`](./SofarSolar/HYD_G3/WebdynSunPM/INV_SofarSolar_HYD_G3_Generic.csv)<br>*(+4 more files)* | `ac93dfa07086ed27...` |
| `SRC-SOF-006` | Protocol | **SOFAR Modbus Protocol HYD 5...20K-3PH and HYD3-6K-EP** | [SOFAR Modbus Protocol HYD 5...20K-3PH and HYD3-6K-EP.pdf](../sources/SofarSolar/SOFAR%20Modbus%20Protocol%20HYD%205...20K-3PH%20and%20HYD3-6K-EP.pdf) | `PDF` | [`INV_Zucchetti_Azzuro-3PH_Generic.csv`](./Zucchetti/Azzuro-3PH/WebdynSunPM/INV_Zucchetti_Azzuro-3PH_Generic.csv)<br>[`INV_Zucchetti_Centro_Sistemi_Generic.csv`](./Zucchetti/Centro_Sistemi/WebdynSunPM/INV_Zucchetti_Centro_Sistemi_Generic.csv) | `cfcf6ee084ecdb6e...` |
| `SRC-SOF-007` | Protocol | **SOFAR Modbus Protocol HYD 5...20K-3PH and HYD3-6K-EP** | [SOFAR Modbus Protocol HYD 5...20K-3PH and HYD3-6K-EP.xlsx](../sources/SofarSolar/SOFAR%20Modbus%20Protocol%20HYD%205...20K-3PH%20and%20HYD3-6K-EP.xlsx) | `XLSX` | [`INV_SofarSolar_1-40KTL_Generic.csv`](./SofarSolar/1-40KTL/WebdynSunPM/INV_SofarSolar_1-40KTL_Generic.csv)<br>[`INV_SofarSolar_50-70KTL_Generic.csv`](./SofarSolar/50-70KTL/WebdynSunPM/INV_SofarSolar_50-70KTL_Generic.csv)<br>[`INV_SofarSolar_GENERIC_Generic.csv`](./SofarSolar/GENERIC/WebdynSunPM/INV_SofarSolar_GENERIC_Generic.csv)<br>[`INV_SofarSolar_HYDG3_Generic.csv`](./SofarSolar/HYDG3/WebdynSunPM/INV_SofarSolar_HYDG3_Generic.csv)<br>[`INV_SofarSolar_HYD_G3_Generic.csv`](./SofarSolar/HYD_G3/WebdynSunPM/INV_SofarSolar_HYD_G3_Generic.csv)<br>*(+4 more files)* | `7393c292b3e6ceff...` |
| `SRC-SOF-008` | Protocol | **SOFAR-G3 External Modbus Protocol-EN-V1.10 (20220622)** | [SOFAR-G3 External Modbus Protocol-EN-V1.10 (20220622).xlsx](../sources/SofarSolar/SOFAR-G3%20External%20Modbus%20Protocol-EN-V1.10%20%2820220622%29.xlsx) | `XLSX` | [`INV_SofarSolar_SOFAR-G3.External.Modbus.Protocol-Engilsh-_Generic.csv`](./SofarSolar/SOFAR-G3.External.Modbus.Protocol-Engilsh-/WebdynSunPM/INV_SofarSolar_SOFAR-G3.External.Modbus.Protocol-Engilsh-_Generic.csv) | `1c01b8debda26d70...` |
| `SRC-SOF-009` | Protocol | **SOFAR-G3.External.Modbus.Protocol-Engilsh-V211103** | [SOFAR-G3.External.Modbus.Protocol-Engilsh-V211103.xlsx](../sources/SofarSolar/SOFAR-G3.External.Modbus.Protocol-Engilsh-V211103.xlsx) | `XLSX` | [`INV_SofarSolar_SOFAR-G3.External.Modbus.Protocol-Engilsh-_Generic.csv`](./SofarSolar/SOFAR-G3.External.Modbus.Protocol-Engilsh-/WebdynSunPM/INV_SofarSolar_SOFAR-G3.External.Modbus.Protocol-Engilsh-_Generic.csv) | `618fb0b71e04c0ea...` |

---

## SolaX
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SOL-001` | Protocol | **614.00663.02-X3-FORTH-User-Manual** | [614.00663.02-X3-FORTH-User-Manual.pdf](../sources/SolaX/614.00663.02-X3-FORTH-User-Manual.pdf) | `PDF` | [`INV_SolaX_FORTH-MEGA_Generic.csv`](./SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) | `84e10c019c72f95f...` |
| `SRC-SOL-002` | Protocol | **SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36** | [SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf](../sources/SolaX/SolaX_Hybrid_X1X3_G4_ModbusTCPRTU_V3.36.pdf) | `PDF` | [`INV_SolaX_X1-X3_Generic.csv`](./SolaX/X1-X3/WebdynSunPM/INV_SolaX_X1-X3_Generic.csv)<br>[`INV_SolaX_X1_Hybrid_G4_Generic.csv`](./SolaX/X1_Hybrid_G4/WebdynSunPM/INV_SolaX_X1_Hybrid_G4_Generic.csv)<br>[`INV_SolaX_X3_Hybrid_G4_Generic.csv`](./SolaX/X3_Hybrid_G4/WebdynSunPM/INV_SolaX_X3_Hybrid_G4_Generic.csv) | `f5f778d3e1c05569...` |
| `SRC-SOL-003` | Protocol | **Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9** | [Solax MIC-G2 & PRO-G2 three phase inverter Modbus-RTU comms protocol V2.9.pdf](../sources/SolaX/Solax%20MIC-G2%20%26%20PRO-G2%20three%20phase%20inverter%20Modbus-RTU%20comms%20protocol%20V2.9.pdf) | `PDF` | [`INV_SolaX_EMS1000-PRO_Generic.csv`](./SolaX/EMS1000-PRO/WebdynSunPM/INV_SolaX_EMS1000-PRO_Generic.csv)<br>[`INV_SolaX_MICG2-PROG2_Generic.csv`](./SolaX/MICG2-PROG2/WebdynSunPM/INV_SolaX_MICG2-PROG2_Generic.csv) | `f5e832fd3c1a31b1...` |
| `SRC-SOL-004` | Protocol | **Solax X3-FORTH X3-MEGA Modbus-RTU comms protocol（2022.12.15）** | [Solax X3-FORTH X3-MEGA Modbus-RTU comms protocol（2022.12.15）.pdf](../sources/SolaX/Solax%20X3-FORTH%20X3-MEGA%20Modbus-RTU%20comms%20protocol%EF%BC%882022.12.15%EF%BC%89.pdf) | `PDF` | [`INV_SolaX_FORTH-MEGA_Generic.csv`](./SolaX/FORTH-MEGA/WebdynSunPM/INV_SolaX_FORTH-MEGA_Generic.csv) | `a8e91d435a968490...` |

---

## SolarEdge
- **Standard Protocol**: SunSpec Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 115200 bps / TCP 502 / 1502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (SunSpec base 40000..) | Word Order: Big-Endian / SunSpec standard
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SOL-005` | Protocol | **Power Control Open Protocol for SolarEdge Inverters** | [Power Control Open Protocol for SolarEdge Inverters.pdf](../sources/SolarEdge/Power%20Control%20Open%20Protocol%20for%20SolarEdge%20Inverters.pdf) | `PDF` | [`INV_SolarEdge_ActivePowerControl_Generic.csv`](./SolarEdge/ActivePowerControl/WebdynSunPM/INV_SolarEdge_ActivePowerControl_Generic.csv)<br>[`INV_SolarEdge_EnhancedPowerControlBlock_Generic.csv`](./SolarEdge/EnhancedPowerControlBlock/WebdynSunPM/INV_SolarEdge_EnhancedPowerControlBlock_Generic.csv)<br>[`INV_SolarEdge_EnhancedPowerControl_Generic.csv`](./SolarEdge/EnhancedPowerControl/WebdynSunPM/INV_SolarEdge_EnhancedPowerControl_Generic.csv) | `ef2bbde6b899f2e2...` |
| `SRC-SOL-006` | Protocol | **SolarEdge WND Modbus Meter_DS** | [SolarEdge WND Modbus Meter_DS.pdf](../sources/SolarEdge/SolarEdge%20WND%20Modbus%20Meter_DS.pdf) | `PDF` | [`MET_SolarEdge_SE-MTR-3Y-400V-A_Generic.csv`](./SolarEdge/SE-MTR-3Y-400V-A/WebdynSunPM/MET_SolarEdge_SE-MTR-3Y-400V-A_Generic.csv) | `40dadd87248449d7...` |
| `SRC-SOL-007` | Protocol | **SolarEdge_Sunspec-Implementation-Technical-Note** | [SolarEdge_Sunspec-Implementation-Technical-Note.pdf](../sources/SolarEdge/SolarEdge_Sunspec-Implementation-Technical-Note.pdf) | `PDF` | [`INV_SolarEdge_SE33.3K_SunSpec_Generic.csv`](./SolarEdge/SE33.3K_SunSpec/WebdynSunPM/INV_SolarEdge_SE33.3K_SunSpec_Generic.csv)<br>[`INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv`](./SolarEdge/STEPGUIDEL_SunSpec/WebdynSunPM/INV_SolarEdge_STEPGUIDEL_SunSpec_Generic.csv) | `98b79c7b4025c512...` |

---

## SolarLog
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SOL-008` | Protocol | **SolarLog_Datasheet_Modbus_TCP_Free_EN** | [SolarLog_Datasheet_Modbus_TCP_Free_EN.pdf](../sources/SolarLog/SolarLog_Datasheet_Modbus_TCP_Free_EN.pdf) | `PDF` | [`MET_SolarLog_SOLARLOG_Generic.csv`](./SolarLog/SOLARLOG/WebdynSunPM/MET_SolarLog_SOLARLOG_Generic.csv) | `e34951162ecfd6cb...` |

---

## Solis
- **Standard Protocol**: Modbus RTU (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600 bps | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based (Registers 3000.. / 33000..) | Word Order: Big-Endian
- **Indexed Documents**: `5` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SOL-009` | Protocol | **RS485_MODBUS Solis PV Grid-Connected Inverter** | [RS485_MODBUS Solis PV Grid-Connected Inverter.pdf](../sources/Solis/RS485_MODBUS%C2%A0Solis%20PV%C2%A0Grid-Connected%C2%A0Inverter.pdf) | `PDF` | [`INV_Solis_GENERIC_GridTied_Generic.csv`](./Solis/GENERIC_GridTied/WebdynSunPM/INV_Solis_GENERIC_GridTied_Generic.csv)<br>[`INV_Solis_Inverter_Standard_Generic.csv`](./Solis/Inverter_Standard/WebdynSunPM/INV_Solis_Inverter_Standard_Generic.csv) | `e33c82d8a368edde...` |
| `SRC-SOL-010` | Protocol | **RS485_Solis_HybridInverters** | [RS485_Solis_HybridInverters.pdf](../sources/Solis/RS485_Solis_HybridInverters.pdf) | `PDF` | [`INV_Solis_RHI_S6_Hybrid_Generic.csv`](./Solis/RHI_S6_Hybrid/WebdynSunPM/INV_Solis_RHI_S6_Hybrid_Generic.csv) | `1a19b92441fa3047...` |
| `SRC-SOL-011` | Protocol | **[Solis Grid-tied Inverters Latest Full 10.24]RS485_MODBUS Communication Protocol** | [[Solis Grid-tied Inverters Latest Full 10.24]RS485_MODBUS Communication Protocol.pdf](../sources/Solis/%5BSolis%20Grid-tied%20Inverters%20Latest%20Full%2010.24%5DRS485_MODBUS%20Communication%20Protocol.pdf) | `PDF` | [`INV_Autarco_Solis_table2023_Generic.csv`](./Autarco/Solis_table2023/WebdynSunPM/INV_Autarco_Solis_table2023_Generic.csv)<br>[`OTH_Autarco_Modbus_Table_Generic.csv`](./Autarco/Modbus_Table/WebdynSunPM/OTH_Autarco_Modbus_Table_Generic.csv) | `e7708cb3fa0b1817...` |
| `SRC-SOL-012` | Protocol | **[Without Control Grid-Tied EN 2021.5.26]RS485_MODBUS** | [[Without Control Grid-Tied EN 2021.5.26]RS485_MODBUS.pdf](../sources/Solis/%5BWithout%20Control%20Grid-Tied%20EN%202021.5.26%5DRS485_MODBUS.pdf) | `PDF` | [`INV_Solis_GENERIC_GridTied_Generic.csv`](./Solis/GENERIC_GridTied/WebdynSunPM/INV_Solis_GENERIC_GridTied_Generic.csv)<br>[`INV_Solis_Solis_25_66K_Controls.csv`](./Solis/Solis_25_66K_Controls/WebdynSunPM/INV_Solis_Solis_25_66K_Controls.csv) | `1f113c963a065145...` |
| `SRC-SOL-013` | Protocol | **sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15** | [sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx](../sources/Solis/sunspec-pics-solis-25-66k-us-001-for-white-labeling_1_2_updated_7-15.xlsx) | `XLSX` | [`INV_Solis_Solis_25_66K_Controls.csv`](./Solis/Solis_25_66K_Controls/WebdynSunPM/INV_Solis_Solis_25_66K_Controls.csv)<br>[`INV_Solis_Solis_25_66K_SunSpec.csv`](./Solis/Solis_25_66K_SunSpec/WebdynSunPM/INV_Solis_Solis_25_66K_SunSpec.csv) | `d58a97fcd0d0dfe2...` |

---

## Solplanet
- **Standard Protocol**: Modbus TCP / RTU (FC 03, 04)
- **Baudrate & Framing**: TCP Port 502 / RS485 9600 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 0-based | Word Order: Big-Endian
- **Indexed Documents**: `11` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SOL-014` | Protocol | **AISWEIModbusProtocol - V2.1.11(external)(1)** | [AISWEIModbusProtocol - V2.1.11(external)(1).xlsx](../sources/Solplanet/AISWEIModbusProtocol%20-%20V2.1.11%28external%29%281%29.xlsx) | `XLSX` | [`OTH_Solplanet_AISWEIModbusProtocol_-_Generic.csv`](./Solplanet/AISWEIModbusProtocol_-/WebdynSunPM/OTH_Solplanet_AISWEIModbusProtocol_-_Generic.csv) | `da71d6332fdddf8f...` |
| `SRC-SOL-015` | Protocol | **Ailogger modbus TCP user manual V1.2 202404** | [Ailogger modbus TCP user manual V1.2 202404.pdf](../sources/Solplanet/Ailogger%20modbus%20TCP%20user%20manual%20V1.2%20202404.pdf) | `PDF` | [`INV_Solplanet_Ai_Logger_Generic.csv`](./Solplanet/Ai_Logger/WebdynSunPM/INV_Solplanet_Ai_Logger_Generic.csv) | `40a9ba06b5198685...` |
| `SRC-SOL-016` | Protocol | **MB001_ASW GEN-Modbus-en_V2.1.12** | [MB001_ASW GEN-Modbus-en_V2.1.12.pdf](../sources/Solplanet/MB001_ASW%20GEN-Modbus-en_V2.1.12.pdf) | `PDF` | [`INV_Solplanet_ASW_Series_Generic.csv`](./Solplanet/ASW_Series/WebdynSunPM/INV_Solplanet_ASW_Series_Generic.csv) | `02e779073a950837...` |
| `SRC-SOL-017` | Protocol | **MB001_ASW GEN-Modbus-en_V2.1.3** | [MB001_ASW GEN-Modbus-en_V2.1.3.pdf](../sources/Solplanet/MB001_ASW%20GEN-Modbus-en_V2.1.3.pdf) | `PDF` | [`INV_Solplanet_ASW_Series_Generic.csv`](./Solplanet/ASW_Series/WebdynSunPM/INV_Solplanet_ASW_Series_Generic.csv) | `8fdda8d34098f248...` |
| `SRC-SOL-018` | Telemetry | **telemetry** | [solplanet_V1_Addr3_PM.csv](../sources/Solplanet/telemetry/solplanet_V1_Addr3_PM.csv) | `CSV` | *Manufacturer reference* | `d9fa6d14d9a71a71...` |
| `SRC-SOL-019` | Telemetry | **telemetry** | [solplanet_V1_Addr4_PM.csv](../sources/Solplanet/telemetry/solplanet_V1_Addr4_PM.csv) | `CSV` | *Manufacturer reference* | `d5c445eba5f864ca...` |
| `SRC-SOL-020` | Telemetry | **telemetry** | [solplanet_V1_Addr5_PM.csv](../sources/Solplanet/telemetry/solplanet_V1_Addr5_PM.csv) | `CSV` | *Manufacturer reference* | `fdc5159a3b611dd8...` |
| `SRC-SOL-021` | Telemetry | **telemetry** | [solplanet_V1_Addr6_PM.csv](../sources/Solplanet/telemetry/solplanet_V1_Addr6_PM.csv) | `CSV` | *Manufacturer reference* | `e6503c4ecc4ee85f...` |
| `SRC-SOL-022` | Telemetry | **telemetry** | [solplanet_V1_Addr7_PM.csv](../sources/Solplanet/telemetry/solplanet_V1_Addr7_PM.csv) | `CSV` | *Manufacturer reference* | `e50404cca28850ac...` |
| `SRC-SOL-023` | Telemetry | **telemetry** | [solplanet_V1_Addr8_PM.csv](../sources/Solplanet/telemetry/solplanet_V1_Addr8_PM.csv) | `CSV` | *Manufacturer reference* | `447690bd7e6b699e...` |
| `SRC-SOL-024` | Telemetry | **telemetry** | [solplanet_V1_Addr9_PM.csv](../sources/Solplanet/telemetry/solplanet_V1_Addr9_PM.csv) | `CSV` | *Manufacturer reference* | `59476eca753a49f0...` |

---

## StiebelEltron
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-STI-001` | Protocol | **StiebelEltron_ISG_Modbus** | [StiebelEltron_ISG_Modbus.pdf](../sources/StiebelEltron/StiebelEltron_ISG_Modbus.pdf) | `PDF` | [`OTH_StiebelEltron_ISG_LWZ_Ventilation_Generic.csv`](./StiebelEltron/ISG_LWZ_Ventilation/WebdynSunPM/OTH_StiebelEltron_ISG_LWZ_Ventilation_Generic.csv)<br>[`OTH_StiebelEltron_ISG_WPM_G_HeatPump_Generic.csv`](./StiebelEltron/ISG_WPM_G_HeatPump/WebdynSunPM/OTH_StiebelEltron_ISG_WPM_G_HeatPump_Generic.csv)<br>[`OTH_StiebelEltron_ISG_WPM_HeatPump_Generic.csv`](./StiebelEltron/ISG_WPM_HeatPump/WebdynSunPM/OTH_StiebelEltron_ISG_WPM_HeatPump_Generic.csv) | `626542e93db20296...` |

---

## SunSpec
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `109` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SUN-001` | Protocol | **SunSpec_Model_102_Inverter_Split-Phase** | [SunSpec_Model_102_Inverter_Split-Phase.json](../sources/SunSpec/SunSpec_Model_102_Inverter_Split-Phase.json) | `JSON` | [`INV_SunSpec_Inverter_SplitPh_102_Generic.csv`](./SunSpec/Inverter_SplitPh_102/WebdynSunPM/INV_SunSpec_Inverter_SplitPh_102_Generic.csv) | `170e06f58b60d88d...` |
| `SRC-SUN-002` | Protocol | **SunSpec_Model_10_Communication_Interface_Header** | [SunSpec_Model_10_Communication_Interface_Header.json](../sources/SunSpec/SunSpec_Model_10_Communication_Interface_Header.json) | `JSON` | *Manufacturer reference* | `92c85afb744dc862...` |
| `SRC-SUN-003` | Protocol | **SunSpec_Model_111_Inverter_Single_Phase_FLOAT** | [SunSpec_Model_111_Inverter_Single_Phase_FLOAT.json](../sources/SunSpec/SunSpec_Model_111_Inverter_Single_Phase_FLOAT.json) | `JSON` | [`INV_SunSpec_Inverter_Float_1Ph_111_Generic.csv`](./SunSpec/Inverter_Float_1Ph_111/WebdynSunPM/INV_SunSpec_Inverter_Float_1Ph_111_Generic.csv) | `d2cecde6034a9036...` |
| `SRC-SUN-004` | Protocol | **SunSpec_Model_112_Inverter_Split_Phase_FLOAT** | [SunSpec_Model_112_Inverter_Split_Phase_FLOAT.json](../sources/SunSpec/SunSpec_Model_112_Inverter_Split_Phase_FLOAT.json) | `JSON` | [`INV_SunSpec_Inverter_Float_SplitPh_112_Generic.csv`](./SunSpec/Inverter_Float_SplitPh_112/WebdynSunPM/INV_SunSpec_Inverter_Float_SplitPh_112_Generic.csv) | `f1dd86e8ab05708f...` |
| `SRC-SUN-005` | Protocol | **SunSpec_Model_113_Inverter_Three_Phase_FLOAT** | [SunSpec_Model_113_Inverter_Three_Phase_FLOAT.json](../sources/SunSpec/SunSpec_Model_113_Inverter_Three_Phase_FLOAT.json) | `JSON` | [`INV_SunSpec_Inverter_Float_3Ph_113_Generic.csv`](./SunSpec/Inverter_Float_3Ph_113/WebdynSunPM/INV_SunSpec_Inverter_Float_3Ph_113_Generic.csv) | `d66b811a52f97b81...` |
| `SRC-SUN-006` | Protocol | **SunSpec_Model_11_Ethernet_Link_Layer** | [SunSpec_Model_11_Ethernet_Link_Layer.json](../sources/SunSpec/SunSpec_Model_11_Ethernet_Link_Layer.json) | `JSON` | *Manufacturer reference* | `a2b99c84e14131a1...` |
| `SRC-SUN-007` | Protocol | **SunSpec_Model_120_Nameplate** | [SunSpec_Model_120_Nameplate.json](../sources/SunSpec/SunSpec_Model_120_Nameplate.json) | `JSON` | [`INV_SunSpec_Inverter_MPPT_160_Generic.csv`](./SunSpec/Inverter_MPPT_160/WebdynSunPM/INV_SunSpec_Inverter_MPPT_160_Generic.csv) | `9fef637dfe8ba397...` |
| `SRC-SUN-008` | Protocol | **SunSpec_Model_121_Basic_Settings** | [SunSpec_Model_121_Basic_Settings.json](../sources/SunSpec/SunSpec_Model_121_Basic_Settings.json) | `JSON` | [`INV_SunSpec_Inverter_Settings_121_Generic.csv`](./SunSpec/Inverter_Settings_121/WebdynSunPM/INV_SunSpec_Inverter_Settings_121_Generic.csv) | `fb85cfcad89093ff...` |
| `SRC-SUN-009` | Protocol | **SunSpec_Model_122_Measurements_Status** | [SunSpec_Model_122_Measurements_Status.json](../sources/SunSpec/SunSpec_Model_122_Measurements_Status.json) | `JSON` | [`INV_SunSpec_Inverter_Status_122_Generic.csv`](./SunSpec/Inverter_Status_122/WebdynSunPM/INV_SunSpec_Inverter_Status_122_Generic.csv) | `f2b45a4a2ceb3de6...` |
| `SRC-SUN-010` | Protocol | **SunSpec_Model_123_Immediate_Controls** | [SunSpec_Model_123_Immediate_Controls.json](../sources/SunSpec/SunSpec_Model_123_Immediate_Controls.json) | `JSON` | [`INV_SunSpec_Inverter_Controls_123_Generic.csv`](./SunSpec/Inverter_Controls_123/WebdynSunPM/INV_SunSpec_Inverter_Controls_123_Generic.csv) | `bceda31f15c18403...` |
| `SRC-SUN-011` | Protocol | **SunSpec_Model_124_Storage** | [SunSpec_Model_124_Storage.json](../sources/SunSpec/SunSpec_Model_124_Storage.json) | `JSON` | [`BAT_SunSpec_Inverter_Storage_124_Generic.csv`](./SunSpec/Inverter_Storage_124/WebdynSunPM/BAT_SunSpec_Inverter_Storage_124_Generic.csv) | `2ff59d8c13569778...` |
| `SRC-SUN-012` | Protocol | **SunSpec_Model_125_Pricing** | [SunSpec_Model_125_Pricing.json](../sources/SunSpec/SunSpec_Model_125_Pricing.json) | `JSON` | *Manufacturer reference* | `5375cd697ce8e784...` |
| `SRC-SUN-013` | Protocol | **SunSpec_Model_126_Static_Volt-VAR** | [SunSpec_Model_126_Static_Volt-VAR.json](../sources/SunSpec/SunSpec_Model_126_Static_Volt-VAR.json) | `JSON` | [`INV_SunSpec_Inverter_VoltVar_126_Generic.csv`](./SunSpec/Inverter_VoltVar_126/WebdynSunPM/INV_SunSpec_Inverter_VoltVar_126_Generic.csv) | `ab0186c770187f7f...` |
| `SRC-SUN-014` | Protocol | **SunSpec_Model_127_Freq_Watt_Param** | [SunSpec_Model_127_Freq_Watt_Param.json](../sources/SunSpec/SunSpec_Model_127_Freq_Watt_Param.json) | `JSON` | *Manufacturer reference* | `93d58d2aaae36329...` |
| `SRC-SUN-015` | Protocol | **SunSpec_Model_128_Dynamic_Reactive_Current** | [SunSpec_Model_128_Dynamic_Reactive_Current.json](../sources/SunSpec/SunSpec_Model_128_Dynamic_Reactive_Current.json) | `JSON` | *Manufacturer reference* | `bfadf7f855dd06b5...` |
| `SRC-SUN-016` | Protocol | **SunSpec_Model_129_LVRTD** | [SunSpec_Model_129_LVRTD.json](../sources/SunSpec/SunSpec_Model_129_LVRTD.json) | `JSON` | *Manufacturer reference* | `5f2ea57749fdc87c...` |
| `SRC-SUN-017` | Protocol | **SunSpec_Model_12_IPv4** | [SunSpec_Model_12_IPv4.json](../sources/SunSpec/SunSpec_Model_12_IPv4.json) | `JSON` | *Manufacturer reference* | `f32b2262f71b0456...` |
| `SRC-SUN-018` | Protocol | **SunSpec_Model_130_HVRTD** | [SunSpec_Model_130_HVRTD.json](../sources/SunSpec/SunSpec_Model_130_HVRTD.json) | `JSON` | *Manufacturer reference* | `8fd1658e9d894b13...` |
| `SRC-SUN-019` | Protocol | **SunSpec_Model_131_Watt-PF** | [SunSpec_Model_131_Watt-PF.json](../sources/SunSpec/SunSpec_Model_131_Watt-PF.json) | `JSON` | [`INV_SunSpec_Inverter_WattPF_131_Generic.csv`](./SunSpec/Inverter_WattPF_131/WebdynSunPM/INV_SunSpec_Inverter_WattPF_131_Generic.csv) | `56f268b52ab0f7f5...` |
| `SRC-SUN-020` | Protocol | **SunSpec_Model_132_Volt-Watt** | [SunSpec_Model_132_Volt-Watt.json](../sources/SunSpec/SunSpec_Model_132_Volt-Watt.json) | `JSON` | [`INV_SunSpec_Inverter_VoltWatt_132_Generic.csv`](./SunSpec/Inverter_VoltWatt_132/WebdynSunPM/INV_SunSpec_Inverter_VoltWatt_132_Generic.csv) | `1bd3613241899160...` |
| `SRC-SUN-021` | Protocol | **SunSpec_Model_133_Basic_Scheduling** | [SunSpec_Model_133_Basic_Scheduling.json](../sources/SunSpec/SunSpec_Model_133_Basic_Scheduling.json) | `JSON` | *Manufacturer reference* | `72f59aa8cfca1894...` |
| `SRC-SUN-022` | Protocol | **SunSpec_Model_134_Freq_Watt_Crv** | [SunSpec_Model_134_Freq_Watt_Crv.json](../sources/SunSpec/SunSpec_Model_134_Freq_Watt_Crv.json) | `JSON` | *Manufacturer reference* | `eda3f329af00c2e5...` |
| `SRC-SUN-023` | Protocol | **SunSpec_Model_135_LFRT** | [SunSpec_Model_135_LFRT.json](../sources/SunSpec/SunSpec_Model_135_LFRT.json) | `JSON` | *Manufacturer reference* | `88db022380d719b0...` |
| `SRC-SUN-024` | Protocol | **SunSpec_Model_136_HFRT** | [SunSpec_Model_136_HFRT.json](../sources/SunSpec/SunSpec_Model_136_HFRT.json) | `JSON` | *Manufacturer reference* | `4c511b4b6d48591f...` |
| `SRC-SUN-025` | Protocol | **SunSpec_Model_137_LVRTC** | [SunSpec_Model_137_LVRTC.json](../sources/SunSpec/SunSpec_Model_137_LVRTC.json) | `JSON` | *Manufacturer reference* | `b84189348b4e7c3b...` |
| `SRC-SUN-026` | Protocol | **SunSpec_Model_138_HVRTC** | [SunSpec_Model_138_HVRTC.json](../sources/SunSpec/SunSpec_Model_138_HVRTC.json) | `JSON` | *Manufacturer reference* | `f3e1d93ed76d015f...` |
| `SRC-SUN-027` | Protocol | **SunSpec_Model_139_LVRTX** | [SunSpec_Model_139_LVRTX.json](../sources/SunSpec/SunSpec_Model_139_LVRTX.json) | `JSON` | *Manufacturer reference* | `6c267871e03b3baf...` |
| `SRC-SUN-028` | Protocol | **SunSpec_Model_13_IPv6** | [SunSpec_Model_13_IPv6.json](../sources/SunSpec/SunSpec_Model_13_IPv6.json) | `JSON` | *Manufacturer reference* | `030089cb561e60ac...` |
| `SRC-SUN-029` | Protocol | **SunSpec_Model_140_HVRTX** | [SunSpec_Model_140_HVRTX.json](../sources/SunSpec/SunSpec_Model_140_HVRTX.json) | `JSON` | *Manufacturer reference* | `8b35e7b02e16478c...` |
| `SRC-SUN-030` | Protocol | **SunSpec_Model_141_LFRTC** | [SunSpec_Model_141_LFRTC.json](../sources/SunSpec/SunSpec_Model_141_LFRTC.json) | `JSON` | *Manufacturer reference* | `e2937a238c9d7199...` |
| `SRC-SUN-031` | Protocol | **SunSpec_Model_142_HFRTC** | [SunSpec_Model_142_HFRTC.json](../sources/SunSpec/SunSpec_Model_142_HFRTC.json) | `JSON` | *Manufacturer reference* | `540cc957138c410e...` |
| `SRC-SUN-032` | Protocol | **SunSpec_Model_143_LFRTX** | [SunSpec_Model_143_LFRTX.json](../sources/SunSpec/SunSpec_Model_143_LFRTX.json) | `JSON` | *Manufacturer reference* | `4e3949fd6685a6cf...` |
| `SRC-SUN-033` | Protocol | **SunSpec_Model_144_HFRTX** | [SunSpec_Model_144_HFRTX.json](../sources/SunSpec/SunSpec_Model_144_HFRTX.json) | `JSON` | *Manufacturer reference* | `1bcfe8efdbec18d0...` |
| `SRC-SUN-034` | Protocol | **SunSpec_Model_145_Extended_Settings** | [SunSpec_Model_145_Extended_Settings.json](../sources/SunSpec/SunSpec_Model_145_Extended_Settings.json) | `JSON` | *Manufacturer reference* | `8c935e84f8b61bb6...` |
| `SRC-SUN-035` | Protocol | **SunSpec_Model_14_Proxy_Server** | [SunSpec_Model_14_Proxy_Server.json](../sources/SunSpec/SunSpec_Model_14_Proxy_Server.json) | `JSON` | *Manufacturer reference* | `4ce0a58daeb4c7b6...` |
| `SRC-SUN-036` | Protocol | **SunSpec_Model_15_Interface_Counters_Model** | [SunSpec_Model_15_Interface_Counters_Model.json](../sources/SunSpec/SunSpec_Model_15_Interface_Counters_Model.json) | `JSON` | *Manufacturer reference* | `e06d8c590cbaa2e5...` |
| `SRC-SUN-037` | Protocol | **SunSpec_Model_160_Multiple_MPPT_Inverter_Extension_Model** | [SunSpec_Model_160_Multiple_MPPT_Inverter_Extension_Model.json](../sources/SunSpec/SunSpec_Model_160_Multiple_MPPT_Inverter_Extension_Model.json) | `JSON` | [`INV_SunSpec_Inverter_MPPT_160_Generic.csv`](./SunSpec/Inverter_MPPT_160/WebdynSunPM/INV_SunSpec_Inverter_MPPT_160_Generic.csv) | `43934f58ae2de0ae...` |
| `SRC-SUN-038` | Protocol | **SunSpec_Model_16_Simple_IP_Network** | [SunSpec_Model_16_Simple_IP_Network.json](../sources/SunSpec/SunSpec_Model_16_Simple_IP_Network.json) | `JSON` | *Manufacturer reference* | `b86c7cff7c0c5b45...` |
| `SRC-SUN-039` | Protocol | **SunSpec_Model_17_Serial_Interface** | [SunSpec_Model_17_Serial_Interface.json](../sources/SunSpec/SunSpec_Model_17_Serial_Interface.json) | `JSON` | *Manufacturer reference* | `ddeebcb649fe30b0...` |
| `SRC-SUN-040` | Protocol | **SunSpec_Model_18_Cellular_Link** | [SunSpec_Model_18_Cellular_Link.json](../sources/SunSpec/SunSpec_Model_18_Cellular_Link.json) | `JSON` | *Manufacturer reference* | `c5621d1a00435f2f...` |
| `SRC-SUN-041` | Protocol | **SunSpec_Model_19_PPP_Link** | [SunSpec_Model_19_PPP_Link.json](../sources/SunSpec/SunSpec_Model_19_PPP_Link.json) | `JSON` | *Manufacturer reference* | `95b0ef6a79b35eaa...` |
| `SRC-SUN-042` | Protocol | **SunSpec_Model_201_Meter_Single_Phase_single_phase_AN_or_AB_meter** | [SunSpec_Model_201_Meter_Single_Phase_single_phase_AN_or_AB_meter.json](../sources/SunSpec/SunSpec_Model_201_Meter_Single_Phase_single_phase_AN_or_AB_meter.json) | `JSON` | [`MET_SunSpec_Meter_1Ph_201_Generic.csv`](./SunSpec/Meter_1Ph_201/WebdynSunPM/MET_SunSpec_Meter_1Ph_201_Generic.csv) | `2a6a16fbfb01a92a...` |
| `SRC-SUN-043` | Protocol | **SunSpec_Model_202_split_single_phase_ABN_meter** | [SunSpec_Model_202_split_single_phase_ABN_meter.json](../sources/SunSpec/SunSpec_Model_202_split_single_phase_ABN_meter.json) | `JSON` | [`MET_SunSpec_Meter_SplitPh_202_Generic.csv`](./SunSpec/Meter_SplitPh_202/WebdynSunPM/MET_SunSpec_Meter_SplitPh_202_Generic.csv) | `81efe33b403e85ee...` |
| `SRC-SUN-044` | Protocol | **SunSpec_Model_203_wye-connect_three_phase_abcn_meter** | [SunSpec_Model_203_wye-connect_three_phase_abcn_meter.json](../sources/SunSpec/SunSpec_Model_203_wye-connect_three_phase_abcn_meter.json) | `JSON` | [`MET_SunSpec_Meter_3Ph_Wye_203_Generic.csv`](./SunSpec/Meter_3Ph_Wye_203/WebdynSunPM/MET_SunSpec_Meter_3Ph_Wye_203_Generic.csv) | `0038b9bf820a91e3...` |
| `SRC-SUN-045` | Protocol | **SunSpec_Model_204_delta-connect_three_phase_abc_meter** | [SunSpec_Model_204_delta-connect_three_phase_abc_meter.json](../sources/SunSpec/SunSpec_Model_204_delta-connect_three_phase_abc_meter.json) | `JSON` | [`MET_SunSpec_Meter_3Ph_Delta_204_Generic.csv`](./SunSpec/Meter_3Ph_Delta_204/WebdynSunPM/MET_SunSpec_Meter_3Ph_Delta_204_Generic.csv) | `d6085dc50b01b150...` |
| `SRC-SUN-046` | Protocol | **SunSpec_Model_211_single_phase_AN_or_AB_meter** | [SunSpec_Model_211_single_phase_AN_or_AB_meter.json](../sources/SunSpec/SunSpec_Model_211_single_phase_AN_or_AB_meter.json) | `JSON` | [`MET_SunSpec_Meter_Float_1Ph_211_Generic.csv`](./SunSpec/Meter_Float_1Ph_211/WebdynSunPM/MET_SunSpec_Meter_Float_1Ph_211_Generic.csv) | `cbdcfc2edb890f40...` |
| `SRC-SUN-047` | Protocol | **SunSpec_Model_212_split_single_phase_ABN_meter** | [SunSpec_Model_212_split_single_phase_ABN_meter.json](../sources/SunSpec/SunSpec_Model_212_split_single_phase_ABN_meter.json) | `JSON` | [`MET_SunSpec_Meter_Float_SplitPh_212_Generic.csv`](./SunSpec/Meter_Float_SplitPh_212/WebdynSunPM/MET_SunSpec_Meter_Float_SplitPh_212_Generic.csv) | `c6eed3a2e0993baa...` |
| `SRC-SUN-048` | Protocol | **SunSpec_Model_213_wye-connect_three_phase_abcn_meter** | [SunSpec_Model_213_wye-connect_three_phase_abcn_meter.json](../sources/SunSpec/SunSpec_Model_213_wye-connect_three_phase_abcn_meter.json) | `JSON` | [`MET_SunSpec_Meter_Float_3Ph_Wye_213_Generic.csv`](./SunSpec/Meter_Float_3Ph_Wye_213/WebdynSunPM/MET_SunSpec_Meter_Float_3Ph_Wye_213_Generic.csv) | `7492f37c4ed60986...` |
| `SRC-SUN-049` | Protocol | **SunSpec_Model_214_delta-connect_three_phase_abc_meter** | [SunSpec_Model_214_delta-connect_three_phase_abc_meter.json](../sources/SunSpec/SunSpec_Model_214_delta-connect_three_phase_abc_meter.json) | `JSON` | [`MET_SunSpec_Meter_Float_3Ph_Delta_214_Generic.csv`](./SunSpec/Meter_Float_3Ph_Delta_214/WebdynSunPM/MET_SunSpec_Meter_Float_3Ph_Delta_214_Generic.csv) | `47016e3f04dacffd...` |
| `SRC-SUN-050` | Protocol | **SunSpec_Model_220_Secure_AC_Meter_Selected_Readings** | [SunSpec_Model_220_Secure_AC_Meter_Selected_Readings.json](../sources/SunSpec/SunSpec_Model_220_Secure_AC_Meter_Selected_Readings.json) | `JSON` | [`MET_SunSpec_Meter_Secure_AC_220_Generic.csv`](./SunSpec/Meter_Secure_AC_220/WebdynSunPM/MET_SunSpec_Meter_Secure_AC_220_Generic.csv) | `519d8a137f907467...` |
| `SRC-SUN-051` | Protocol | **SunSpec_Model_2_Basic_Aggregator** | [SunSpec_Model_2_Basic_Aggregator.json](../sources/SunSpec/SunSpec_Model_2_Basic_Aggregator.json) | `JSON` | *Manufacturer reference* | `e9276569b11b081d...` |
| `SRC-SUN-052` | Protocol | **SunSpec_Model_302_Irradiance_Model** | [SunSpec_Model_302_Irradiance_Model.json](../sources/SunSpec/SunSpec_Model_302_Irradiance_Model.json) | `JSON` | [`SEN_SunSpec_Irradiance_302_Generic.csv`](./SunSpec/Irradiance_302/WebdynSunPM/SEN_SunSpec_Irradiance_302_Generic.csv) | `b06c2eaadd6562e2...` |
| `SRC-SUN-053` | Protocol | **SunSpec_Model_303_Back_of_Module_Temperature_Model** | [SunSpec_Model_303_Back_of_Module_Temperature_Model.json](../sources/SunSpec/SunSpec_Model_303_Back_of_Module_Temperature_Model.json) | `JSON` | [`SEN_SunSpec_ModuleTemp_303_Generic.csv`](./SunSpec/ModuleTemp_303/WebdynSunPM/SEN_SunSpec_ModuleTemp_303_Generic.csv) | `d2ec5427bf42c51c...` |
| `SRC-SUN-054` | Protocol | **SunSpec_Model_304_Inclinometer_Model** | [SunSpec_Model_304_Inclinometer_Model.json](../sources/SunSpec/SunSpec_Model_304_Inclinometer_Model.json) | `JSON` | [`SEN_SunSpec_Inclinometer_304_Generic.csv`](./SunSpec/Inclinometer_304/WebdynSunPM/SEN_SunSpec_Inclinometer_304_Generic.csv) | `76a4a6aef6e19591...` |
| `SRC-SUN-055` | Protocol | **SunSpec_Model_305_GPS** | [SunSpec_Model_305_GPS.json](../sources/SunSpec/SunSpec_Model_305_GPS.json) | `JSON` | [`SEN_SunSpec_GPS_Location_305_Generic.csv`](./SunSpec/GPS_Location_305/WebdynSunPM/SEN_SunSpec_GPS_Location_305_Generic.csv) | `9d521bbb2501fc51...` |
| `SRC-SUN-056` | Protocol | **SunSpec_Model_306_Reference_Point_Model** | [SunSpec_Model_306_Reference_Point_Model.json](../sources/SunSpec/SunSpec_Model_306_Reference_Point_Model.json) | `JSON` | [`SEN_SunSpec_Reference_Point_306_Generic.csv`](./SunSpec/Reference_Point_306/WebdynSunPM/SEN_SunSpec_Reference_Point_306_Generic.csv) | `280d54314aaea2d3...` |
| `SRC-SUN-057` | Protocol | **SunSpec_Model_307_Base_Met** | [SunSpec_Model_307_Base_Met.json](../sources/SunSpec/SunSpec_Model_307_Base_Met.json) | `JSON` | [`SEN_SunSpec_Meteo_Station_307_Generic.csv`](./SunSpec/Meteo_Station_307/WebdynSunPM/SEN_SunSpec_Meteo_Station_307_Generic.csv) | `8c45550445e35395...` |
| `SRC-SUN-058` | Protocol | **SunSpec_Model_308_Mini_Met_Model** | [SunSpec_Model_308_Mini_Met_Model.json](../sources/SunSpec/SunSpec_Model_308_Mini_Met_Model.json) | `JSON` | [`SEN_SunSpec_Mini_Meteo_308_Generic.csv`](./SunSpec/Mini_Meteo_308/WebdynSunPM/SEN_SunSpec_Mini_Meteo_308_Generic.csv) | `55358dc26a1b46b4...` |
| `SRC-SUN-059` | Protocol | **SunSpec_Model_3_Secure_Dataset_Read_Request** | [SunSpec_Model_3_Secure_Dataset_Read_Request.json](../sources/SunSpec/SunSpec_Model_3_Secure_Dataset_Read_Request.json) | `JSON` | *Manufacturer reference* | `4e83774aba3a6e11...` |
| `SRC-SUN-060` | Protocol | **SunSpec_Model_401_String_Combiner_Current** | [SunSpec_Model_401_String_Combiner_Current.json](../sources/SunSpec/SunSpec_Model_401_String_Combiner_Current.json) | `JSON` | [`OTH_SunSpec_StringCombiner_401_Generic.csv`](./SunSpec/StringCombiner_401/WebdynSunPM/OTH_SunSpec_StringCombiner_401_Generic.csv) | `c3466a01b8e36306...` |
| `SRC-SUN-061` | Protocol | **SunSpec_Model_402_String_Combiner_Advanced** | [SunSpec_Model_402_String_Combiner_Advanced.json](../sources/SunSpec/SunSpec_Model_402_String_Combiner_Advanced.json) | `JSON` | [`OTH_SunSpec_StringCombiner_402_Generic.csv`](./SunSpec/StringCombiner_402/WebdynSunPM/OTH_SunSpec_StringCombiner_402_Generic.csv) | `651fdd4684d0b3d6...` |
| `SRC-SUN-062` | Protocol | **SunSpec_Model_403_String_Combiner_Current** | [SunSpec_Model_403_String_Combiner_Current.json](../sources/SunSpec/SunSpec_Model_403_String_Combiner_Current.json) | `JSON` | [`OTH_SunSpec_StringCombiner_Adv_403_Generic.csv`](./SunSpec/StringCombiner_Adv_403/WebdynSunPM/OTH_SunSpec_StringCombiner_Adv_403_Generic.csv) | `72ca777f8085ba4f...` |
| `SRC-SUN-063` | Protocol | **SunSpec_Model_404_String_Combiner_Advanced** | [SunSpec_Model_404_String_Combiner_Advanced.json](../sources/SunSpec/SunSpec_Model_404_String_Combiner_Advanced.json) | `JSON` | [`OTH_SunSpec_StringCombiner_Adv_404_Generic.csv`](./SunSpec/StringCombiner_Adv_404/WebdynSunPM/OTH_SunSpec_StringCombiner_Adv_404_Generic.csv) | `8df1187f15bc6ceb...` |
| `SRC-SUN-064` | Protocol | **SunSpec_Model_4_Secure_Dataset_Read_Response** | [SunSpec_Model_4_Secure_Dataset_Read_Response.json](../sources/SunSpec/SunSpec_Model_4_Secure_Dataset_Read_Response.json) | `JSON` | *Manufacturer reference* | `7e93015d5dd99ca4...` |
| `SRC-SUN-065` | Protocol | **SunSpec_Model_501_Solar_Module** | [SunSpec_Model_501_Solar_Module.json](../sources/SunSpec/SunSpec_Model_501_Solar_Module.json) | `JSON` | [`OTH_SunSpec_SolarModule_501_Generic.csv`](./SunSpec/SolarModule_501/WebdynSunPM/OTH_SunSpec_SolarModule_501_Generic.csv) | `91e9654808867e53...` |
| `SRC-SUN-066` | Protocol | **SunSpec_Model_502_Solar_Module** | [SunSpec_Model_502_Solar_Module.json](../sources/SunSpec/SunSpec_Model_502_Solar_Module.json) | `JSON` | [`OTH_SunSpec_SolarModule_502_Generic.csv`](./SunSpec/SolarModule_502/WebdynSunPM/OTH_SunSpec_SolarModule_502_Generic.csv) | `7e418e5abc65b0bf...` |
| `SRC-SUN-067` | Protocol | **SunSpec_Model_5_Secure_Write_Request** | [SunSpec_Model_5_Secure_Write_Request.json](../sources/SunSpec/SunSpec_Model_5_Secure_Write_Request.json) | `JSON` | *Manufacturer reference* | `e5f75fc906638cc2...` |
| `SRC-SUN-068` | Protocol | **SunSpec_Model_601_Tracker_Controller_DRAFT_2** | [SunSpec_Model_601_Tracker_Controller_DRAFT_2.json](../sources/SunSpec/SunSpec_Model_601_Tracker_Controller_DRAFT_2.json) | `JSON` | [`OTH_SunSpec_Tracker_Controller_601_Generic.csv`](./SunSpec/Tracker_Controller_601/WebdynSunPM/OTH_SunSpec_Tracker_Controller_601_Generic.csv) | `04621852475ab772...` |
| `SRC-SUN-069` | Protocol | **SunSpec_Model_63001_SunSpec_Test_Model_1** | [SunSpec_Model_63001_SunSpec_Test_Model_1.json](../sources/SunSpec/SunSpec_Model_63001_SunSpec_Test_Model_1.json) | `JSON` | *Manufacturer reference* | `6ca473863e833036...` |
| `SRC-SUN-070` | Protocol | **SunSpec_Model_63002_SunSpec_Test_Model_2** | [SunSpec_Model_63002_SunSpec_Test_Model_2.json](../sources/SunSpec/SunSpec_Model_63002_SunSpec_Test_Model_2.json) | `JSON` | *Manufacturer reference* | `eab5a9a237747049...` |
| `SRC-SUN-071` | Protocol | **SunSpec_Model_64001_Veris_Status_and_Configuration** | [SunSpec_Model_64001_Veris_Status_and_Configuration.json](../sources/SunSpec/SunSpec_Model_64001_Veris_Status_and_Configuration.json) | `JSON` | *Manufacturer reference* | `b814382d5c6ede4f...` |
| `SRC-SUN-072` | Protocol | **SunSpec_Model_64020_Mersen_GreenString** | [SunSpec_Model_64020_Mersen_GreenString.json](../sources/SunSpec/SunSpec_Model_64020_Mersen_GreenString.json) | `JSON` | *Manufacturer reference* | `3e1984356b750e80...` |
| `SRC-SUN-073` | Protocol | **SunSpec_Model_64101_Eltek_Inverter_Extension** | [SunSpec_Model_64101_Eltek_Inverter_Extension.json](../sources/SunSpec/SunSpec_Model_64101_Eltek_Inverter_Extension.json) | `JSON` | *Manufacturer reference* | `58fcbfdb98a4659e...` |
| `SRC-SUN-074` | Protocol | **SunSpec_Model_64111_Basic_Charge_Controller** | [SunSpec_Model_64111_Basic_Charge_Controller.json](../sources/SunSpec/SunSpec_Model_64111_Basic_Charge_Controller.json) | `JSON` | *Manufacturer reference* | `9f41d36c3290e5ac...` |
| `SRC-SUN-075` | Protocol | **SunSpec_Model_64112_OutBack_FM_Charge_Controller** | [SunSpec_Model_64112_OutBack_FM_Charge_Controller.json](../sources/SunSpec/SunSpec_Model_64112_OutBack_FM_Charge_Controller.json) | `JSON` | *Manufacturer reference* | `ec37be7aaac7d38d...` |
| `SRC-SUN-076` | Protocol | **SunSpec_Model_64410_DC_Simulator_Control_Interface** | [SunSpec_Model_64410_DC_Simulator_Control_Interface.json](../sources/SunSpec/SunSpec_Model_64410_DC_Simulator_Control_Interface.json) | `JSON` | *Manufacturer reference* | `7b532ffe3960c591...` |
| `SRC-SUN-077` | Protocol | **SunSpec_Model_64411_AC_Simulator_Control_Interface** | [SunSpec_Model_64411_AC_Simulator_Control_Interface.json](../sources/SunSpec/SunSpec_Model_64411_AC_Simulator_Control_Interface.json) | `JSON` | *Manufacturer reference* | `5a9b3df905ecd3f2...` |
| `SRC-SUN-078` | Protocol | **SunSpec_Model_64412_DER_Cyber_Exploitation** | [SunSpec_Model_64412_DER_Cyber_Exploitation.json](../sources/SunSpec/SunSpec_Model_64412_DER_Cyber_Exploitation.json) | `JSON` | *Manufacturer reference* | `ba50ac1dc60ce7b1...` |
| `SRC-SUN-079` | Protocol | **SunSpec_Model_64413_PV_Curves** | [SunSpec_Model_64413_PV_Curves.json](../sources/SunSpec/SunSpec_Model_64413_PV_Curves.json) | `JSON` | *Manufacturer reference* | `b13562a9301e1b96...` |
| `SRC-SUN-080` | Protocol | **SunSpec_Model_64414_DER_Simulation_Controls** | [SunSpec_Model_64414_DER_Simulation_Controls.json](../sources/SunSpec/SunSpec_Model_64414_DER_Simulation_Controls.json) | `JSON` | *Manufacturer reference* | `5d597a7c5fda264a...` |
| `SRC-SUN-081` | Protocol | **SunSpec_Model_64415_CSIP_Client_Control** | [SunSpec_Model_64415_CSIP_Client_Control.json](../sources/SunSpec/SunSpec_Model_64415_CSIP_Client_Control.json) | `JSON` | *Manufacturer reference* | `6e90358c548a0dc1...` |
| `SRC-SUN-082` | Protocol | **SunSpec_Model_6_Secure_Write_Sequential_Request** | [SunSpec_Model_6_Secure_Write_Sequential_Request.json](../sources/SunSpec/SunSpec_Model_6_Secure_Write_Sequential_Request.json) | `JSON` | *Manufacturer reference* | `420c5279572da5f4...` |
| `SRC-SUN-083` | Protocol | **SunSpec_Model_701_DER_AC_Measurement** | [SunSpec_Model_701_DER_AC_Measurement.json](../sources/SunSpec/SunSpec_Model_701_DER_AC_Measurement.json) | `JSON` | [`BAT_SunSpec_DER_700_Storage_713_Generic.csv`](./SunSpec/DER_700_Storage_713/WebdynSunPM/BAT_SunSpec_DER_700_Storage_713_Generic.csv)<br>[`INV_SunSpec_DER_700_Core_Generic.csv`](./SunSpec/DER_700_Core/WebdynSunPM/INV_SunSpec_DER_700_Core_Generic.csv)<br>[`INV_SunSpec_DER_700_EnterService_703_Generic.csv`](./SunSpec/DER_700_EnterService_703/WebdynSunPM/INV_SunSpec_DER_700_EnterService_703_Generic.csv)<br>[`INV_SunSpec_DER_700_FreqDroop_711_Generic.csv`](./SunSpec/DER_700_FreqDroop_711/WebdynSunPM/INV_SunSpec_DER_700_FreqDroop_711_Generic.csv)<br>[`INV_SunSpec_DER_700_TripHF_710_Generic.csv`](./SunSpec/DER_700_TripHF_710/WebdynSunPM/INV_SunSpec_DER_700_TripHF_710_Generic.csv)<br>*(+6 more files)* | `0ef1c1968241e9ac...` |
| `SRC-SUN-084` | Protocol | **SunSpec_Model_702_DER_Capacity** | [SunSpec_Model_702_DER_Capacity.json](../sources/SunSpec/SunSpec_Model_702_DER_Capacity.json) | `JSON` | [`INV_SunSpec_DER_700_Core_Generic.csv`](./SunSpec/DER_700_Core/WebdynSunPM/INV_SunSpec_DER_700_Core_Generic.csv) | `30aee97da4ae71a9...` |
| `SRC-SUN-085` | Protocol | **SunSpec_Model_703_Enter_Service** | [SunSpec_Model_703_Enter_Service.json](../sources/SunSpec/SunSpec_Model_703_Enter_Service.json) | `JSON` | [`INV_SunSpec_DER_700_EnterService_703_Generic.csv`](./SunSpec/DER_700_EnterService_703/WebdynSunPM/INV_SunSpec_DER_700_EnterService_703_Generic.csv) | `96c01118a8fc2629...` |
| `SRC-SUN-086` | Protocol | **SunSpec_Model_704_DER_AC_Controls** | [SunSpec_Model_704_DER_AC_Controls.json](../sources/SunSpec/SunSpec_Model_704_DER_AC_Controls.json) | `JSON` | [`INV_SunSpec_DER_700_Controls_Generic.csv`](./SunSpec/DER_700_Controls/WebdynSunPM/INV_SunSpec_DER_700_Controls_Generic.csv) | `3600babfeec08fa1...` |
| `SRC-SUN-087` | Protocol | **SunSpec_Model_705_DER_Volt-Var** | [SunSpec_Model_705_DER_Volt-Var.json](../sources/SunSpec/SunSpec_Model_705_DER_Volt-Var.json) | `JSON` | [`INV_SunSpec_DER_700_VoltVar_705_Generic.csv`](./SunSpec/DER_700_VoltVar_705/WebdynSunPM/INV_SunSpec_DER_700_VoltVar_705_Generic.csv) | `407f01cac4d8fb38...` |
| `SRC-SUN-088` | Protocol | **SunSpec_Model_706_DER_Volt-Watt** | [SunSpec_Model_706_DER_Volt-Watt.json](../sources/SunSpec/SunSpec_Model_706_DER_Volt-Watt.json) | `JSON` | [`INV_SunSpec_DER_700_VoltWatt_706_Generic.csv`](./SunSpec/DER_700_VoltWatt_706/WebdynSunPM/INV_SunSpec_DER_700_VoltWatt_706_Generic.csv) | `1c34043e21cbf11c...` |
| `SRC-SUN-089` | Protocol | **SunSpec_Model_707_DER_Trip_LV** | [SunSpec_Model_707_DER_Trip_LV.json](../sources/SunSpec/SunSpec_Model_707_DER_Trip_LV.json) | `JSON` | [`INV_SunSpec_DER_700_TripLV_707_Generic.csv`](./SunSpec/DER_700_TripLV_707/WebdynSunPM/INV_SunSpec_DER_700_TripLV_707_Generic.csv) | `45e4ac69e847ef67...` |
| `SRC-SUN-090` | Protocol | **SunSpec_Model_708_DER_Trip_HV** | [SunSpec_Model_708_DER_Trip_HV.json](../sources/SunSpec/SunSpec_Model_708_DER_Trip_HV.json) | `JSON` | [`INV_SunSpec_DER_700_TripHV_708_Generic.csv`](./SunSpec/DER_700_TripHV_708/WebdynSunPM/INV_SunSpec_DER_700_TripHV_708_Generic.csv) | `e362e6b9f68b5301...` |
| `SRC-SUN-091` | Protocol | **SunSpec_Model_709_DER_Trip_LF** | [SunSpec_Model_709_DER_Trip_LF.json](../sources/SunSpec/SunSpec_Model_709_DER_Trip_LF.json) | `JSON` | [`INV_SunSpec_DER_700_TripLF_709_Generic.csv`](./SunSpec/DER_700_TripLF_709/WebdynSunPM/INV_SunSpec_DER_700_TripLF_709_Generic.csv) | `1a9c78b171972631...` |
| `SRC-SUN-092` | Protocol | **SunSpec_Model_710_DER_Trip_HF** | [SunSpec_Model_710_DER_Trip_HF.json](../sources/SunSpec/SunSpec_Model_710_DER_Trip_HF.json) | `JSON` | [`INV_SunSpec_DER_700_TripHF_710_Generic.csv`](./SunSpec/DER_700_TripHF_710/WebdynSunPM/INV_SunSpec_DER_700_TripHF_710_Generic.csv) | `c71ae5fd67d5a7e6...` |
| `SRC-SUN-093` | Protocol | **SunSpec_Model_711_DER_Frequency_Droop** | [SunSpec_Model_711_DER_Frequency_Droop.json](../sources/SunSpec/SunSpec_Model_711_DER_Frequency_Droop.json) | `JSON` | [`INV_SunSpec_DER_700_FreqDroop_711_Generic.csv`](./SunSpec/DER_700_FreqDroop_711/WebdynSunPM/INV_SunSpec_DER_700_FreqDroop_711_Generic.csv) | `0b7c476837eb2f14...` |
| `SRC-SUN-094` | Protocol | **SunSpec_Model_712_DER_Watt-Var** | [SunSpec_Model_712_DER_Watt-Var.json](../sources/SunSpec/SunSpec_Model_712_DER_Watt-Var.json) | `JSON` | [`INV_SunSpec_DER_700_WattVar_712_Generic.csv`](./SunSpec/DER_700_WattVar_712/WebdynSunPM/INV_SunSpec_DER_700_WattVar_712_Generic.csv) | `6a9f321801653865...` |
| `SRC-SUN-095` | Protocol | **SunSpec_Model_713_DER_Storage_Capacity** | [SunSpec_Model_713_DER_Storage_Capacity.json](../sources/SunSpec/SunSpec_Model_713_DER_Storage_Capacity.json) | `JSON` | [`BAT_SunSpec_DER_700_Storage_713_Generic.csv`](./SunSpec/DER_700_Storage_713/WebdynSunPM/BAT_SunSpec_DER_700_Storage_713_Generic.csv) | `1d3e0d06ee10b02c...` |
| `SRC-SUN-096` | Protocol | **SunSpec_Model_714_DER_DC_Measurement** | [SunSpec_Model_714_DER_DC_Measurement.json](../sources/SunSpec/SunSpec_Model_714_DER_DC_Measurement.json) | `JSON` | [`INV_SunSpec_DER_700_Controls_Generic.csv`](./SunSpec/DER_700_Controls/WebdynSunPM/INV_SunSpec_DER_700_Controls_Generic.csv) | `4e0357b1091c6c83...` |
| `SRC-SUN-097` | Protocol | **SunSpec_Model_715_DERCtl** | [SunSpec_Model_715_DERCtl.json](../sources/SunSpec/SunSpec_Model_715_DERCtl.json) | `JSON` | *Manufacturer reference* | `1c5c8541dd07718a...` |
| `SRC-SUN-098` | Protocol | **SunSpec_Model_7_Secure_Write_Response_Model_DRAFT_1** | [SunSpec_Model_7_Secure_Write_Response_Model_DRAFT_1.json](../sources/SunSpec/SunSpec_Model_7_Secure_Write_Response_Model_DRAFT_1.json) | `JSON` | *Manufacturer reference* | `9075fa125888eee3...` |
| `SRC-SUN-099` | Protocol | **SunSpec_Model_801_Energy_Storage_Base_Model_DEPRECATED** | [SunSpec_Model_801_Energy_Storage_Base_Model_DEPRECATED.json](../sources/SunSpec/SunSpec_Model_801_Energy_Storage_Base_Model_DEPRECATED.json) | `JSON` | *Manufacturer reference* | `b5b29ecd37fe5592...` |
| `SRC-SUN-100` | Protocol | **SunSpec_Model_802_Battery_Base_Model** | [SunSpec_Model_802_Battery_Base_Model.json](../sources/SunSpec/SunSpec_Model_802_Battery_Base_Model.json) | `JSON` | [`BAT_SunSpec_Storage_Base_802_Generic.csv`](./SunSpec/Storage_Base_802/WebdynSunPM/BAT_SunSpec_Storage_Base_802_Generic.csv) | `e0e216bc2abf1421...` |
| `SRC-SUN-101` | Protocol | **SunSpec_Model_803_Lithium-Ion_Battery_Bank_Model** | [SunSpec_Model_803_Lithium-Ion_Battery_Bank_Model.json](../sources/SunSpec/SunSpec_Model_803_Lithium-Ion_Battery_Bank_Model.json) | `JSON` | [`BAT_SunSpec_LiIon_Bank_803_Generic.csv`](./SunSpec/LiIon_Bank_803/WebdynSunPM/BAT_SunSpec_LiIon_Bank_803_Generic.csv) | `e9dd7d111f204643...` |
| `SRC-SUN-102` | Protocol | **SunSpec_Model_804_Lithium-Ion_String_Model** | [SunSpec_Model_804_Lithium-Ion_String_Model.json](../sources/SunSpec/SunSpec_Model_804_Lithium-Ion_String_Model.json) | `JSON` | [`BAT_SunSpec_LiIon_String_804_Generic.csv`](./SunSpec/LiIon_String_804/WebdynSunPM/BAT_SunSpec_LiIon_String_804_Generic.csv) | `e652388431c500c4...` |
| `SRC-SUN-103` | Protocol | **SunSpec_Model_805_Lithium-Ion_Module_Model** | [SunSpec_Model_805_Lithium-Ion_Module_Model.json](../sources/SunSpec/SunSpec_Model_805_Lithium-Ion_Module_Model.json) | `JSON` | [`BAT_SunSpec_LiIon_Module_805_Generic.csv`](./SunSpec/LiIon_Module_805/WebdynSunPM/BAT_SunSpec_LiIon_Module_805_Generic.csv) | `de750cecc158b4e3...` |
| `SRC-SUN-104` | Protocol | **SunSpec_Model_806_Flow_Battery_Model** | [SunSpec_Model_806_Flow_Battery_Model.json](../sources/SunSpec/SunSpec_Model_806_Flow_Battery_Model.json) | `JSON` | *Manufacturer reference* | `716e5b025441c580...` |
| `SRC-SUN-105` | Protocol | **SunSpec_Model_807_Flow_Battery_String_Model** | [SunSpec_Model_807_Flow_Battery_String_Model.json](../sources/SunSpec/SunSpec_Model_807_Flow_Battery_String_Model.json) | `JSON` | [`BAT_SunSpec_FlowBattery_String_807_Generic.csv`](./SunSpec/FlowBattery_String_807/WebdynSunPM/BAT_SunSpec_FlowBattery_String_807_Generic.csv) | `14632837b3c07518...` |
| `SRC-SUN-106` | Protocol | **SunSpec_Model_808_Flow_Battery_Module_Model** | [SunSpec_Model_808_Flow_Battery_Module_Model.json](../sources/SunSpec/SunSpec_Model_808_Flow_Battery_Module_Model.json) | `JSON` | *Manufacturer reference* | `1634e31932599f2c...` |
| `SRC-SUN-107` | Protocol | **SunSpec_Model_809_Flow_Battery_Stack_Model** | [SunSpec_Model_809_Flow_Battery_Stack_Model.json](../sources/SunSpec/SunSpec_Model_809_Flow_Battery_Stack_Model.json) | `JSON` | *Manufacturer reference* | `ebb66445b747cc05...` |
| `SRC-SUN-108` | Protocol | **SunSpec_Model_8_Get_Device_Security_Certificate** | [SunSpec_Model_8_Get_Device_Security_Certificate.json](../sources/SunSpec/SunSpec_Model_8_Get_Device_Security_Certificate.json) | `JSON` | *Manufacturer reference* | `120d216ae6b34c10...` |
| `SRC-SUN-109` | Protocol | **SunSpec_Model_9_Set_Operator_Security_Certificate** | [SunSpec_Model_9_Set_Operator_Security_Certificate.json](../sources/SunSpec/SunSpec_Model_9_Set_Operator_Security_Certificate.json) | `JSON` | *Manufacturer reference* | `5c4962e57b3eb891...` |

---

## Sungrow
- **Standard Protocol**: Modbus RTU / TCP (FC 03, 04, 06, 16)
- **Baudrate & Framing**: 9600 bps / TCP 502 | 8 data bits, None parity, 1 stop bit
- **Addressing & Endianness**: 1-based / Register 5000.. / 13000.. | Word Order: Big-Endian / SunSpec
- **Indexed Documents**: `8` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SUN-110` | Protocol | **Modbus Protocol for PV Combiner Box with 24 Inputs V1.7.0.2-2017.10.23 EN** | [Modbus Protocol for PV Combiner Box with 24 Inputs V1.7.0.2-2017.10.23 EN.pdf](../sources/Sungrow/Modbus%20Protocol%20for%20PV%20Combiner%20Box%20with%2024%20Inputs%20V1.7.0.2-2017.10.23%20EN.pdf) | `PDF` | [`INV_Sungrow_PVCombinerBox_Generic.csv`](./Sungrow/PVCombinerBox/WebdynSunPM/INV_Sungrow_PVCombinerBox_Generic.csv) | `33893c6e8ce64914...` |
| `SRC-SUN-111` | Protocol | **TI_20210113_Logger_Communication Protocol_V1.0.2.5_EN** | [TI_20210113_Logger_Communication Protocol_V1.0.2.5_EN.pdf](../sources/Sungrow/TI_20210113_Logger_Communication%20Protocol_V1.0.2.5_EN.pdf) | `PDF` | [`COM_Sungrow_Logger1000_3000_Generic.csv`](./Sungrow/Logger1000_3000/WebdynSunPM/COM_Sungrow_Logger1000_3000_Generic.csv) | `1285718eef85bb0d...` |
| `SRC-SUN-112` | Protocol | **TI_20240929_Communication Protocol of Residential & Commercial PV Grid-Connected Inverters_V1.1.73_EN** | [TI_20240929_Communication Protocol of Residential & Commercial PV Grid-Connected Inverters_V1.1.73_EN.pdf](../sources/Sungrow/TI_20240929_Communication%20Protocol%20of%20Residential%20%26%20Commercial%20PV%20Grid-Connected%20Inverters_V1.1.73_EN.pdf) | `PDF` | [`INV_Sungrow_SG_Series_Generic.csv`](./Sungrow/SG_Series/WebdynSunPM/INV_Sungrow_SG_Series_Generic.csv) | `0d179bc361f315cc...` |
| `SRC-SUN-113` | Protocol | **TI_20241202_EMS300CP_IEC104&Modbus Communication Protocol（P014 software version）_CN&EN** | [TI_20241202_EMS300CP_IEC104&Modbus Communication Protocol（P014 software version）_CN&EN.xlsx](../sources/Sungrow/TI_20241202_EMS300CP_IEC104%26Modbus%20Communication%20Protocol%EF%BC%88P014%20software%20version%EF%BC%89_CN%26EN.xlsx) | `XLSX` | *Manufacturer reference* | `5e49ef0ec02f248d...` |
| `SRC-SUN-114` | Protocol | **TI_20250620_Communication Protocol of Residential Hybrid Inverter_V1.1.9_EN** | [TI_20250620_Communication Protocol of Residential Hybrid Inverter_V1.1.9_EN.pdf](../sources/Sungrow/TI_20250620_Communication%20Protocol%20of%20Residential%20Hybrid%20Inverter_V1.1.9_EN.pdf) | `PDF` | [`INV_Sungrow_SH_Hybrid_V1.1.9_Generic.csv`](./Sungrow/SH_Hybrid_V1.1.9/WebdynSunPM/INV_Sungrow_SH_Hybrid_V1.1.9_Generic.csv) | `db6092da65a92f6b...` |
| `SRC-SUN-115` | Protocol | **TI_20251013_LC300_IEC104 Communication Protocol_V9_EN** | [TI_20251013_LC300_IEC104 Communication Protocol_V9_EN.xlsx](../sources/Sungrow/TI_20251013_LC300_IEC104%20Communication%20Protocol_V9_EN.xlsx) | `XLSX` | *Manufacturer reference* | `2b48b8628879ebfa...` |
| `SRC-SUN-116` | Protocol | **TI_20251013_LC300_Modbus Communication Protocol_V8_EN** | [TI_20251013_LC300_Modbus Communication Protocol_V8_EN.xlsx](../sources/Sungrow/TI_20251013_LC300_Modbus%20Communication%20Protocol_V8_EN.xlsx) | `XLSX` | [`BAT_Sungrow_LC3000_Generic.csv`](./Sungrow/LC3000/WebdynSunPM/BAT_Sungrow_LC3000_Generic.csv)<br>[`COM_Sungrow_LC300_Generic.csv`](./Sungrow/LC300/WebdynSunPM/COM_Sungrow_LC300_Generic.csv)<br>[`COM_Sungrow_TI_20251013_Generic.csv`](./Sungrow/TI_20251013/WebdynSunPM/COM_Sungrow_TI_20251013_Generic.csv) | `0dce735215336f75...` |
| `SRC-SUN-117` | Protocol | **Value work state alarms** | [Value work state alarms.xlsx](../sources/Sungrow/Value%20work%20state%20alarms.xlsx) | `XLSX` | [`INV_Sungrow_WORK_MODBUS_Generic.csv`](./Sungrow/WORK_MODBUS/WebdynSunPM/INV_Sungrow_WORK_MODBUS_Generic.csv) | `c91918dcfaefcbde...` |

---

## Systemair
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-SYS-001` | Protocol | **Systemair_SAVECair_Modbus_Variable_List** | [Systemair_SAVECair_Modbus_Variable_List.pdf](../sources/Systemair/Systemair_SAVECair_Modbus_Variable_List.pdf) | `PDF` | [`OTH_Systemair_SAVECair_Ventilation_Generic.csv`](./Systemair/SAVECair_Ventilation/WebdynSunPM/OTH_Systemair_SAVECair_Ventilation_Generic.csv) | `c845c0f67d462315...` |
| `SRC-SYS-002` | Protocol | **Systemair_SAVE_Modbus_Variable_List** | [Systemair_SAVE_Modbus_Variable_List.pdf](../sources/Systemair/Systemair_SAVE_Modbus_Variable_List.pdf) | `PDF` | [`OTH_Systemair_SAVE_Classic_Ventilation_Generic.csv`](./Systemair/SAVE_Classic_Ventilation/WebdynSunPM/OTH_Systemair_SAVE_Classic_Ventilation_Generic.csv) | `c51d15c1c2dd58ac...` |

---

## Tbox
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-TBO-001` | Protocol | **Acero_Dondish_SCADA_Gateway_Modbus_Registers** | [Acero_Dondish_SCADA_Gateway_Modbus_Registers.xlsx](../sources/Tbox/Acero_Dondish_SCADA_Gateway_Modbus_Registers.xlsx) | `XLSX` | [`COM_Tbox_Acero_SCADA_Generic.csv`](./Tbox/Acero_SCADA/WebdynSunPM/COM_Tbox_Acero_SCADA_Generic.csv) | `c4abe9f537a2bef0...` |

---

## Teltonika
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `21` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-TEL-001` | Protocol | **Teltonika_RUT200_Monitoring_via_Modbus** | [Teltonika_RUT200_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT200_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT200_Generic.csv`](./Teltonika/RUT200/WebdynSunPM/COM_Teltonika_RUT200_Generic.csv) | `798f7a35b8317e01...` |
| `SRC-TEL-002` | Protocol | **Teltonika_RUT240_Monitoring_via_Modbus** | [Teltonika_RUT240_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT240_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT240_Generic.csv`](./Teltonika/RUT240/WebdynSunPM/COM_Teltonika_RUT240_Generic.csv) | `70fbdf547d10ddbb...` |
| `SRC-TEL-003` | Protocol | **Teltonika_RUT241_Monitoring_via_Modbus** | [Teltonika_RUT241_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT241_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT241_Generic.csv`](./Teltonika/RUT241/WebdynSunPM/COM_Teltonika_RUT241_Generic.csv) | `4dcbd3319e158444...` |
| `SRC-TEL-004` | Protocol | **Teltonika_RUT300_Monitoring_via_Modbus** | [Teltonika_RUT300_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT300_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT300_Generic.csv`](./Teltonika/RUT300/WebdynSunPM/COM_Teltonika_RUT300_Generic.csv) | `b77110002f725b4e...` |
| `SRC-TEL-005` | Protocol | **Teltonika_RUT360_Monitoring_via_Modbus** | [Teltonika_RUT360_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT360_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT360_Generic.csv`](./Teltonika/RUT360/WebdynSunPM/COM_Teltonika_RUT360_Generic.csv) | `a7e89e272078d4d0...` |
| `SRC-TEL-006` | Protocol | **Teltonika_RUT901_Monitoring_via_Modbus** | [Teltonika_RUT901_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT901_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT901_Generic.csv`](./Teltonika/RUT901/WebdynSunPM/COM_Teltonika_RUT901_Generic.csv) | `2d940603bb943c88...` |
| `SRC-TEL-007` | Protocol | **Teltonika_RUT906_Monitoring_via_Modbus** | [Teltonika_RUT906_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT906_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT906_Generic.csv`](./Teltonika/RUT906/WebdynSunPM/COM_Teltonika_RUT906_Generic.csv) | `1f4959f5913ce65f...` |
| `SRC-TEL-008` | Protocol | **Teltonika_RUT950_Monitoring_via_Modbus** | [Teltonika_RUT950_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT950_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT950_Generic.csv`](./Teltonika/RUT950/WebdynSunPM/COM_Teltonika_RUT950_Generic.csv) | `7c8f739a6ef7962d...` |
| `SRC-TEL-009` | Protocol | **Teltonika_RUT955_Monitoring_via_Modbus** | [Teltonika_RUT955_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT955_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT955_Generic.csv`](./Teltonika/RUT955/WebdynSunPM/COM_Teltonika_RUT955_Generic.csv) | `b2e95fd7c5ce5a0f...` |
| `SRC-TEL-010` | Protocol | **Teltonika_RUT956_Monitoring_via_Modbus** | [Teltonika_RUT956_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUT956_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUT956_Generic.csv`](./Teltonika/RUT956/WebdynSunPM/COM_Teltonika_RUT956_Generic.csv) | `e2c02830f823c7fc...` |
| `SRC-TEL-011` | Protocol | **Teltonika_RUTX09_Monitoring_via_Modbus** | [Teltonika_RUTX09_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUTX09_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUTX09_Generic.csv`](./Teltonika/RUTX09/WebdynSunPM/COM_Teltonika_RUTX09_Generic.csv) | `5e6b006292d4c0b0...` |
| `SRC-TEL-012` | Protocol | **Teltonika_RUTX10_Monitoring_via_Modbus** | [Teltonika_RUTX10_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUTX10_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUTX10_Generic.csv`](./Teltonika/RUTX10/WebdynSunPM/COM_Teltonika_RUTX10_Generic.csv) | `649e637ecda1027e...` |
| `SRC-TEL-013` | Protocol | **Teltonika_RUTX11_Monitoring_via_Modbus** | [Teltonika_RUTX11_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUTX11_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUTX11_Generic.csv`](./Teltonika/RUTX11/WebdynSunPM/COM_Teltonika_RUTX11_Generic.csv) | `04153dc7a8033c5c...` |
| `SRC-TEL-014` | Protocol | **Teltonika_RUTX12_Monitoring_via_Modbus** | [Teltonika_RUTX12_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUTX12_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUTX12_Generic.csv`](./Teltonika/RUTX12/WebdynSunPM/COM_Teltonika_RUTX12_Generic.csv) | `cea1cf8e2d406987...` |
| `SRC-TEL-015` | Protocol | **Teltonika_RUTX14_Monitoring_via_Modbus** | [Teltonika_RUTX14_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUTX14_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUTX14_Generic.csv`](./Teltonika/RUTX14/WebdynSunPM/COM_Teltonika_RUTX14_Generic.csv) | `956a51ae6f98362e...` |
| `SRC-TEL-016` | Protocol | **Teltonika_RUTX50_Monitoring_via_Modbus** | [Teltonika_RUTX50_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_RUTX50_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_RUTX50_Generic.csv`](./Teltonika/RUTX50/WebdynSunPM/COM_Teltonika_RUTX50_Generic.csv) | `4c4457578b2b2aac...` |
| `SRC-TEL-017` | Protocol | **Teltonika_TRB140_Monitoring_via_Modbus** | [Teltonika_TRB140_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_TRB140_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_TRB140_Generic.csv`](./Teltonika/TRB140/WebdynSunPM/COM_Teltonika_TRB140_Generic.csv) | `a00322737d2b1833...` |
| `SRC-TEL-018` | Protocol | **Teltonika_TRB141_Monitoring_via_Modbus** | [Teltonika_TRB141_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_TRB141_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_TRB141_Generic.csv`](./Teltonika/TRB141/WebdynSunPM/COM_Teltonika_TRB141_Generic.csv) | `80ac88bb97746b64...` |
| `SRC-TEL-019` | Protocol | **Teltonika_TRB142_Monitoring_via_Modbus** | [Teltonika_TRB142_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_TRB142_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_TRB142_Generic.csv`](./Teltonika/TRB142/WebdynSunPM/COM_Teltonika_TRB142_Generic.csv) | `e2c84926eb9832a7...` |
| `SRC-TEL-020` | Protocol | **Teltonika_TRB145_Monitoring_via_Modbus** | [Teltonika_TRB145_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_TRB145_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_TRB145_Generic.csv`](./Teltonika/TRB145/WebdynSunPM/COM_Teltonika_TRB145_Generic.csv) | `2ea6577659928955...` |
| `SRC-TEL-021` | Protocol | **Teltonika_TRB245_Monitoring_via_Modbus** | [Teltonika_TRB245_Monitoring_via_Modbus.html](../sources/Teltonika/Teltonika_TRB245_Monitoring_via_Modbus.html) | `HTML` | [`COM_Teltonika_TRB245_Generic.csv`](./Teltonika/TRB245/WebdynSunPM/COM_Teltonika_TRB245_Generic.csv) | `2b5d411bee960431...` |

---

## Thermokon
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-THE-001` | Protocol | **Specification_USE-RS485_Modbus_RevO** | [Specification_USE-RS485_Modbus_RevO.pdf](../sources/Thermokon/Specification_USE-RS485_Modbus_RevO.pdf) | `PDF` | [`SEN_Thermokon_AGS55_Generic.csv`](./Thermokon/AGS55/WebdynSunPM/SEN_Thermokon_AGS55_Generic.csv) | `956bcb6feee49c10...` |

---

## Thies
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-THI-001` | Protocol | **4.3352.x0.400-401_wind_transmitter_firstclass-advanced-x_eng** | [4.3352.x0.400-401_wind_transmitter_firstclass-advanced-x_eng.pdf](../sources/Thies/4.3352.x0.400-401_wind_transmitter_firstclass-advanced-x_eng.pdf) | `PDF` | [`SEN_Thies_Wind_Transmitter_Generic.csv`](./Thies/Wind_Transmitter/WebdynSunPM/SEN_Thies_Wind_Transmitter_Generic.csv) | `1a0f38d54c345d04...` |
| `SRC-THI-002` | Protocol | **4.92xx.x0.xxx_clima_sensor_us_e** | [4.92xx.x0.xxx_clima_sensor_us_e.pdf](../sources/Thies/4.92xx.x0.xxx_clima_sensor_us_e.pdf) | `PDF` | [`SEN_Thies_CLIMA_Generic.csv`](./Thies/CLIMA/WebdynSunPM/SEN_Thies_CLIMA_Generic.csv) | `544a0f640ea959ad...` |

---

## Ticmaster
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `4` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-TIC-001` | Protocol | **Copie de TicMaster-Mapping - FW41.39+ (006)** | [Copie de TicMaster-Mapping - FW41.39+ (006).xlsx](../sources/Ticmaster/Copie%20de%20TicMaster-Mapping%20-%20FW41.39%2B%20%28006%29.xlsx) | `XLSX` | [`OTH_Ticmaster_Mapping_-_Generic.csv`](./Ticmaster/Mapping_-/WebdynSunPM/OTH_Ticmaster_Mapping_-_Generic.csv) | `fad4ab8c3e315c57...` |
| `SRC-TIC-002` | Protocol | **TicMaster-Mapping - FW41.48+** | [TicMaster-Mapping - FW41.48+.xlsx](../sources/Ticmaster/TicMaster-Mapping%20-%20FW41.48%2B.xlsx) | `XLSX` | [`OTH_Ticmaster_Mapping_-_Generic.csv`](./Ticmaster/Mapping_-/WebdynSunPM/OTH_Ticmaster_Mapping_-_Generic.csv) | `1a5251868221159e...` |
| `SRC-TIC-003` | Protocol | **TicMaster-Mapping - FW41.60** | [TicMaster-Mapping - FW41.60.xlsx](../sources/Ticmaster/TicMaster-Mapping%20-%20FW41.60.xlsx) | `XLSX` | [`OTH_Ticmaster_Mapping_-_Generic.csv`](./Ticmaster/Mapping_-/WebdynSunPM/OTH_Ticmaster_Mapping_-_Generic.csv) | `b6e4c872b000e79b...` |
| `SRC-TIC-004` | Protocol | **TicMaster-Mapping-FW41.22** | [TicMaster-Mapping-FW41.22.xlsx](../sources/Ticmaster/TicMaster-Mapping-FW41.22.xlsx) | `XLSX` | [`OTH_Ticmaster_Mapping_-_Generic.csv`](./Ticmaster/Mapping_-/WebdynSunPM/OTH_Ticmaster_Mapping_-_Generic.csv) | `492f419c45eea8b5...` |

---

## Vaisala
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-VAI-001` | Protocol | **Vaisala_WXT530_Modbus_M212248EN** | [Vaisala_WXT530_Modbus_M212248EN.pdf](../sources/Vaisala/Vaisala_WXT530_Modbus_M212248EN.pdf) | `PDF` | [`SEN_Vaisala_WXT530_Generic.csv`](./Vaisala/WXT530/WebdynSunPM/SEN_Vaisala_WXT530_Generic.csv) | `c10108fd51cc9cdf...` |

---

## Vectron
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-VEC-001` | Protocol | **Modbus_Vectron** | [Modbus_Vectron.csv](../sources/Vectron/Modbus_Vectron.csv) | `CSV` | [`INV_Vectron_RPS450TL_Generic.csv`](./Vectron/RPS450TL/WebdynSunPM/INV_Vectron_RPS450TL_Generic.csv) | `1c13f044f609c619...` |

---

## Veris
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-VER-001` | Protocol | **e50b1_cx_full_i0d2** | [e50b1_cx_full_i0d2.pdf](../sources/Veris/e50b1_cx_full_i0d2.pdf) | `PDF` | [`MET_Veris_E50B1_C2_C3_Generic.csv`](./Veris/E50B1_C2_C3/WebdynSunPM/MET_Veris_E50B1_C2_C3_Generic.csv) | `ea22c9f5af9d29c2...` |
| `SRC-VER-002` | Protocol | **e50b1a_cxa_full_i0g2** | [e50b1a_cxa_full_i0g2.pdf](../sources/Veris/e50b1a_cxa_full_i0g2.pdf) | `PDF` | *Manufacturer reference* | `91e8ab981cdbdfba...` |
| `SRC-VER-003` | Protocol | **e50c1a_full_i0e2** | [e50c1a_full_i0e2.pdf](../sources/Veris/e50c1a_full_i0e2.pdf) | `PDF` | [`MET_Veris_E50C1A_Generic.csv`](./Veris/E50C1A/WebdynSunPM/MET_Veris_E50C1A_Generic.csv) | `be779dc86b5d94ad...` |

---

## Victron
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `6` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-VIC-001` | Protocol | **CCGX-Modbus-TCP-register-list-2.07** | [CCGX-Modbus-TCP-register-list-2.07.xlsx](../sources/Victron/CCGX-Modbus-TCP-register-list-2.07.xlsx) | `XLSX` | [`BAT_Victron_GX_battery_2.07.csv`](./Victron/GX_battery_2.07/WebdynSunPM/BAT_Victron_GX_battery_2.07.csv)<br>[`COM_Victron_GX_hub4_2.07_2.23.csv`](./Victron/GX_hub4_2.07_2.23/WebdynSunPM/COM_Victron_GX_hub4_2.07_2.23.csv)<br>[`COM_Victron_GX_settings_2.07.csv`](./Victron/GX_settings_2.07/WebdynSunPM/COM_Victron_GX_settings_2.07.csv)<br>[`COM_Victron_GX_system_2.07.csv`](./Victron/GX_system_2.07/WebdynSunPM/COM_Victron_GX_system_2.07.csv)<br>[`INV_Victron_GX_inverter_2.07_2.23.csv`](./Victron/GX_inverter_2.07_2.23/WebdynSunPM/INV_Victron_GX_inverter_2.07_2.23.csv)<br>*(+10 more files)* | `42fd5cab2291c019...` |
| `SRC-VIC-002` | Protocol | **CCGX-Modbus-TCP-register-list-2.23** | [CCGX-Modbus-TCP-register-list-2.23.xlsx](../sources/Victron/CCGX-Modbus-TCP-register-list-2.23.xlsx) | `XLSX` | [`BAT_Victron_GX_battery_2.23_2.80.csv`](./Victron/GX_battery_2.23_2.80/WebdynSunPM/BAT_Victron_GX_battery_2.23_2.80.csv)<br>[`COM_Victron_GX_hub4_2.07_2.23.csv`](./Victron/GX_hub4_2.07_2.23/WebdynSunPM/COM_Victron_GX_hub4_2.07_2.23.csv)<br>[`COM_Victron_GX_settings_2.23.csv`](./Victron/GX_settings_2.23/WebdynSunPM/COM_Victron_GX_settings_2.23.csv)<br>[`COM_Victron_GX_system_2.23_2.80.csv`](./Victron/GX_system_2.23_2.80/WebdynSunPM/COM_Victron_GX_system_2.23_2.80.csv)<br>[`INV_Victron_GX_inverter_2.07_2.23.csv`](./Victron/GX_inverter_2.07_2.23/WebdynSunPM/INV_Victron_GX_inverter_2.07_2.23.csv)<br>*(+13 more files)* | `44ea87e36a237e04...` |
| `SRC-VIC-003` | Protocol | **CCGX-Modbus-TCP-register-list-2.80** | [CCGX-Modbus-TCP-register-list-2.80.xlsx](../sources/Victron/CCGX-Modbus-TCP-register-list-2.80.xlsx) | `XLSX` | [`BAT_Victron_GX_battery_2.23_2.80.csv`](./Victron/GX_battery_2.23_2.80/WebdynSunPM/BAT_Victron_GX_battery_2.23_2.80.csv)<br>[`COM_Victron_GX_hub4_2.80.csv`](./Victron/GX_hub4_2.80/WebdynSunPM/COM_Victron_GX_hub4_2.80.csv)<br>[`COM_Victron_GX_settings_2.80.csv`](./Victron/GX_settings_2.80/WebdynSunPM/COM_Victron_GX_settings_2.80.csv)<br>[`COM_Victron_GX_system_2.23_2.80.csv`](./Victron/GX_system_2.23_2.80/WebdynSunPM/COM_Victron_GX_system_2.23_2.80.csv)<br>[`INV_Victron_GX_inverter_2.80.csv`](./Victron/GX_inverter_2.80/WebdynSunPM/INV_Victron_GX_inverter_2.80.csv)<br>*(+23 more files)* | `3ab649efbe1866de...` |
| `SRC-VIC-004` | Protocol | **CCGX-Modbus-TCP-register-list-3.81** | [CCGX-Modbus-TCP-register-list-3.81.xlsx](../sources/Victron/CCGX-Modbus-TCP-register-list-3.81.xlsx) | `XLSX` | [`BAT_Victron_GX_battery_3.81.csv`](./Victron/GX_battery_3.81/WebdynSunPM/BAT_Victron_GX_battery_3.81.csv)<br>[`COM_Victron_GX_hub4_3.81.csv`](./Victron/GX_hub4_3.81/WebdynSunPM/COM_Victron_GX_hub4_3.81.csv)<br>[`COM_Victron_GX_platform_3.81.csv`](./Victron/GX_platform_3.81/WebdynSunPM/COM_Victron_GX_platform_3.81.csv)<br>[`COM_Victron_GX_settings_3.81.csv`](./Victron/GX_settings_3.81/WebdynSunPM/COM_Victron_GX_settings_3.81.csv)<br>[`COM_Victron_GX_system_3.81.csv`](./Victron/GX_system_3.81/WebdynSunPM/COM_Victron_GX_system_3.81.csv)<br>*(+28 more files)* | `5a81fbf8226bd1f3...` |
| `SRC-VIC-005` | Protocol | **EVCS-Modbus-TCP-register-list-v3.9** | [EVCS-Modbus-TCP-register-list-v3.9.xlsx](../sources/Victron/EVCS-Modbus-TCP-register-list-v3.9.xlsx) | `XLSX` | [`OTH_Victron_EVCS_V1_3.9.csv`](./Victron/EVCS_V1_3.9/WebdynSunPM/OTH_Victron_EVCS_V1_3.9.csv)<br>[`OTH_Victron_EVCS_V2_3.9.csv`](./Victron/EVCS_V2_3.9/WebdynSunPM/OTH_Victron_EVCS_V2_3.9.csv) | `7ec6fd16d65438d6...` |
| `SRC-VIC-006` | Protocol | **Victron_dbus_modbustcp_attributes_latest** | [Victron_dbus_modbustcp_attributes_latest.csv](../sources/Victron/Victron_dbus_modbustcp_attributes_latest.csv) | `CSV` | [`INV_Victron_Modbus_Vectron_Generic.csv`](./Victron/Modbus_Vectron/WebdynSunPM/INV_Victron_Modbus_Vectron_Generic.csv)<br>[`OTH_Victron_CCGX-Modbus-TCP-register-list-2.07_Generic.csv`](./Victron/CCGX-Modbus-TCP-register-list-2.07/WebdynSunPM/OTH_Victron_CCGX-Modbus-TCP-register-list-2.07_Generic.csv)<br>[`OTH_Victron_CCGX-Modbus-TCP-register-list-2.23_Generic.csv`](./Victron/CCGX-Modbus-TCP-register-list-2.23/WebdynSunPM/OTH_Victron_CCGX-Modbus-TCP-register-list-2.23_Generic.csv)<br>[`OTH_Victron_CCGX-Modbus-TCP-register-list-2.80_Generic.csv`](./Victron/CCGX-Modbus-TCP-register-list-2.80/WebdynSunPM/OTH_Victron_CCGX-Modbus-TCP-register-list-2.80_Generic.csv) | `1bd3dfd3115e0edc...` |

---

## Wago
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-WAG-001` | Protocol | **WAGO_750-362_Modbus_TCP_G4_Manual** | [WAGO_750-362_Modbus_TCP_G4_Manual.pdf](../sources/Wago/WAGO_750-362_Modbus_TCP_G4_Manual.pdf) | `PDF` | [`OTH_Wago_750_362_Generic.csv`](./Wago/750_362/WebdynSunPM/OTH_Wago_750_362_Generic.csv) | `680a1f688cbe21e6...` |

---

## WattNode
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-WAT-001` | Protocol | **WND-Modbus-Register-List-FW33** | [WND-Modbus-Register-List-FW33.xls](../sources/WattNode/WND-Modbus-Register-List-FW33.xls) | `XLS` | [`MET_WattNode_WND_WR_MB_Generic.csv`](./WattNode/WND_WR_MB/WebdynSunPM/MET_WattNode_WND_WR_MB_Generic.csv) | `9b335b60fa02b346...` |

---

## Waveshare
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `9` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-WAV-001` | Protocol | **Modbus_RTU_Analog_Output_8CH** | [Modbus_RTU_Analog_Output_8CH.html](../sources/Waveshare/Modbus_RTU_Analog_Output_8CH.html) | `HTML` | [`OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv`](./Waveshare/Modbus_RTU_IO_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv)<br>[`OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv`](./Waveshare/Modbus_RTU_Relay_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv)<br>[`SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv`](./Waveshare/Modbus_RTU_Analog_Input_8CH/WebdynSunPM/SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv) | `6365fe1572f41001...` |
| `SRC-WAV-002` | Protocol | **Modbus_RTU_DC_Monitor** | [Modbus_RTU_DC_Monitor.html](../sources/Waveshare/Modbus_RTU_DC_Monitor.html) | `HTML` | *Manufacturer reference* | `8da7419ffdeb6cba...` |
| `SRC-WAV-003` | Protocol | **Modbus_RTU_Module_A** | [Modbus_RTU_Module_A.html](../sources/Waveshare/Modbus_RTU_Module_A.html) | `HTML` | *Manufacturer reference* | `c35470c2255ed1d6...` |
| `SRC-WAV-004` | Protocol | **Modbus_RTU_PWM_Input_8CH** | [Modbus_RTU_PWM_Input_8CH.html](../sources/Waveshare/Modbus_RTU_PWM_Input_8CH.html) | `HTML` | [`OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv`](./Waveshare/Modbus_RTU_IO_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv)<br>[`OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv`](./Waveshare/Modbus_RTU_Relay_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv)<br>[`SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv`](./Waveshare/Modbus_RTU_Analog_Input_8CH/WebdynSunPM/SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv) | `da2f30881b3064bb...` |
| `SRC-WAV-005` | Protocol | **Waveshare_Modbus_RTU_Analog_Input_8CH** | [Waveshare_Modbus_RTU_Analog_Input_8CH.html](../sources/Waveshare/Waveshare_Modbus_RTU_Analog_Input_8CH.html) | `HTML` | [`SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv`](./Waveshare/Modbus_RTU_Analog_Input_8CH/WebdynSunPM/SEN_Waveshare_Modbus_RTU_Analog_Input_8CH_Generic.csv) | `09b457da7d52009c...` |
| `SRC-WAV-006` | Protocol | **Waveshare_Modbus_RTU_IO_8CH** | [Waveshare_Modbus_RTU_IO_8CH.html](../sources/Waveshare/Waveshare_Modbus_RTU_IO_8CH.html) | `HTML` | [`OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv`](./Waveshare/Modbus_RTU_IO_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_IO_8CH_Generic.csv) | `a6dbc0dcc9cf0d0e...` |
| `SRC-WAV-007` | Protocol | **Waveshare_Modbus_RTU_Relay** | [Waveshare_Modbus_RTU_Relay.html](../sources/Waveshare/Waveshare_Modbus_RTU_Relay.html) | `HTML` | [`OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv`](./Waveshare/Modbus_RTU_Relay_8CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_8CH_Generic.csv) | `0583e2cc19f00c92...` |
| `SRC-WAV-008` | Protocol | **Waveshare_Modbus_RTU_Relay_16CH** | [Waveshare_Modbus_RTU_Relay_16CH.html](../sources/Waveshare/Waveshare_Modbus_RTU_Relay_16CH.html) | `HTML` | [`OTH_Waveshare_Modbus_RTU_Relay_16CH_Generic.csv`](./Waveshare/Modbus_RTU_Relay_16CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_16CH_Generic.csv) | `8dcb88f4ef002d72...` |
| `SRC-WAV-009` | Protocol | **Waveshare_Modbus_RTU_Relay_32CH** | [Waveshare_Modbus_RTU_Relay_32CH.html](../sources/Waveshare/Waveshare_Modbus_RTU_Relay_32CH.html) | `HTML` | [`OTH_Waveshare_Modbus_RTU_Relay_32CH_Generic.csv`](./Waveshare/Modbus_RTU_Relay_32CH/WebdynSunPM/OTH_Waveshare_Modbus_RTU_Relay_32CH_Generic.csv) | `95ddce838f9a88cc...` |

---

## Webdyn
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-WEB-001` | Protocol | **Webdyn - Sens'RF WM-Bus - User Manual_EN** | [Webdyn - Sens'RF WM-Bus - User Manual_EN.pdf](../sources/Webdyn/Webdyn%20-%20Sens%27RF%20WM-Bus%20-%20User%20Manual_EN.pdf) | `PDF` | [`OTH_Webdyn_Sens_IO-8AI_Generic.csv`](./Webdyn/Sens_IO-8AI/WebdynSunPM/OTH_Webdyn_Sens_IO-8AI_Generic.csv) | `2bce33a65e0f4350...` |

---

## Weidmuller
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-WEI-001` | Protocol | **2576780000_00_02-2018_MAN_EM_610_EN** | [2576780000_00_02-2018_MAN_EM_610_EN.pdf](../sources/Weidmuller/2576780000_00_02-2018_MAN_EM_610_EN.pdf) | `PDF` | [`MET_Weidmuller_610_Generic.csv`](./Weidmuller/610/WebdynSunPM/MET_Weidmuller_610_Generic.csv) | `ee5fa017d9ce1ece...` |
| `SRC-WEI-002` | Protocol | **Manual_Transclinic_16i_16i_1k5_L_16i_1k5_H_ES_FR_IT_PT** | [Manual_Transclinic_16i_16i_1k5_L_16i_1k5_H_ES_FR_IT_PT.pdf](../sources/Weidmuller/Manual_Transclinic_16i_16i_1k5_L_16i_1k5_H_ES_FR_IT_PT.pdf) | `PDF` | [`OTH_Weidmuller_Transclinic_Generic.csv`](./Weidmuller/Transclinic/WebdynSunPM/OTH_Weidmuller_Transclinic_Generic.csv) | `c19a248bd9c009e8...` |

---

## X7
- **Standard Protocol**: Modbus TCP (FC 03, 04, 06, 16)
- **Baudrate & Framing**: TCP Port 502 | Modbus TCP encapsulation
- **Addressing & Endianness**: 0-based | Word Order: Big-Endian
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-X7-001` | Protocol | **X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta** | [X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx](../sources/X7/X7-ModbusTcp-PORT502-20261105-V1.0.6-Beta.xlsx) | `XLSX` | [`BAT_X7_X7_BESS_Generic.csv`](./X7/X7_BESS/WebdynSunPM/BAT_X7_X7_BESS_Generic.csv) | `17630570efc930b4...` |

---

## YaskawaSolectria
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `1` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-YAS-001` | Protocol | **docr-070999-a_solectria_xgi_1000_modbus_map** | [docr-070999-a_solectria_xgi_1000_modbus_map.pdf](../sources/YaskawaSolectria/docr-070999-a_solectria_xgi_1000_modbus_map.pdf) | `PDF` | [`INV_YaskawaSolectria_XGI_1000_Generic.csv`](./YaskawaSolectria/XGI_1000/WebdynSunPM/INV_YaskawaSolectria_XGI_1000_Generic.csv) | `62c4fd843914316d...` |

---

## Zelec
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ZEL-001` | Protocol | **notice-compteur-em3100purs-not015401fr** | [notice-compteur-em3100purs-not015401fr.pdf](../sources/Zelec/notice-compteur-em3100purs-not015401fr.pdf) | `PDF` | [`MET_Zelec_EM3100PURSM_Generic.csv`](./Zelec/EM3100PURSM/WebdynSunPM/MET_Zelec_EM3100PURSM_Generic.csv) | `23575c66c5f535b6...` |
| `SRC-ZEL-002` | Protocol | **notice-compteur-em35tcpurs-not015502fr** | [notice-compteur-em35tcpurs-not015502fr.pdf](../sources/Zelec/notice-compteur-em35tcpurs-not015502fr.pdf) | `PDF` | [`MET_Zelec_EM35TCPURS_Generic.csv`](./Zelec/EM35TCPURS/WebdynSunPM/MET_Zelec_EM35TCPURS_Generic.csv) | `e3d5f78286046dc1...` |

---

## Zigor
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `3` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-ZIG-001` | Protocol | **WPM_Inverter_ZIGOR_STR120-250** | [WPM_Inverter_ZIGOR_STR120-250.csv](../sources/Zigor/WPM_Inverter_ZIGOR_STR120-250.csv) | `CSV` | [`INV_Zigor_STR120_250_Generic.csv`](./Zigor/STR120_250/WebdynSunPM/INV_Zigor_STR120_250_Generic.csv) | `440450d08b589c3a...` |
| `SRC-ZIG-002` | Protocol | **WPM_Inverter_ZIGOR_STR20-50** | [WPM_Inverter_ZIGOR_STR20-50.csv](../sources/Zigor/WPM_Inverter_ZIGOR_STR20-50.csv) | `CSV` | [`INV_Zigor_STR20_50_Generic.csv`](./Zigor/STR20_50/WebdynSunPM/INV_Zigor_STR20_50_Generic.csv) | `5b33edb0aea593ab...` |
| `SRC-ZIG-003` | Protocol | **ZIGOR_ZGR_SOLAR_STR_Modbus_221207** | [ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf](../sources/Zigor/ZIGOR_ZGR_SOLAR_STR_Modbus_221207.pdf) | `PDF` | [`INV_Zigor_STR120_250_Generic.csv`](./Zigor/STR120_250/WebdynSunPM/INV_Zigor_STR120_250_Generic.csv)<br>[`INV_Zigor_STR20_50_Generic.csv`](./Zigor/STR20_50/WebdynSunPM/INV_Zigor_STR20_50_Generic.csv) | `cdf06659a22572e9...` |

---

## go-e
- **Standard Protocol**: See model manual
- **Baudrate & Framing**: Check device configuration | See model manual
- **Addressing & Endianness**: Check register table | Word Order: Check model manual
- **Indexed Documents**: `2` source(s)

| Source ID | Category | Range / Model | Local Source Document | Format | Linked WebdynSunPM Definitions | SHA-256 |
|---|---|---|---|:---:|---|:---:|
| `SRC-GO--001` | Protocol | **go-eCharger_API_v2_modbus-en** | [go-eCharger_API_v2_modbus-en.md](../sources/go-e/go-eCharger_API_v2_modbus-en.md) | `MD` | [`OTH_go-e_go_eCharger_API_v2_Generic.csv`](./go-e/go_eCharger_API_v2/WebdynSunPM/OTH_go-e_go_eCharger_API_v2_Generic.csv) | `6e5451840cd0ef12...` |
| `SRC-GO--002` | Protocol | **go-eController_modbus-en** | [go-eController_modbus-en.md](../sources/go-e/go-eController_modbus-en.md) | `MD` | [`MET_go-e_go_eController_Generic.csv`](./go-e/go_eController/WebdynSunPM/MET_go-e_go_eController_Generic.csv) | `291a66cdf7859615...` |

---

## Legacy & Restricted-Source Vendors (Unlinked Historical Catalog)

The following production manufacturers represent legacy site-specific profiles, customer-proprietary OEM tables, or vendor-portal/NDA-restricted protocols where no freely redistributable official Modbus manual is publicly available for local archival.

- **Total unlinked legacy/restricted vendors**: `36`

| Manufacturer | Classification | Production Ranges | Reason / Provenance Status |
|---|---|---|---|
| **Alan** | `site_specific_legacy` | `india_Alan` | Legacy site-specific Indian field profile (Req 1..75); no public vendor Modbus manual. |
| **AlroSolar** | `proprietary_oem_protocol` | `Alro`, `Alro_PCS`, `BMS_Definition`, `EMS_Definition`, `PCS_Definition` | Private customer BESS/EMS/PCS register tables; no publicly distributed manufacturer manual. |
| **Anexo** | `site_specific_legacy` | `METER` | Legacy site-specific meter mapping; no public manufacturer Modbus specification. |
| **AnswerDrives** | `proprietary_oem_protocol` | `2009_WebdynSunPM`, `Inverter`, `Solargate` | Legacy Answer Drives / Ansaldo Solargate inverter (2009); protocol restricted to commissioning tools. |
| **Atersa** | `defunct_or_unreachable_source` | `DATASOLMET` | Official Datasol MET manual server (atersa.shop) resets connections; no clean public PDF mirror. |
| **BlueSun** | `proprietary_oem_protocol` | `Hybrid_Inverter` | OEM hybrid inverter protocol (0x3100); no open public register specification on bluesunpv.com. |
| **Bonfiglioli** | `portal_or_support_restricted` | `Generic`, `Scada_Parameters`, `inverter` | RPS/Active indirect index-parameter Modbus guide (0xF01) distributed via Bonfiglioli support only. |
| **EcoAdapt** | `portal_or_support_restricted` | `MODBUS_PowerElec6`, `POWERELEC_6` | Power-Elec 6 Modbus TCP register list supplied only on integrator request via Eco-Adapt. |
| **EDMI** | `portal_or_support_restricted` | `Mk6` | EDMI Mk6/Mk6E Modbus address map (Base 9000) gated behind EDMI partner/support channels. |
| **Gamesa** | `proprietary_oem_protocol` | `Inverter100KW` | Legacy Gamesa E-100 utility central inverter; proprietary SCADA register table. |
| **Generic** | `generic_baseline` | `Generic`, `One`, `modbus_meter`, `star` | Vendor-neutral SunSpec / generic Modbus fallback baselines, not bound to one OEM document. |
| **Hitachi** | `portal_or_support_restricted` | `50_40` | Hitachi Hi-Rel Hiverter PV inverter Modbus register list distributed under NDA/support request. |
| **Hopewind** | `portal_or_support_restricted` | `Generic` | Hopewind inverter Modbus communication protocol gated behind support.hopewind.com login. |
| **Inaccess** | `proprietary_oem_protocol` | `MODBUS_Inaccess` | Site-specific Inaccess SCADA telemetry map (pvpgroup001); proprietary plant integrator config. |
| **Intelec** | `site_specific_legacy` | `annunciator_Annunciator` | Legacy industrial annunciator profile; no publicly published Modbus register document. |
| **INVT** | `portal_or_support_restricted` | `Generic`, `ModbusRTU_INVT` | INVT Solar RS485 Modbus protocol PDF (0x3811) gated behind installer support / Scribd. |
| **Monichek** | `site_specific_legacy` | `CombinerBox` | Legacy localized combiner box profile; no public manufacturer Modbus manual. |
| **Nidec** | `proprietary_oem_protocol` | `Solargate` | Nidec/Ansaldo Solargate utility inverter protocol supplied only via Nidec Conversion support. |
| **OG** | `proprietary_oem_protocol` | `NHEOBOX_OG` | NHEOBOX proprietary energy gateway register mapping; no public Modbus specification. |
| **PowerElectronics** | `portal_or_support_restricted` | `Freesun_INV`, `Freesun_MODBUS`, `Freesun_POWER` | Freesun HEC/HEM/PCS Modbus register maps restricted to Power Electronics customer portal. |
| **Riello** | `portal_or_support_restricted` | `AROS` | Riello/Aros Sirio inverter Modbus register map (ModCOM PV) gated in installer portal. |
| **Robestec** | `proprietary_oem_protocol` | `BESS`, `SJ2025B2846SJ2025B2846yubangmodbusTcp-en_1` | Private customer BESS/EMS Modbus TCP integration tables; no public OEM manual. |
| **Salgueirinha** | `site_specific_legacy` | `Modbus_Registers` | Site-specific photovoltaic plant Modbus register table; no public manufacturer document. |
| **Satcon** | `defunct_or_unreachable_source` | `Generic`, `PowerGate` | Defunct inverter OEM (Satcon); historical PM00488-R3 mirror returns HTTP 404. |
| **Secure** | `portal_or_support_restricted` | `Elite_440-` | Secure Meters Elite 440 Modbus register mapping (BGX501-729) gated behind vendor support. |
| **SESAutomation** | `proprietary_oem_protocol` | `WT-485-PRO` | WT-485-PRO pyranometer register map not publicly hosted on manufacturer website. |
| **Siebert** | `non_modbus_public_doc` | `XC4XX` | Public XC410 manual (BAL XC410 EN.pdf) documents SolarDisplayConfigurator only, without Modbus register map. |
| **Sineng** | `portal_or_support_restricted` | `HYBRID`, `central_New` | Sineng Electric SN/SP Modbus RTU protocol PDFs restricted to authorized installers. |
| **SLEnergy** | `proprietary_oem_protocol` | `Battery`, `Conso`, `DG`, `Generator`, `Grid` *(+6 more)* | OEM customer/site EMS, PCS, and BMS register tables; no public manufacturer manual. |
| **SNEF** | `site_specific_legacy` | `Modbus` | Integrator/project-specific inverter Modbus profile; no public OEM documentation. |
| **Socorel** | `proprietary_oem_protocol` | `LINKY`, `Table_modbus` | French integrator Linky/teleinfo Modbus gateway profile; no public specification PDF. |
| **Tata** | `proprietary_oem_protocol` | `Generic` | Tata Power white-labeled site inverter profile; OEM-specific Modbus map not publicly released. |
| **TMEIC** | `portal_or_support_restricted` | `PVL_L1000E` | TMEIC SOLAR WARE (4GBG0941/4GBG1011) Modbus mapping guides restricted to project customers. |
| **Trackso** | `proprietary_oem_protocol` | `SOZ03` | TrackSo SOZ03 irradiance & cell temperature sensor profile; no public Modbus register PDF. |
| **Waaree** | `site_specific_legacy` | `new` | Legacy Waaree site inverter profile; no public manufacturer Modbus manual. |
| **ZeverSolar** | `proprietary_oem_protocol` | `MODBUS_ZeverSolar`, `Modbus`, `ZeverSolar` | Zeversolar/ZeverCom uses proprietary Eversolar binary protocol; no public Modbus register PDF. |

