# Manufacturer register maps reviewed on 2026-12-28

These 16 PDFs cover five manufacturers previously absent from both libraries. PDF pages start at 1. Text extraction confirmed register information at the indicated locations. These are candidates for model-specific validation, with no field test or production approval implied.

| Manufacturer | Archived file | Official source | PDF pages |
|---|---|---|---|
| Comet | [ie-snc-t33_4_11-t73_4_10-09.pdf](../sources/Comet/ie-snc-t33_4_11-t73_4_10-09.pdf) | [PDF](https://www.cometsystem.com/userfiles/dokumenty_menu/48/ie-snc-t33_4_11-t73_4_10-09.pdf) | 9 |
| Comet | [ie-snc-t3419-t73_4_11-11.pdf](../sources/Comet/ie-snc-t3419-t73_4_11-11.pdf) | [PDF](https://www.cometsystem.com/userfiles/dokumenty_menu/48/ie-snc-t3419-t73_4_11-11.pdf) | 9 |
| Comet | [ie-snc-t03_4_10-t5410-07.pdf](../sources/Comet/ie-snc-t03_4_10-t5410-07.pdf) | [PDF](https://www.cometsystem.com/userfiles/dokumenty_menu/48/ie-snc-t03_4_10-t5410-07.pdf) | 8 |
| Comet | [ie-snc-tx5xx.pdf](../sources/Comet/ie-snc-tx5xx.pdf) | [PDF](https://www.cometsystem.com/userfiles/file/manuals-english/transmitters/ie-snc-tx5xx.pdf) | 28-29 |
| ApogeeInstruments | [SP-522-manual.pdf](../sources/ApogeeInstruments/SP-522-manual.pdf) | [PDF](https://www.apogeeinstruments.com/content/SP-522-manual.pdf) | 12-13 |
| CampbellScientific | [metsens-series_interface-guide.pdf](../sources/CampbellScientific/metsens-series_interface-guide.pdf) | [PDF](https://s.campbellsci.com/documents/eu/manuals/metsens-series_interface-guide.pdf) | 23-25 |
| CampbellScientific | [tempvue20-sdi12.pdf](../sources/CampbellScientific/tempvue20-sdi12.pdf) | [PDF](https://s.campbellsci.com/documents/us/manuals/tempvue20-sdi12.pdf) | 25-26 |
| Veris | [e50b1_cx_full_i0d2.pdf](../sources/Veris/e50b1_cx_full_i0d2.pdf) | [PDF](https://www.veris.com/ASSETS/DOCUMENTS/ITEMS/EN/e50b1_cx_full_i0d2.pdf) | 18-19 |
| Veris | [e50b1a_cxa_full_i0g2.pdf](../sources/Veris/e50b1a_cxa_full_i0g2.pdf) | [PDF](https://www.veris.com/ASSETS/DOCUMENTS/ITEMS/EN/e50b1a_cxa_full_i0g2.pdf) | 18-19 |
| Veris | [e50c1a_full_i0e2.pdf](../sources/Veris/e50c1a_full_i0e2.pdf) | [PDF](https://www.veris.com/ASSETS/DOCUMENTS/ITEMS/EN/e50c1a_full_i0e2.pdf) | 16-17 |
| Measurlogic | [Measurlogic-DTS-Modbus-Map-R23D-1.pdf](../sources/Measurlogic/Measurlogic-DTS-Modbus-Map-R23D-1.pdf) | [PDF](https://www.measurlogic.com/wp-content/uploads/2023/10/Measurlogic-DTS-Modbus-Map-R23D-1.pdf) | 4,9-12 |
| Measurlogic | [Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf](../sources/Measurlogic/Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf) | [PDF](https://www.measurlogic.com/wp-content/uploads/2021/02/Measurlogic-DTS-Modbus-Addendum-SunSpec-R22A.pdf) | 4-5 |
| ApogeeInstruments | [SI-5HR-manual.pdf](../sources/ApogeeInstruments/SI-5HR-manual.pdf) | [PDF](https://www.apogeeinstruments.com/content/SI-5HR-manual.pdf) | 14-15 |
| ApogeeInstruments | [SI-500-manual.pdf](../sources/ApogeeInstruments/SI-500-manual.pdf) | [PDF](https://www.apogeeinstruments.com/content/SI-500-manual.pdf) | 14-15 |
| ApogeeInstruments | [SQ-522-manual.pdf](../sources/ApogeeInstruments/SQ-522-manual.pdf) | [PDF](https://www.apogeeinstruments.com/content/SQ-522-manual.pdf) | 14-15 |
| CampbellScientific | [cs241dm.pdf](../sources/CampbellScientific/cs241dm.pdf) | [PDF](https://s.campbellsci.com/documents/us/manuals/cs241dm.pdf) | 21-22 |

Keep the two Measurlogic layouts separate. The SunSpec addendum specifies a one-based start of 50001. COMET temperature at 0x0031 is in tenths. Campbell Scientific MetSENS offsets depend on the exact model.

## Excluded candidates

- [Accuenergy Acuvim-II-Power-Meter-User-Manual.pdf](https://www.accuenergy.com/wp-content/uploads/Acuvim-II-Power-Meter-User-Manual.pdf) - download refused (HTTP 451).
- [Morningstar technical-doc-tristar-modbus-specification-en-1.pdf](https://www.morningstarcorp.com/wp-content/uploads/technical-doc-tristar-modbus-specification-en-1.pdf) - download refused (HTTP 403).
- [Morningstar technical-doc-tristar-mppt-modbus-specification-en-1.pdf](https://www.morningstarcorp.com/wp-content/uploads/technical-doc-tristar-mppt-modbus-specification-en-1.pdf) - download refused (HTTP 403).
- [ContinentalControlSystems Manual_WNC_Modbus.pdf](https://ctlsys.com/wp-content/uploads/site-images/Manual_WNC_Modbus.pdf) - download refused (HTTP 403).
- [ContinentalControlSystems WND-Module-Modbus-Ref-Manual.pdf](https://ctlsys.com/wp-content/uploads/2017/10/WND-Module-Modbus-Ref-Manual.pdf) - download refused (HTTP 403).
- [Veris e30_i0p2.pdf](https://www.veris.com/ASSETS/DOCUMENTS/ITEMS/EN/e30_i0p2.pdf) - installation guide with configuration references only.

## Trial profiles

COMET serial transmitters use FC03. Each manual specifies that the printed register 0x31 is sent as 0x30. Read temperature at 48 and humidity where applicable at 49. Use the Celsius device setting. The scale is 0.1. The profiles cover shared measurements only.

For the Apogee SI-5HR, use FC03 with zero-based addresses 0, 2, 4 and 6. The four floats use ABCD byte order. The temperature unit is intentionally blank pending device confirmation. No writable parameters are included.
