# IMT irradiance sensors, firmware 2.03

Match the serial prefix before importing a definition. These files use read-only FC04 and zero-based addresses. The measurement table on page 1 and active registers on page 5 of the [January 2026 instruction sheet](https://imt-technology.com/fileadmin/docs/en/products/Si-RS485_Modbus_SPEC_EN.pdf) apply. Page 2 lists compatibility registers that are deliberately excluded. Unsupported optional channels can return zero.

The 2T and T-Tm models share a Classic mapping. See the [index](definitions.index.json) for file and source hashes.

| Serial prefix | Model | Active addresses | WebdynSunPM | WebdynSun |
|---|---|---|---|---|
| 485-1 | Si-RS485TC-T-MB | 0, 7 | [CSV](SEN_IMT_Si_RS485TC_T_MB_Generic.csv) | [INI](SEN_IMT_Si_RS485TC_T_MB_Generic.ini) |
| 485-2 | Si-RS485TC-2T-MB | 0, 7, 8 | [CSV](SEN_IMT_Si_RS485TC_2T_MB_Generic.csv) | [INI](SEN_IMT_Si_RS485TC_2T_MB_Generic.ini) |
| 485-3 | Si-RS485TC-2T-v-MB | 0, 3, 7, 8 | [CSV](SEN_IMT_Si_RS485TC_2T_v_MB_Generic.csv) | [INI](SEN_IMT_Si_RS485TC_2T_v_MB_Generic.ini) |
| 485-4 | Si-RS485TC-T-Tm-MB | 0, 7, 8 | [CSV](SEN_IMT_Si_RS485TC_T_Tm_MB_Generic.csv) | [INI](SEN_IMT_Si_RS485TC_2T_MB_Generic.ini) |
| 485-5 | Si-RS485TC-3T-MB | 0, 7, 8, 9 | [CSV](SEN_IMT_Si_RS485TC_3T_MB_Generic.csv) | [INI](SEN_IMT_Si_RS485TC_3T_MB_Generic.ini) |
