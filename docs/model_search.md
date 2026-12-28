# Additional manufacturer register maps

Page references use the physical PDF page. Hashes cover the archived originals.

- [EE800](https://www.epluse.com/fileadmin/data/product/ee800/BA_EE800_e.pdf), page 4. Local file `sources/EE_Elektronik/EE800.pdf`, SHA-256 `1ffe80dbe58328a96bd5aa38be66a6eecbc874418fae06719f675a25668835f9`.
- [EE160](https://www.epluse.com/fileadmin/data/product/ee160/BA_EE160.pdf), page 18. Local file `sources/EE_Elektronik/EE160.pdf`, SHA-256 `236f2b624b3801f0275f81cbfe3e9b6d067c784f6db80c4f8dd1e66cc2d32adb`.
- [EE310](https://www.epluse.com/fileadmin/data/product/ee310/BA_EE310_e.pdf), page 28. Local file `sources/EE_Elektronik/EE310.pdf`, SHA-256 `b8257afd6c256aa01237d82bae8eb5f116b6d2cda045e94631075c32d034456f`.
- [EE650](https://www.epluse.com/fileadmin/data/product/ee650/BA_EE650_e.pdf), page 15. Local file `sources/EE_Elektronik/EE650.pdf`, SHA-256 `1f4dae9612c0bc6f365c90bbe327130806b362b95ba16741c6a745c599d82edd`.
- [EE872](https://www.epluse.com/fileadmin/data/product/ee872/BA_EE872_e.pdf), page 12. Local file `sources/EE_Elektronik/EE872.pdf`, SHA-256 `f1215f57a1985e6a623abcab5a2bedffbf58d1d8e889e171192a92ef1fef7688`.
- [EE071](https://www.epluse.com/fileadmin/data/product/ee071/BA_EE071_e.pdf), page 2. Local file `sources/EE_Elektronik/EE071.pdf`, SHA-256 `5c17a0210784f1f8eada1f0c81b181b5f0deaf4122c5b0224bcafb9a993c02de`.
- [Modbus_RTU_DC_Monitor](https://docs.waveshare.com/RS232-RS485-CAN-DALI2/Modbus_RTU_DC_Monitor/Development-Protocol), protocol table. Local file `sources/Waveshare/Modbus_RTU_DC_Monitor.html`, SHA-256 `8da7419ffdeb6cbac9030438219e69146e99f89d41a0e3682bacf0fc22945896`.
- [Modbus_RTU_Module_A](https://docs.waveshare.com/Modbus_RTU_Module_A/Development-Protocol), protocol table. Local file `sources/Waveshare/Modbus_RTU_Module_A.html`, SHA-256 `c35470c2255ed1d6b815a3811d6db55a09c74003846913ef0a09d5cc7d4c183f`.
- [Modbus_RTU_PWM_Input_8CH](https://docs.waveshare.com/Modbus_RTU_PWM_Input_8CH/Development-Protocol), protocol table. Local file `sources/Waveshare/Modbus_RTU_PWM_Input_8CH.html`, SHA-256 `da2f30881b3064bb35e70319fdd5d172e55064e8a02ad35f4acc3dbbd8ea85a8`.
- [Modbus_RTU_Analog_Output_8CH](https://www.waveshare.com/wiki/Modbus_RTU_Analog_Output_8CH), protocol table. Local file `sources/Waveshare/Modbus_RTU_Analog_Output_8CH.html`, SHA-256 `6365fe1572f410010e46bfb417e632d3f2ce7bbad88af08320f89945750f6016`.

## Qualification notes

Read-only FC03 profiles use the zero-based hexadecimal address column, converted to decimal. For metric devices only, EE160 table 5 maps signed temperature and relative humidity at 300 and 301 with gain 0.01. EE650 table 6 maps signed temperature and air velocity at 4001 and 4020 with gain 0.01. EE872 table 5 maps signed average and raw CO2 at 4030 and 4031 with gain 1. Its extended profile requires a metric M13 probe with heating disabled. It adds temperature, humidity and dew point at 4001, 4010 and 4052 with gain 0.01 and pressure at 4100 with gain 0.1.

EE160 table 6 shows CDAB order for floating point temperature. This corresponds to F32_W in SunPM and type 8 in Classic. The EE071 p. 2 example contains conflicting CRC values. EE310 p. 28 lists inconsistent decimal and hexadecimal addresses for ice bulb temperature. Verify those points with the manufacturer. The other documents are register sources only. No physical device testing was performed.
