# Mars Renewable Energy Delivery Bundle

The Mars Renewable profiles cover the Local Controller and the associated storage, conversion and metering equipment. The range folders hold the target pairs, version ledgers and available source evidence.

| Range | CSV | INI | Registers |
|---|---|---|---:|
| LocalController_AC | [CSV](MarsEnergy/LocalController_AC/WebdynSunPM/INV_MarsEnergy_LocalController_AC_Generic.csv) | [INI](MarsEnergy/LocalController_AC/WebdynSun/INV_MarsEnergy_LocalController_AC_Generic.ini) | 1600 |
| LocalController_AllInOne | [CSV](MarsEnergy/LocalController_AllInOne/WebdynSunPM/OTH_MarsEnergy_LocalController_AllInOne_Generic.csv) | [INI](MarsEnergy/LocalController_AllInOne/WebdynSun/OTH_MarsEnergy_LocalController_AllInOne_Generic.ini) | 14227 |
| LocalController_EMS | [CSV](MarsEnergy/LocalController_EMS/WebdynSunPM/OTH_MarsEnergy_LocalController_EMS_Generic.csv) | [INI](MarsEnergy/LocalController_EMS/WebdynSun/OTH_MarsEnergy_LocalController_EMS_Generic.ini) | 12 |
| LocalController_LC | [CSV](MarsEnergy/LocalController_LC/WebdynSunPM/OTH_MarsEnergy_LocalController_LC_Generic.csv) | [INI](MarsEnergy/LocalController_LC/WebdynSun/OTH_MarsEnergy_LocalController_LC_Generic.ini) | 12284 |
| LocalController_LC_AC | [CSV](MarsEnergy/LocalController_LC_AC/WebdynSunPM/INV_MarsEnergy_LocalController_LC_AC_Generic.csv) | [INI](MarsEnergy/LocalController_LC_AC/WebdynSun/INV_MarsEnergy_LocalController_LC_AC_Generic.ini) | 3400 |
| LocalController_LiquidCooling | [CSV](MarsEnergy/LocalController_LiquidCooling/WebdynSunPM/INV_MarsEnergy_LocalController_LiquidCooling_Generic.csv) | [INI](MarsEnergy/LocalController_LiquidCooling/WebdynSun/INV_MarsEnergy_LocalController_LiquidCooling_Generic.ini) | 1800 |
| LocalController_Meter | [CSV](MarsEnergy/LocalController_Meter/WebdynSunPM/MET_MarsEnergy_LocalController_Meter_Generic.csv) | [INI](MarsEnergy/LocalController_Meter/WebdynSun/MET_MarsEnergy_LocalController_Meter_Generic.ini) | 11 |
| LocalController_PCS_Bank | [CSV](MarsEnergy/LocalController_PCS_Bank/WebdynSunPM/BAT_MarsEnergy_LocalController_PCS_Bank_Generic.csv) | [INI](MarsEnergy/LocalController_PCS_Bank/WebdynSun/BAT_MarsEnergy_LocalController_PCS_Bank_Generic.ini) | 80 |
| LocalController_PV | [CSV](MarsEnergy/LocalController_PV/WebdynSunPM/INV_MarsEnergy_LocalController_PV_Generic.csv) | [INI](MarsEnergy/LocalController_PV/WebdynSun/INV_MarsEnergy_LocalController_PV_Generic.ini) | 49 |
| LocalController_Rack_Cell | [CSV](MarsEnergy/LocalController_Rack_Cell/WebdynSunPM/OTH_MarsEnergy_LocalController_Rack_Cell_Generic.csv) | [INI](MarsEnergy/LocalController_Rack_Cell/WebdynSun/OTH_MarsEnergy_LocalController_Rack_Cell_Generic.ini) | 5030 |
| Legacy_LocalController_V7_EMS_Slave247 | [CSV](MarsEnergy/Legacy_LocalController_V7_EMS_Slave247/WebdynSunPM/MarsLocalController_V7.0_EMS_Slave247.csv) | [INI](MarsEnergy/Legacy_LocalController_V7_EMS_Slave247/WebdynSun/MarsLocalController_V7.0_EMS_Slave247.ini) | 12 |
| Legacy_LocalController_V7_RackCell_SlaveN | [CSV](MarsEnergy/Legacy_LocalController_V7_RackCell_SlaveN/WebdynSunPM/MarsLocalController_V7.0_RackCell_SlaveN.csv) | [INI](MarsEnergy/Legacy_LocalController_V7_RackCell_SlaveN/WebdynSun/MarsLocalController_V7.0_RackCell_SlaveN.ini) | 5030 |
| Legacy_LocalController_V7_Slave1 | [CSV](MarsEnergy/Legacy_LocalController_V7_Slave1/WebdynSunPM/MarsLocalController_V7.0_webdyn.csv) | [INI](MarsEnergy/Legacy_LocalController_V7_Slave1/WebdynSun/MarsLocalController_V7.0_webdyn.ini) | 11704 |

The three `Legacy_LocalController_V7_*` ranges retain the published Local Controller exports. Select the profile using the controller's workbook revision and configured device identity. [Mars definition tests](../DefFileGenerator/tests/test_mars_and_r_and_d_battery.py) · [Directory taxonomy](../docs/DIRECTORY_TAXONOMY.md)
