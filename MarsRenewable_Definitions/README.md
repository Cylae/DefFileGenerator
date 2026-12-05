# Mars Renewable Delivery Bundle (MarsRenewable_Definitions/)

Certified MarsEnergy Local Controller V7.0 multi-slave BESS delivery bundle (WebdynSunPM/*.csv, WebdynSun/*.ini, sources/, VERSIONS.json).

Contains **13 definition files** (`WebdynSunPM/*.csv`), **13 `.ini` companions** (`WebdynSun/*.ini`), across **1 manufacturers**.

## Prefix Breakdown

| Prefix | Category | Files | Registers | Active Tags |
|---|---|---:|---:|---:|
| `BAT_` | Battery | 1 | 80 | 32 |
| `COM_` | Logger / Gateway | 0 | 0 | 0 |
| `INV_` | Inverter | 4 | 6,849 | 51 |
| `MET_` | Meter | 1 | 11 | 3 |
| `OTH_` | Other / IO | 7 | 48,299 | 12 |
| `SEN_` | Sensor | 0 | 0 | 0 |

## Manufacturers Inventory

| Manufacturer | Ranges | WebdynSunPM (`.csv`) | WebdynSun (`.ini`) | Registers | Active Tags |
|---|---:|---:|---:|---:|---:|
| [`MarsEnergy`](./MarsEnergy/) | 13 | 13 | 13 | 55,239 | 98 |
