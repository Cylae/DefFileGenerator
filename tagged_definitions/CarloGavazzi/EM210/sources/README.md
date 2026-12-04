# CarloGavazzi - EM210 Sources

Source documentation and traceability manifest for **CarloGavazzi / EM210**.

## Source-to-Definition Mapping

| Source Document | Size (bytes) | SHA-256 | Generated WebdynSunPM (`.csv`) | Generated WebdynSun (`.ini`) |
|---|---:|---|---|---|
| `em210-modbus-table.pdf` | 157262 | `3d7f9d45fc7da0c998bae63d0d8d5c200de685b7f512341be494fc9d582ca813` | `WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv` | `WebdynSun/MET_CarloGavazzi_EM210_Generic.ini` |
| `EM210_MV - CP Ver.1 Rev.4 - 20220826.pdf` | 442853 | `440574a1ede6e4a839c1edad352947a08b2e7752da0f9f67f84e84e11b5f59e6` | `WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv` | `WebdynSun/MET_CarloGavazzi_EM210_Generic.ini` |

## File Versioning (`VERSIONS.json`)

| File | Target | Version | Registers / Vars | SHA-256 |
|---|---|---|---:|---|
| `WebdynSun/MET_CarloGavazzi_EM210_Generic.ini` | `WebdynSun` | `v1.0.1` | 115 | `fe251e48e1068232` |
| `WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv` | `WebdynSunPM` | `v1.0.1` | 115 | `66475d557c65fc65` |

## Generated Definition Files

- **WebdynSunPM (`.csv`)**: `WebdynSunPM/MET_CarloGavazzi_EM210_Generic.csv`
- **WebdynSun (`.ini`)**: `WebdynSun/MET_CarloGavazzi_EM210_Generic.ini`

## Source Documents

| File | Size (bytes) | SHA-256 |
|---|---:|---|
| `em210-modbus-table.pdf` | 157262 | `3d7f9d45fc7da0c998bae63d0d8d5c200de685b7f512341be494fc9d582ca813` |
| `EM210_MV - CP Ver.1 Rev.4 - 20220826.pdf` | 442853 | `440574a1ede6e4a839c1edad352947a08b2e7752da0f9f67f84e84e11b5f59e6` |

## Protocol evidence

The manufacturer EM210 communication protocol, Rev. 4, page 3, describes function 03 as a read alternative for the same values exposed by function 04. This profile retains the production function 03 representation. The prior mirror repeated all 115 addresses with function 04 and U16, including 89 rows with a different value type. Both target files now match the production EM210 profile.
