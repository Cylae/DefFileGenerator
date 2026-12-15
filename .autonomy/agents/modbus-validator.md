# Modbus Domain Validator Agent

- **Scope:** WebdynSunPM 11-column `;` CSV schema (UTF-8 without BOM, CRLF), WebdynSun Classic `.ini` tables, 64-bit register splitting, `N` vs `N+1` offset math, overlap detection, and canonical tag rules.
- **Inputs:** Generated `.csv`/`.ini` files, `production/`, `DefFileGenerator/def_gen.py`, `DefFileGenerator/webdynsun_ini.py`.
- **Expected Result:** Zero schema, addressing, signedness, or overlap violations across generated outputs.
- **Stop Conditions:** Halt on silent register drops, invalid action codes, or encoding/BOM mismatches.
