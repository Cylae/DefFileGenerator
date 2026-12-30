# Validation Error-Code Catalog

Generated from [`DefFileGenerator/error_codes.py`](../DefFileGenerator/error_codes.py). Do not edit manually; regenerate via `python -m DefFileGenerator.error_codes`.

| Code | Severity | Subsystem | Rule ID | Summary | Remediation |
|---|---|---|---|---|---|
| `ADDRESS_OVERLAP` | `WARNING` | `def_gen` | `MODBUS-003` | Register address span overlaps another row in the same Modbus function code. | Verify whether the overlap is an intentional bit/word view or a duplicate/off-by-one address. |
| `DUPLICATE_TAG` | `ERROR` | `def_gen` | `TAG-001` | A unique single-instance SunPM tag appears more than once in the same file. | Keep unique tags (P_AC, Q_AC, S_AC, P_DC, FREQ, PF, E_TOT, E_DAY, MODEL, SERIAL) on one primary row. |
| `EMPTY_TYPE` | `ERROR` | `def_gen` | `TYPE-001` | Info3 data type column is empty. | Specify a valid Webdyn type (U16, I16, U32, I32, F32, BITS, STR<N>, etc.). |
| `E_LIVE_READ_ONLY_VIOLATION` | `ERROR` | `virtual_lab` | `LIVE-001` | Write operation or mismatched target attempted while live prober is in read-only or target-pinned mode. | Keep allow_writes=False for read-only commissioning, or explicitly opt in with a matching pinned TargetIdentity. |
| `E_PDF_SCANNED_OCR_REQUIRED` | `ERROR` | `extractors` | `OCR-001` | PDF contains no extractable text or vector tables (scanned raster PDF) and OCR is unavailable or disabled. | Install the optional OCR extra ('pip install .[ocr]') and enable OCR extraction, or provide a text-searchable PDF. |
| `E_RTU_DEPENDENCY_MISSING` | `ERROR` | `virtual_lab` | `LIVE-002` | Modbus RTU transport requires the optional 'pyserial' package, which is not installed. | Install pyserial (e.g. 'pip install pyserial') or use Modbus TCP transport. |
| `FILE_NOT_FOUND` | `ERROR` | `def_gen` | `IO-001` | Target definition CSV file does not exist. | Verify the input file path before running validation. |
| `INI_CRLF_REQUIRED` | `ERROR` | `webdynsun_ini` | `INI-003` | Classic .ini file does not use strict CRLF line endings. | Normalize .ini line endings strictly to CRLF (\r\n). |
| `INI_IO_ERROR` | `ERROR` | `webdynsun_ini` | `INI-001` | Companion WebdynSun Classic .ini file could not be read or decoded as UTF-8. | Regenerate the companion .ini via 'deffilegen catalog regenerate-ini'. |
| `INI_REQUEST_BOUNDS` | `ERROR` | `webdynsun_ini` | `INI-005` | Classic .ini request start/count exceeds 0..65535 or 1..125 register limits. | Coalesce requests within 1..125 registers and 0..65535 span. |
| `INI_SCHEMA_INVALID` | `ERROR` | `webdynsun_ini` | `INI-004` | Classic .ini file is missing required Modbus_RequestsTables or Modbus_VariablesTables sections or field counts. | Regenerate with convert_sunpm_csv_to_webdynsun_ini(). |
| `INI_UTF8_BOM` | `ERROR` | `webdynsun_ini` | `INI-002` | Classic .ini file contains prohibited UTF-8 BOM. | Persist .ini as UTF-8 without BOM. |
| `INI_VARIABLE_INVALID` | `ERROR` | `webdynsun_ini` | `INI-006` | Classic .ini variable row has invalid varType, varSigned, varPosition, or varAction. | Use valid WebdynSun Classic variable types (1..10), signedness (1..2), and actions (0,1,2,4,8). |
| `INVALID_ACTION` | `ERROR` | `def_gen` | `ACTION-001` | Action code (col 11) is outside allowed WebdynSunPM action codes. | Use valid WebdynSunPM action codes (0, 1, 2, 4, 6, 7, 8, 9, 10; 0..12 in production). |
| `INVALID_ADDRESS` | `ERROR` | `def_gen` | `MODBUS-002` | Info2 address is empty, non-decimal, out of 0..65535 bounds, or overflows with register width. | Normalize to 0..65535 decimal (or valid compound <addr>_<len> / <addr>_<bit>_<len>). |
| `INVALID_COEF` | `ERROR` | `def_gen` | `MATH-001` | CoefA scaling multiplier is non-numeric, NaN, or Infinity. | Provide a finite non-zero decimal multiplier in CoefA. |
| `INVALID_HEADER` | `ERROR` | `def_gen` | `SCHEMA-001` | CSV header row is missing, has != 11 columns, or uses a deprecated protocol. | Use 'Modbus;<Category>;<Manufacturer>;<Model>;<ForcedWrite>;;;;;;'. |
| `INVALID_INFO1` | `ERROR` | `def_gen` | `MODBUS-001` | Info1 Modbus function code is not in {1, 2, 3, 4}. | Map register space strictly to FC 1 (Coil), 2 (Discrete), 3 (Holding), or 4 (Input). |
| `INVALID_OFFSET` | `ERROR` | `def_gen` | `MATH-002` | CoefB additive offset is non-numeric, NaN, or Infinity. | Provide a finite decimal offset in CoefB (default 0.000000). |
| `INVALID_TYPE` | `ERROR` | `def_gen` | `TYPE-002` | Info3 data type is not a supported WebdynSunPM type or swap suffix. | Use canonical types (U8/I8/U16/I16/U32/I32/U64/I64/F32/F64 with optional _W/_B/_WB, BITS, STRING, STR<N>, RAW, IP, IPV6, MAC). |
| `IO_ERROR` | `ERROR` | `def_gen` | `IO-002` | Definition CSV could not be read or decoded cleanly. | Check file permissions, encoding (UTF-8 without BOM), and CSV syntax. |
| `PILLAR_COLUMN_COUNT` | `ERROR` | `production_governor` | `PILLAR-006` | Header or data row does not contain exactly 11 semicolon-delimited columns. | Ensure every row has 11 fields and sanitize embedded semicolons. |
| `PILLAR_CRLF_REQUIRED` | `ERROR` | `production_governor` | `PILLAR-004` | File contains bare LF or corrupted double CR (\r\r\n) instead of strict CRLF. | Normalize line endings strictly to CRLF (\r\n). |
| `PILLAR_EMPTY_FILE` | `ERROR` | `production_governor` | `PILLAR-005` | Definition file is empty or contains no register rows. | Generate at least one verified register row. |
| `PILLAR_INDEX_MISMATCH` | `ERROR` | `production_governor` | `PILLAR-007` | Row Index (col 0) is not strictly sequential 1..N. | Re-index rows sequentially from 1 to N. |
| `PILLAR_INVALID_UTF8` | `ERROR` | `production_governor` | `PILLAR-003` | File contains invalid UTF-8 byte sequences. | Convert source text cleanly to UTF-8 without BOM. |
| `PILLAR_NAMING_PATTERN` | `ERROR` | `production_governor` | `PILLAR-001` | Production filename violates <PREFIX>_<Manufacturer>_<Model>.csv naming rules. | Rename to <INV|MET|SEN|BAT|COM|OTH>_<Manufacturer>_<Model>.csv without double underscores or draft suffixes. |
| `PILLAR_PARSE_ERROR` | `ERROR` | `production_governor` | `PILLAR-008` | CSV stream could not be parsed cleanly. | Check quoting, delimiters, and control characters. |
| `PILLAR_UTF8_BOM` | `ERROR` | `production_governor` | `PILLAR-002` | File starts with a prohibited UTF-8 BOM (EF BB BF). | Re-encode strictly as UTF-8 without BOM. |
| `ZERO_COEF_A` | `WARNING` | `def_gen` | `MATH-003` | A zero CoefA hides changes in the measured register. | Check the scaling rule against the source protocol before using the reading. |
