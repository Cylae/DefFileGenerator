# ADR-0005: Canonical Modbus IR v3 and Multi-Target Compiler

- **Status:** Accepted (2026-12-25)
- **Date:** 2026-12-25
- **Supersedes / Extends:** [ADR-0004: V2 Modular Clean Architecture](0004-v2-modular-clean-architecture.md)

---

## Context

Following the V2 modularization in [ADR-0004](0004-v2-modular-clean-architecture.md), `DefFileGenerator` still operated across three partially decoupled register representations:

1. Raw row dictionaries emitted by [`DefFileGenerator/extractors/`](../../DefFileGenerator/extractors/__init__.py) and normalized inside [`DefFileGenerator/def_gen.py`](../../DefFileGenerator/def_gen.py).
2. The 11-column semicolon CSV compiler pipeline in [`DefFileGenerator/core/compiler.py`](../../DefFileGenerator/core/compiler.py) and Classic `.ini` packing in [`DefFileGenerator/webdynsun_ini.py`](../../DefFileGenerator/webdynsun_ini.py).
3. Discovery's typed Pydantic model [`CanonicalEquipmentModel`](../../DefFileGenerator/discovery/models.py), which exhibited enum and semantic mismatches with WebdynSunPM:
   - `Endianness.MID_LITTLE_ENDIAN` (`DCBA`) risked collapsing into `CDAB` (`_W`) rather than preserving `_WB`.
   - `CanonicalRegisterRecord.action_code` (`1=Alarm, 2=Event, 3=Param, 4=Measurement`) conflicted numerically with WebdynSunPM `Action` (`0=Reserve, 1=Write/Cmd, 2=Periodic, 4=Read/Telemetry, 8=Param, 9=Status/Alarm, 10=Constant`).
   - Webdyn-native types (`U8`, `I8`, `STR<N>`, `RAW`, `IP`, `IPV6`, `MAC`) and bit-slices (`BITS`) lacked a unified, schema-validated IR layer.

Furthermore, operators increasingly need deterministic exports beyond `.csv`/`.ini`: SunSpec PICS JSON, self-contained HTML commissioning datasheets with embedded wiring diagrams, `mbpoll` scripts, Home Assistant `modbus:` YAML, Telegraf `[[inputs.modbus]]` TOML, and schema-validated IR JSON.

---

## Decision

Introduce **Canonical Modbus IR v3** ([`DefFileGenerator/core/ir.py`](../../DefFileGenerator/core/ir.py), schema [`DefFileGenerator/core/ir_schema_v3.json`](../../DefFileGenerator/core/ir_schema_v3.json)) and a pluggable **Multi-Target Lowering Registry** ([`DefFileGenerator/core/backends/`](../../DefFileGenerator/core/backends/__init__.py)) integrated into [`DefinitionCompiler`](../../DefFileGenerator/core/compiler.py) and the `deffilegen compile` / `run` CLI commands:

1. **Strict 3-Layer IR v3 Separation**:
   - **Layer 1 (`SourceFact`)**: Immutable extraction provenance (`document_sha256`, `page_number`, `sheet_name`, `table_index`, `raw_*`, `extraction_confidence`, `is_ocr`, `needs_review`).
   - **Layer 2 (`IRRegister` / `IRModel`)**: Protocol-normalized Modbus model (`0..65535` bounds, `register_space`, `read_fc` / `write_fc`, canonical `data_type`, explicit 4-way `endianness`, finite non-zero `factor`, finite `offset`, `TagAttribution`, `disposition`, and separated `webdyn_action` + `discovery_role`).
   - **Layer 3 (`BackendRegistry`)**: 8 deterministic lowering backends implementing `ExportBackend`:
     - `webdyn_sunpm` (`.csv` 11-column UTF-8 without BOM, CRLF, DDE-sanitized)
     - `webdyn_classic` (`.ini` with gap-tolerant coalescing and lossless `# SPLIT64`)
     - `sunspec_json` (deterministic SunSpec JSON / PICS representation)
     - `commissioning_bundle` (XSS-escaped HTML5 datasheet embedding base64 wiring PNG + `QualityScorecard`, plus optional PDF when `weasyprint` is available)
     - `mbpoll` (`mbpoll` CLI script + Modbus Poll CSV table)
     - `home_assistant` (Home Assistant `modbus:` YAML with write entities strictly gated on writable registers)
     - `telegraf` (valid `[[inputs.modbus]]` TOML)
     - `ir_json` (canonical IR v3 JSON validated against `ir_schema_v3.json`)

2. **Lossless Bidirectional Adapters**:
   - `ir_from_extracted_rows(...)`, `ir_from_csv_text(...)`, `ir_to_webdyn_rows(...)`
   - `ir_from_canonical_model(...)` and `canonical_model_from_ir(...)` implementing exact translation tables for endianness (`ABCD`/`CDAB`/`BADC`/`DCBA` <-> `BE`/`LE`/`MBE`/`MLE`), data types (`I16/I32/I64/F32/F64` <-> `S16/S32/S64/FLOAT32/FLOAT64`, `BITFIELD16/32`), and action semantics (`webdyn_action` <-> `discovery_role` + `action_code`).

```python
from DefFileGenerator.core import BackendRegistry, CompileOptions, DefinitionCompiler

options = CompileOptions(
    manufacturer="SolarLab",
    model="Pro100",
    export_targets=("ir_json", "telegraf", "home_assistant"),
)
result = DefinitionCompiler().compile_rows(
    [{"RegisterType": "3", "Address": "10", "Type": "F32", "Name": "Power", "Unit": "W"}],
    options,
)
assert result.ir_model is not None
assert result.exported_targets["telegraf"].success
```

---

## Consequences

- **100% Backward Compatibility**: Existing callers of `DefFileGenerator.def_gen.Generator`, `run_generator`, `DefinitionCompiler.compile_rows`/`compile_file`, `CompileOptions`, `CompileResult`, and `CanonicalEquipmentModel` continue working unchanged.
- **Packaging Parity**: `DefFileGenerator/core/ir_schema_v3.json` and all modules under `DefFileGenerator/core/backends/` must be included in `pyproject.toml` (`package-data`), `DefFileGenerator.spec`, and wheel verification lists during Phase 1 integration.
- **Single-Source Lowering**: New target formats only need one `ExportBackend` registered in `BackendRegistry` to become available across Python API, `DefinitionCompiler`, and CLI `--target` / `--export-format`.
