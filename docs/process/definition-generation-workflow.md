# Definition File Generation Mechanics

**Stage:** 1. **Authority:** [`MANDATE.md`](../../MANDATE.md), domain skill [deffilegen-domain-standards](../../.agent/skills/deffilegen-domain-standards/SKILL.md), ADR [`0005`](../adr/0005-canonical-modbus-ir-and-multi-target-compiler.md), `DefFileGenerator/core/ir.py`, `production_governor.py`, `webdynsun_ini.py`.

## 1. Pipeline (normative)

```text
Raw Source Document
  → Untrusted Extraction & Parsing
  → Provenance-Tagged Candidate Rows
  → Canonical Typed IR (v3)
  → Formal Domain Validation & Conflict Engine
  → Deterministic Target Serializers (WebdynSunPM .csv / WebdynSun .ini / other backends)
  → Output Verification & Audit Manifest
```

```mermaid
flowchart TD
  A[Raw document in sources/] --> B[Extractor adapters]
  B --> C[Candidate rows + SourceFact]
  C --> D[IR v3 IRModel]
  D --> E{Validation / conflicts}
  E -->|fail| Q[Quarantine + diagnostics]
  E -->|pass| F[BackendRegistry]
  F --> G1[webdyn_sunpm CSV]
  F --> G2[webdyn_classic INI]
  F --> G3[other export targets]
  G1 --> H[Pillars + VERSIONS.json]
  G2 --> H
```

Implementation anchors: `extractors/*`, `def_gen.Generator`, `core/ir.py`, `core/compiler.py` (`DefinitionCompiler`), `core/backends/*`, `webdynsun_ini.py`, `production_governor.py`.

### 1.1 Dual implementation paths (handoff contract)

| Path | Entry | When used | IR v3 |
|------|-------|-----------|-------|
| **Legacy / curated** | `def_gen.Generator` (+ manual `production/` edits) | Existing catalog pairs; governor pillar checks | Optional — adapters in ADR-0005 when compiling |
| **Greenfield compile** | `DefinitionCompiler.compile_file()` / `compile_rows()` | New extractions; multi-target export | Required — `SourceFact` → `IRRegister` → backends |
| **Discovery** | `discovery/orchestrator.py` | Offline discover→validate→export | Via `ir_from_canonical_model()` |
| **Vendor shortcut** | `vendors/*` | Known families with checked-in maps | May bypass generic extract; still must pass pillars before `production/` |

**Invariant:** both paths must emit WebdynSunPM CSV / Classic INI that pass the same 5 Pillars and `validate_production.py`. Prefer greenfield+IR for new work. Unifying call sites is **OPEN-S2** (see [baseline-survey.md](baseline-survey.md) §7).

## 2. Extraction stage (untrusted)

- Inputs: PDF, XLSX/CSV, XML/JSON, HTML, DOCX, YAML, SunSpec JSON; optional OCR (`.[ocr]`).
- Treat all bytes as hostile: bounds, timeouts, no XXE, no zip bombs, sanitized strings (no raw `;` / control chars leaking into CSV cells).
- Emit candidates with best-effort `SourceFact` locators; set `needs_review` / low `extraction_confidence` when uncertain.
- **AI/OCR/vision policy:** always untrusted; require schema enforcement, mathematical consistency (scale vs unit), confidence scoring, and human review before production promotion.

## 3. Canonical IR v3

Three layers (ADR-0005):

1. **`SourceFact`** — immutable provenance.
2. **`IRRegister` / `IRModel`** — protocol-normalized Modbus.
3. **`BackendRegistry`** — deterministic lowering.

Critical IR fields (non-exhaustive): address `0..65535`, `read_fc`/`write_fc`, canonical `data_type`, 4-way `endianness` (`ABCD`/`CDAB`/`BADC`/`DCBA`), finite non-zero factor + finite offset, tags, `webdyn_action`, disposition.

Adapters: `ir_from_extracted_rows`, `ir_from_csv_text`, `ir_to_webdyn_rows`, discovery model bridges (watch action-code enum mismatches documented in ADR-0005).

## 4. Domain invariants

### 4.1 Addressing models

| Convention | Handling |
|------------|----------|
| 0-based PDU address | Preferred IR address space `0..65535` |
| 1-based protocol docs | Convert explicitly at extraction; record raw in `SourceFact` |
| Modicon 0xxxx/1xxxx/3xxxx/4xxxx | Map to FC + offset; never store 6-digit PLC as raw SunPM address without conversion |

Document N vs N+1 gateway conventions in range notes; verify against manual (**OPEN-S2:** per-vendor addressing matrix).

### 4.2 Function codes

- Read: FC `1` coil, `2` discrete, `3` holding, `4` input (SunPM `Info1`).
- Writes: only when protocol grants; Action codes distinguish telemetry vs command.
- Classic INI packs contiguous reads ≤ 32 preferred / ≤ 125 hard ceiling (`webdynsun_ini`).

### 4.3 Span, overlap, collision

- `start + reg_count - 1 ≤ 65535`.
- Overlapping decoded registers → conflict engine fail (or explicit bitfield partition).
- Unique physical SunPM tags (`P_AC`, `SERIAL`, …) appear at most once per file.

### 4.4 Data types & endianness

| Family | Notes |
|--------|------|
| U8/I8/U16/I16/U32/I32/U64/I64/F32/F64 | Optional `_W`/`_B`/`_WB` swap suffixes |
| BITS | `addr_startbit_bitlen` |
| STRING / STR&lt;N&gt; / RAW | Length in Info2; STRING uses byte length |
| IP / IPV6 / MAC | Fixed word counts per domain skill |

Endianness must survive IR round-trips (`DCBA` ≠ collapsed `CDAB`).

### 4.5 Scaling & units

- Prefer fixed gains from protocol; SunSpec `sunssf` either applied when constant or exposed as register with `CoefA=1`.
- Finite floats only; reject NaN/Inf at boundaries.
- Normalize units (`degC`, `kWh`, …) via sanitizers; English documentation of meaning.

### 4.6 64-bit splitting (normative)

When target lacks native 64-bit (Classic path / policy `split_64bit`):

- Split `U64`/`I64`/`acc64` into `_HI` / `_LO` 32-bit variables.
- Preserve sign policy and word order; advance addresses by full width.
- Boundary tests required at Stage 3: `0`, `2^32-1`, `2^32`, `2^63-1`, `2^64-1`, signed extremes.
- Classic may emit lossless `# SPLIT64` annotations.

Never silently omit 64-bit fields when the selected profile requires them — either split or fail closed per product policy (**OPEN-S2:** unify omit-vs-split product flag documentation).

## 5. Serialization specs

### 5.1 WebdynSunPM CSV

| Rule | Value |
|------|-------|
| Encoding | UTF-8 **without BOM** |
| EOL | **CRLF** only |
| Delimiter | `;` |
| Columns | 11 |
| Header | `Modbus;<Category>;<Manufacturer>;<Model>;;;;;;;` |
| Index | Strict `1..N` |
| Action | Governor-valid set; CMD_* → write/disabled codes as catalog rules |
| Safety | Neutralize formula injection (`=`, `+`, `-`, `@` prefixes) |
| Order | Deterministic canonical sort as compiler emits |
| Repro | No timestamps/random/locale in file body |

### 5.2 WebdynSun Classic INI

| Rule | Value |
|------|-------|
| Encoding / EOL | UTF-8 no BOM, CRLF |
| Requests table | 10 `;` fields |
| Variables table | 12 `;` fields |
| Coalescing | Prefer ≤32 registers/request |

### 5.3 Other backends

`sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json` — deterministic; schema-validate `ir_json` against `ir_schema_v3.json`.

### 5.4 Atomic persistence

Write temp in target directory → flush/`fsync` → atomic replace. On failure, leave previous good artifact intact.

## 6. Validation & conflict engine

Checks include (pillars + compiler + semantics packs):

1. Encoding / EOL / 11 columns / `Modbus` protocol cell  
2. Sequential index  
3. FC/type/address bounds  
4. Tag uniqueness & metrology guards  
5. Overlap / reserved gaps policy  
6. CMD action codes  
7. Companion INI presence for production pairs  

Fail closed → diagnostics per [debugging-workflow.md](debugging-workflow.md).

## 7. Output verification & audit manifest

After generation:

1. `verify_file_pillars` / `validate_production.py`  
2. Byte-identical second run (same inputs → same SHA-256)  
3. Update `VERSIONS.json` hashes  
4. Optional IR JSON export for audit  
5. Record provenance links in manufacturer README  

## 8. Operator commands (baseline)

```bash
# Editable env
uv sync --frozen --extra dev --extra web
# Quick gates
python scripts/dev_actions.py quick
# Production validation
python scripts/validate_production.py
# Catalog refresh after sources/production changes
python scripts/dev_actions.py refresh-catalog
```

Exact generator CLIs: `deffilegen` / `DefFileGenerator.main` (see README / `--help`) — Stage 4 will freeze flag lists after Stage 3 validation.

## 9. Consistency notes vs support libraries

| Observation | Policy |
|-------------|--------|
| Support header `modbusRTU`/`ModbusTCP` | Deprecated; normalize to `Modbus` |
| Support subset vs full official HTML (DIRIS A40) | Prefer full official extract |
| Field R&D maps vs protocol (Kehua STRING vs F32_W) | Prefer protocol; fix catalog |
| No manufacturer protocol (Schneider stringbox) | Skip / `vendor_watch` |

## 10. OPEN-S2 items

- Unify call sites so IR v3 is mandatory on all greenfield paths (survey §7).
- Published addressing matrix (0/1/Modicon) per major vendor family.
- Single product flag for 64-bit omit vs split across SunPM/Classic.
- Quarantine manifest sidecar schema.
- Benchmark harness inputs for Stage 2 architecture spikes.
- Register-level provenance backfill for `legacy_unlinked` production CSVs.
