# Debugging, Diagnostics & Traceability Mechanics

**Stage:** 1. **Authority:** [`MANDATE.md`](../../MANDATE.md), [`docs/error-codes.md`](../error-codes.md), [`DefFileGenerator/error_codes.py`](../../DefFileGenerator/error_codes.py), virtual lab / live prober modules.

## 1. Purpose

Specify how failures are observed, correlated, isolated, fixed, and prevented from silently corrupting definition outputs.

## 2. Diagnostic schema

### 2.1 Severity levels

| Level | Use |
|-------|-----|
| `TRACE` | Per-row extraction internals (dev only) |
| `DEBUG` | Stage boundaries, coalescing decisions |
| `INFO` | Successful stage completion, counts |
| `WARNING` | Recoverable anomaly; output may quarantine |
| `ERROR` | Fail-closed for current unit of work |
| `CRITICAL` | Process abort; possible data-loss risk if ignored |

### 2.2 Dual presentation modes

| Mode | Audience | Shape |
|------|----------|-------|
| Human CLI | Operators | Concise text on stderr; exit code ≠ 0 on failure |
| Machine JSON | Automation | One JSON object per event (or NDJSON stream) with stable keys |

**Minimum JSON fields:**

```json
{
  "ts": "ISO-8601",
  "level": "ERROR",
  "correlation_id": "uuid-or-run-id",
  "stage": "extraction|normalize|validate|serialize|catalog",
  "code": "E_EXAMPLE",
  "message": "human-readable English",
  "path": "relative/or/logical/path",
  "locator": {
    "document_sha256": "",
    "page_number": null,
    "sheet_name": null,
    "table_index": null,
    "row_index": null,
    "register": null
  },
  "context": {}
}
```

Correlation IDs must thread CLI → compiler → validators for a single `deffilegen` invocation (**OPEN-S2:** enforce single middleware helper if not universal today).

### 2.3 Locator fidelity

Every extraction/validation error SHOULD attach the richest available `SourceFact` locator (`document_sha256`, page/sheet/table, raw snippet). Catalog failures attach `production/...` relative path + CSV line index.

## 3. Root-cause triage workflow

```text
1. Reproduce minimally
   - Same CLI args, same input bytes, temp output_root
   - Capture exit code + stderr/JSON
2. Isolate failing stage
   - Sourcing (missing/unreadable archive)
   - Extraction (parser/OCR)
   - IR normalization (type/endian/scale)
   - Validation (overlap, tags, pillars)
   - Serialization (EOL/encoding/INI packing)
3. Name the invariant violated (cite domain skill / governor rule)
4. Sweep for siblings (rg across vendors/extractors/tests)
5. Add falsifiable regression (fails before, passes after)
6. Verify fix: unit + targeted integration + pillars if production touched
7. Record evidence in PR / challenge ledger (commands + observed output)
```

### Stage isolation tips

| Symptom | Likely stage | First probe |
|---------|--------------|-------------|
| Wrong addresses vs manual | Extraction / 0 vs 1-base | Diff raw table vs `SourceFact.raw_address` |
| Pillar header protocol error | Serialization / import | Header cell must be `Modbus` |
| Duplicate `MODEL`/`SERIAL` tags | Validation | Unique-tag set in governor |
| INI missing variables | Classic lowering | `webdynsun_ini` skip reasons |
| Flaky live probe | Lab / network | Pin target identity; `allow_writes=False` |

## 4. Quarantine & fail-closed policy

| Input condition | Required behavior |
|-----------------|-------------------|
| Malformed/truncated document | Non-zero exit; no partial production write |
| OCR/low confidence field | `needs_review=true`; exclude from approved catalog publish |
| Conflicting duplicate address | Reject model or drop with ERROR (never silently keep both) |
| Ambiguous scale factor | Quarantine row; do not invent `CoefA` |
| Interrupted write | Preserve last good via temp + `fsync` + atomic replace |

**Forbidden:** success exit after partial catalog mutation; swallowing exceptions; deleting failing tests.

## 5. Pattern sweep mandate

When fixing defect D in module M:

1. Search for the same antipattern (wrong type for STRING, bare LF, deprecated `ModbusRTU` header, etc.).
2. Fix all first-party occurrences or file **OPEN-S2** tickets with paths.
3. Add one regression that encodes the general rule when cheap.

## 6. Tooling map

| Concern | Tool / module |
|---------|----------------|
| Error catalog | `DefFileGenerator/error_codes.py`, `docs/error-codes.md` |
| Pillars | `production_governor.verify_file_pillars` |
| Classic INI | `webdynsun_ini.verify_webdynsun_ini` |
| Hostile manuals | `scripts/generate_hostile_manuals.py`, fuzz tests |
| Live safety | `virtual_lab/live_prober.py` read-only |
| Fault injection | `virtual_lab/fault_injection.py` (`FaultMode`s) |
| Governance evidence | `.autonomy/gatekeeper`, challenge ledger digests |

## 7. Evidence labels (honest reporting)

Use mandate/mission labels in gate reports:

| Label | Meaning |
|-------|---------|
| `EXECUTED_PASS` | Command run; exit 0 on final state |
| `EXECUTED_FAIL` | Command run; non-zero |
| `EXTERNALLY_BLOCKED` | Cannot fix in-repo (e.g. unpublished CVE patch) |
| `NOT_TESTED` / `NOT_AVAILABLE` | Tool/platform absent |

## 8. OPEN-S2 items

- Unify correlation-id + JSON logging across CLI, web, and GUI workers.
- Machine-readable quarantine manifest format next to generated outputs.
- Automatic sibling-sweep checklist in PR template.
