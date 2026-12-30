# Technical Documentation Research & Sourcing Mechanics

**Stage:** 1. **Authority:** [`MANDATE.md`](../../MANDATE.md), [`docs/new_sources.md`](../new_sources.md), [`sources/README.md`](../../sources/README.md), `sources/MANIFEST.json`, standing **read-only share** rule.

## 1. Purpose

Repeatable workflow to discover, retrieve, verify, classify, archive, and audit vendor/gateway documentation that feeds definition generation — without inventing registers and without writing outside this repository.

## 2. Source authority hierarchy (strict)

Highest → lowest authority for register facts:

1. **Official manufacturer** datasheet / Modbus register map / firmware communication protocol for the exact model family.
2. **Official SunSpec / Modbus / Webdyn** specifications and PICS for the claimed model IDs.
3. **Verified gateway golden file** already certified in `production/` *when* tied to (1) or (2) via `VERSIONS.json` / README provenance.
4. **Third-party mirror / community** post or support R&D CSV (`DEF_PM_R&D`, Equipementiers defs).
5. **Heuristic / unverified** (OCR guess, fuzzy match only).

**Rules:**

- Never promote (4) or (5) to `production/` without regenerating through DefFileGenerator against (1)/(2).
- Support/Equipementiers libraries are **read-only datasets** for cross-check, not blind-import sources.
- `\\WDN-FILES.WEBDYN.COM\` is **READ-ONLY**. If a share file is needed, list exact `equipementiers_index.csv` `path` values for the owner to fetch into the agent uploads — do not write to the share.

## 3. Discovery workflow

```text
A. Identify device: manufacturer, model/range, gateway target (SunPM vs Classic)
B. Search in-repo first: sources/<Mfg>/, MANIFEST.json, production/*/README_DOC.md
C. If gap: request share paths (Protocoles/*, Equipementiers/<Vendor>/Sources/*)
D. Prefer primary PDF/XLSX/HTML communication tables over secondary summaries
E. Record firmware/protocol version + date from the document title page
```

### In-repo first (owner rule)

Before requesting share PDFs, confirm absence under `sources/`. Example: DIRIS A40, SAJ R5/R6, Kehua SPI100, GoodWe GT already archived — no share fetch required for those.

## 4. Retrieval & safe handling of untrusted files

| Control | Requirement |
|---------|-------------|
| Size limit | Reject or stream-cap oversized downloads; never commit > 25 MiB |
| Type verify | Prefer extension + magic; parsers must tolerate hostile content |
| Timeout | Explicit network/IO timeouts; no indefinite hangs |
| No script exec | Never execute macros/JS from Office/HTML sources |
| Path safety | Canonicalize; block traversal / symlink escape when copying into `sources/` |
| Sandbox | Parse in process with bounded memory; zip bomb / XXE defenses in XML paths |

Store working copies under gitignored `scratch/` or OS temp when experimenting; promote into `sources/` only after hash + MANIFEST update.

## 5. Archive hygiene

1. **One blob per document** under `sources/<Manufacturer>/` (no CRLF/LF duplicates; no copies under `production/` or `tests/`).
2. **SHA-256** of exact archived bytes → `sources/MANIFEST.json`.
3. Tag **version / date / firmware** in MANIFEST metadata and manufacturer `README_DOC.md` when known.
4. **Language detection:** preserve non-English excerpts only inside provenance quotes; normalize generated notes to English (`MANDATE.md` §0).
5. **Duplicate detection:** same hash → single MANIFEST entry; link multiple ranges to one document.
6. **Revision diffing:** when firmware vN vs vN+1 manuals arrive, archive both; document delta in range notes (**OPEN-S2:** automated register diff tool).
7. **Copyright/licensing:** archive for internal generation; do not republish vendor PDFs outside policy.

After any `sources/` change: `python scripts/dev_actions.py refresh-catalog` (or project-equivalent) from a full checkout.

## 6. Provenance schema (register → source)

Every approved register MUST be traceable via IR `SourceFact` (see `DefFileGenerator/core/ir.py`):

| Field | Role |
|-------|------|
| `document_sha256` | Archive identity |
| `document_title` | Human title |
| `source_format` | pdf/xlsx/html/… |
| `page_number` / `sheet_name` / `table_index` / `cell_range` | Locator |
| `raw_address` / `raw_type` / `raw_fc` / `raw_scaling` / `raw_unit` / `raw_access` | Verbatim extraction |
| `raw_text_snippet` | Short quote for audit |
| `extraction_confidence` | 0..1 |
| `is_ocr` | Hostile path flag |
| `needs_review` | Quarantine gate |

Catalog side: `production/<Mfg>/<Range>/VERSIONS.json` stores output hashes + source references; `production/SOURCES.md` / per-mfg `README_DOC.md` link manuals.

## 7. Classification taxonomy

| Class | Examples |
|-------|----------|
| Protocol map | Modbus register tables, Digiware HTML CMT |
| SunSpec | Models JSON, PICS workbooks |
| Gateway format | WebdynSunPM / Classic file-format notes (`Protocoles/FileFormat`) |
| Errata / app note | Firmware scaling corrections |
| Support R&D def | Field CSV/INI under Equipementiers — cross-check only |
| Non-map noise | Marketing PDF, install guide without registers |

## 8. Audit loop

1. Spot-check random production rows against MANIFEST-linked manuals.
2. `catalog` / `validate_production` / docs-audit in CI.
3. On discrepancy: prefer official map; fix generator or regenerate; never “edit share.”

## 9. OPEN-S2 items

- Automated MANIFEST completeness vs `production/*/VERSIONS.json` source lists (e.g. Polier MTROGMOD empty sources).
- Fetch batch protocol for owner uploads (size budget &lt;100 MB, path list from index).
- OCR pipeline policy when `.[ocr]` extra present (confidence thresholds).
