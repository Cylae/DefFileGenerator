# Diagnostics, quarantine and root-cause analysis

```mermaid
flowchart TD
    A[Capture commit, digests, config and streams] --> B[Reduce to failing case plus passing control]
    B --> C[Bisect immutable stage boundaries]
    C --> D{First violated invariant}
    D --> E[Quarantine affected profile; no partial publication]
    E --> F[Sweep sibling paths and failing test]
    F --> G[Minimal repair and independent rerun]
    G --> H{Exact bytes and semantics preserved?}
    H -->|no| C
    H -->|yes| I[Sign-off and invalidate dependent approvals]
```

| Handoff | From | To | Required evidence |
|---|---|---|---|
| Incident capture | CLI, web, GUI, discovery, vendor or lab | Triage owner | Correlation ID, exit code, input digests, sanitized invocation, separate stdout/stderr |
| Stage isolation | Triage owner | Boundary owner | Minimal reproducer, control case, first violated invariant |
| Quarantine | Boundary owner | Research workflow | Affected identity, competing facts, required clarification |
| Verified repair | Owner | Independent reviewer | Failing-before/passing-after proof, sibling sweep, byte/semantic diff |

## Observable contract

The existing conversion commands accept `--diagnostics PATH`. The dispatcher in [parser.py](../../DefFileGenerator/cli/parser.py) writes a JSON object with `success` and `events`. **Implementation status:** the versioned publication contract below is an acceptance target; existing commands can have fewer fields. [The error catalog](../../DefFileGenerator/error_codes.py) and its [generated table](../../docs/error-codes.md) own established code meanings. Keep legacy codes and line references stable. Use one event source for text, JSON and API presentations.

The publication contract uses a UTF-8 JSON object containing `version` (integer 1), `correlation_id` (bounded ASCII string), `success` (boolean), `events` (ordered array) and `counts` (nonnegative integers for candidates, approved parents, excluded, quarantined, PM rows and Classic variables). Use an opaque ID per invocation, propagate it to child jobs, and give events a positive sequence number unique within the invocation. Keep IDs, elapsed time, operator and local paths out of reproducible outputs. Reject non-finite numbers and duplicate JSON keys.

| Event field | Meaning |
|---|---|
| `sequence`, `stage` | Occurrence order and one of `source`, `extract`, `normalize`, `validate`, `serialize`, `verify`, `publish` |
| `severity`, `code`, `field` | Stable severity, uppercase machine identifier, offending field or null |
| `message`, `remediation` | Bounded English description and concrete corrective action. Keep raw quotes in the restricted evidence record |
| `file`, `sha256`, `revision` | Repository-relative logical name, lowercase digest and revision of the actual bytes consumed |
| `page`, `sheet`, `table`, `row`, `locator` | Same coordinates as [the evidence record](documentation-research-workflow.md). Physical indices start at one. Use null when unavailable |
| `line`, `target` | One-based output line and target name when known. A legacy line 0 denotes no physical location |
| `fc`, `address`, `span`, `bit`, `related` | Integer function code, zero-based PDU start, occupied width, optional bit offset and conflicting candidate identity. Never put a guessed conversion here |
| `disposition` | One of `approved`, `excluded`, `quarantined` or null for a job-level event |

Use `DEBUG` for opt-in stage traces, `INFO` for progress and confirmed exclusions, `WARNING` for reviewed non-lossy differences, `ERROR` for a blocking defect and `FATAL` for an unsafe or incomplete run. Critical and High describe incident impact, independently of these log levels. Incorrect addresses, omitted required points, uncontrolled writes and false success block publication regardless of score or log level.

Map every catalogued machine code to one stable `ERROR_CODE_CATALOG` entry, severity and disposition. Audit-only codes from `semantics/auditor.py` (`READ_ERROR`, `ENCODING_ERROR`, `LEGACY_TAG`, `DUPLICATE_ROW`, `VALID_BITFIELD_VIEW`) retain their established meanings outside the catalog:

| Failure class | Catalog codes | Event severity | Disposition | Exit |
|---|---|---|---|---|
| Missing input or I/O fault | `FILE_NOT_FOUND`, `IO_ERROR`, `INI_IO_ERROR`, `READ_ERROR` | `ERROR` | `quarantined` | 1 |
| Header, row, type, address, coefficient or action violation | `INVALID_HEADER`, `INVALID_INFO1`, `INVALID_ADDRESS`, `EMPTY_TYPE`, `INVALID_TYPE`, `INVALID_COEF`, `INVALID_OFFSET`, `INVALID_ACTION`, `INI_VARIABLE_INVALID`, `INI_REQUEST_BOUNDS`, `INI_SCHEMA_INVALID` | `ERROR` | `quarantined` | 1 |
| Encoding or line-ending violation | `PILLAR_UTF8_BOM`, `PILLAR_INVALID_UTF8`, `PILLAR_CRLF_REQUIRED`, `INI_UTF8_BOM`, `INI_CRLF_REQUIRED`, `ENCODING_ERROR` | `ERROR` | `quarantined` | 1 |
| Reviewed overlap or legacy tag | `ADDRESS_OVERLAP`, `LEGACY_TAG` (`WARNING` unless `strict_overlap=True`) | `WARNING` | `approved` only with recorded evidence, else `quarantined` | 0 or 1 |
| Zero gain or unrecognized register type | `ZERO_COEF_A`, `UNKNOWN_REGISTER_TYPE` | `WARNING` | `quarantined` for strict paired approval | 1 |
| Duplicate tag, skipped OCR or live-read violation | `DUPLICATE_TAG`, `E_PDF_SCANNED_OCR_REQUIRED`, `E_LIVE_READ_ONLY_VIOLATION`, `E_RTU_DEPENDENCY_MISSING` | `ERROR` | `quarantined` | 1 |
| Invalid usage or user interruption | No event code required | `FATAL` | No disposition | 2, 130 or 143 |

Never invent an unregistered `code` in a new validator; add the spec to [error_codes.py](../../DefFileGenerator/error_codes.py) and regenerate [docs/error-codes.md](../../docs/error-codes.md) in the same change. `tests/test_error_codes.py` enforces catalog parity for all `ValidationIssue` codes emitted by `def_gen.py` and `core/*.py`.

Human mode prints the requested result to stdout. Send diagnostics to stderr, for example `ERROR ADDRESS_OVERLAP map.csv row 7 FC03 [12,14) conflicts with row 6. Check the source width.` In machine mode keep stdout to one result object and diagnostics in the requested file or on stderr. No progress bars, tracebacks, secrets, signed URLs, cookie headers, personal paths, control sequences or raw OCR in either stream. Escape controls before formatting and truncate displayed user text. Bound event storage by count and bytes. Exhaustion produces a blocking overflow event with a dropped count. Never truncate the decision ledger silently.

Use exit 0 only for completed work, 1 for failed conversion, verification or I/O, 2 for invalid usage and 130 for an interrupted CLI. For graceful termination on platforms supporting SIGTERM use 143 and report hard termination separately from an orderly shutdown. Never infer success from the existence of an old file. A rejected diagnostic destination must not replace the input. A failure writing requested evidence makes the run unsuccessful.

## Quarantine decision

| Earliest failure | Disposition and repair |
|---|---|
| Identity, revision, hash, permission, transport, type or resource budget | Stop before parsing. Reacquire from the exact authorized source, check digest and update the reviewed revision separately |
| Unreadable structure, truncation, duplicate keys, uncertain OCR | Retain coordinates, quarantine the document or dependent table and request deterministic evidence or explicit field review |
| Missing base, ambiguous FC, type, scale or conflicting vendor notes | Keep candidates separate, resolve against the exact firmware or quarantine the affected dependency group |
| Overlap, invalid access, span overflow, unsupported byte order | Identify both rows and document the expected wire layout. Block the complete requested output set |
| Reserved gap or documented unimplemented point | Exclude with a reason and evidence. Preserve its physical extent when computing subsequent addresses |
| Invalid emitted grammar, lost association, partial write or failed verification | Refuse success. Preserve the previous approved generation and the separate failure record |

Quarantine is a decision, not a path to publish the other rows. A paired release requires zero quarantined candidates, nonempty approved parents, all exclusions explained, and one disposition per candidate. Split children count only in emitted rows. If there are N approved parents and K split parents, expect N + K rows and variables for a one-to-one paired profile. Confirm the identities and extents too. Count equality alone cannot catch a swapped pair. An explicitly requested diagnostic preview remains ineligible for deployment.

Never accept a higher confidence score, a renamed source, a duplicate removed by order, an automatically inferred offset or a fixed default exponent as a repair. Retain the immutable evidence, corrected field, rationale, reviewer and new revision. Replay downstream stages from the earliest changed input. Invalidate cached authorizations when source, target or settings change.

## Triage procedure

1. **Capture** the commit and dirty status, interpreter, lock digest, platform, invocation with secrets removed, input digests, effective configuration, time budget, exit code, separate stdout and stderr, generated hashes and diagnostic object. Save failure evidence outside approved outputs.
2. **Reduce** to the smallest independent reproducer and a passing control. Keep the same encoding, line endings, address basis and model length. For a merged table keep the defining header, footnote and first failing row. For concurrent work retain the order of rename, cancellation and verification.
3. **Bisect stages**, comparing immutable boundaries in order. Check raw bytes against the archive. Check extracted candidates against original coordinates. Check canonical facts against independent base, span, scale and endian calculations. Compare preflight collisions and dispositions. Decode target bytes independently and trace each row to a parent. Check publication separately from rendering.
4. **Identify the first violated invariant**. A schema-valid empty result can originate in a swallowed parser failure. A split diagnostic can survive after fallback discarded the corresponding variables. Record the first lost fact, the owner and every caller that can observe false success.
5. **Sweep siblings**. Search by data shape and behavior, including action defaults, `split_64bit=False`, skip handling, numeric coercion, `errors="ignore"`, path construction and file replacement in CLI, web, GUI, discovery, vendor and SunSpec flows. Review matching tests before editing.
6. **Prove the repair**. Add the failing case in the owning suite. Run it before and after the smallest complete change. Independently decode emitted requests and assert the unchanged previous bytes on failure. Rerun generated boundary cases, the full fixture differential, package and [release gates](development-workflow.md). Record the independent reviewer's exact rerun and verdict.

## Reproduction examples

From a full checkout choose a fresh writable output directory. This exercises the existing compatibility CLI and captures separate evidence.

```sh
python -m DefFileGenerator.main compile tests/fixtures/chint_dtsu666_sample.json --manufacturer CHINT --model DTSU666 --category Meter -o scratch/triage/meter.csv --emit-ini scratch/triage/meter.ini --diagnostics scratch/triage/events.json
python -m pytest -q -p no:cacheprovider tests/test_definition_compiler.py tests/test_independent_oracle.py
```

For a loss-of-data control take one read-only U64 at FC03 address 20. Require a dedicated Classic request covering 20 through 23 and variables at positions 1 and 3. Add a row requiring an unsupported Classic representation. Either both rows are proven representable or the whole operation must fail with no new approved files. Compare actual parsed variables with the declared splits. For persistence faults inject failure before replacement, race two writers, cancel before commit, and inspect the previous generation, lock state, temp files and reported outcome. Stop all queued publication on failure. After a successful commit never retry an external action merely because later reporting failed.

## Diagnostic tools

Use [error codes](../error-codes.md) for CLI failures. For gateway discrepancies compare the CSV pillar report, Classic validator and the loopback result. Run fault injection only against the isolated simulator. Preserve the failing case, the matching control and any sibling paths affected by the same defect.

Record each command, exit code and candidate. Use `EXECUTED_PASS` or `EXECUTED_FAIL` for observed results. Distinguish `EXTERNALLY_BLOCKED`, `NOT_TESTED` and `NOT_AVAILABLE` from successful checks.

## OPEN-S2 study items

- Unify correlation-id + JSON logging across CLI, web, and GUI workers.
- Machine-readable quarantine manifest format next to generated outputs.
- Automatic sibling-sweep checklist in PR template.
