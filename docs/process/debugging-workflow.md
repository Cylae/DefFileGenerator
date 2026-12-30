# Diagnostics, quarantine and root-cause analysis

## Observable contract

The existing conversion commands accept `--diagnostics PATH`. The dispatcher in [parser.py](../../DefFileGenerator/cli/parser.py) writes a JSON object with `success` and `events`. Existing commands can have fewer fields than the proposed versioned contract below. [The error catalog](../../DefFileGenerator/error_codes.py) owns established code meanings. Keep legacy codes and line references stable. Use one event source for text, JSON and API presentations.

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
