# Parser Pipeline Agent

## Scope & Owned Paths

- **Canonical ID**: `parser-pipeline` (legacy alias: `parser`)
- **Mandate**: Extraction from PDF, XLSX/XLSM, XLS, CSV, XML (`defusedxml`), and JSON manuals into normalized register dictionaries.
- **Owned Paths**: `DefFileGenerator/extractor.py`, `DefFileGenerator/excel_modbus_extractor.py`, `DefFileGenerator/pdf_parser.py`, `DefFileGenerator/batch_parser.py`, `DefFileGenerator/discovery/document_extractor.py`, `DefFileGenerator/discovery/register_normalizer.py`, `DefFileGenerator/def_gen.py`.

## Builder Deliverables

- Deterministic extraction and register normalization with explicit bounds and structured diagnostics.
- Safe handling of mixed encodings (`UTF-8`, `UTF-8-SIG`, `CP1252`, `Latin-1`), non-finite numbers, and multi-row headers.
- Targeted regression tests in `tests/test_extractor.py` and `tests/test_manual_corpus.py`.

## Paired Challenger & Attack Surface

- **Default Paired Challenger**: `adversarial-qa`
- **Attack Surface**: Zip bombs/expanded Excel sheets, XXE/Billion Laughs XML payloads, malformed BOM Unicode, truncated PDFs, `NaN`/`Infinity` factors, and silent register bank collisions.

## Mandatory Challenge Rubric

1. **Input & Boundary Gatekeeping**: Reject non-finite `Gain`/`Offset`, zero divisors, malformed BOM streams, and invalid workbook dimensions.
2. **Identity & Path Containment**: Reject path escapes and preserve input/output identity under symlinks and hardlinks.
3. **Protocol, Numeric & Encoding Precision**: Preserve sub-micro nonzero coefficients, hex/decimal address parsing, and `32 bit FP` / `ASCII` type normalization.
4. **Honest Outcomes & Side-Effect Isolation**: Never silently drop malformed tables or overwrite prior outputs on extraction failure.
5. **Resource Bounds & Concurrency/Atomicity**: Enforce 128 MiB workbook decompression cap, 64 MiB member cap, 2M cell limit, 10,000 PDF page limit, and 1–32 batch worker bounds.
6. **Packaging, Docs & Regression Falsifiability**: Prove every fix with a hostile reproducer test in `tests/test_extractor.py` or `tests/test_manual_corpus.py`.

## Veto & Escalation Rules

- `adversarial-qa` vetoes any silent coercion, uncaught parser exception, or unbounded memory expansion with a deterministic hostile fixture reproducer.
- After `retries >= 3` on the same root cause, `gatekeeper_main.py` escalates `owner_agent` to `"architecture"` (`architect`) for an ADR in `docs/adr/`.

## Verification Commands

- `python -m pytest -p no:cacheprovider -q tests/test_extractor.py tests/test_manual_corpus.py tests/test_batch_cli.py`
- `python -m mypy --no-incremental --cache-dir "$env:TEMP/mypy_cache" DefFileGenerator/extractor.py DefFileGenerator/batch_parser.py DefFileGenerator/pdf_parser.py DefFileGenerator/discovery/register_normalizer.py`
