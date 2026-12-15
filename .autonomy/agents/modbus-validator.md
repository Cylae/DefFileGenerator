# Modbus Domain Validator Agent

## Scope & Owned Paths

- **Canonical ID**: `modbus-validator` (legacy aliases: `modbus`, `domain`)
- **Mandate**: WebdynSunPM 11-column `;` CSV schema (UTF-8 without BOM, CRLF), WebdynSun Classic `.ini` tables, 64-bit register splitting, `N` vs `N+1` offset math, overlap detection, SunSpec gating/slicing, and canonical SunPM tags.
- **Owned Paths**: `DefFileGenerator/def_gen.py`, `DefFileGenerator/webdynsun_ini.py`, `DefFileGenerator/knowledge_miner.py`, `DefFileGenerator/production_governor.py`, `DefFileGenerator/vendors/_base.py`, `DefFileGenerator/sunspec/evaluator.py`, `DefFileGenerator/sunspec/generator.py`.

## Builder Deliverables

- Zero schema, addressing, signedness, action-code, or overlap violations across generated `.csv`/`.ini` outputs.
- Atomic writes via `staged_text_output` / `os.fsync` + `os.replace` across all vendor and core writers.
- Regression tests in `tests/test_def_gen.py`, `tests/test_webdynsun_ini.py`, `tests/test_5pillars_strict_certification.py`, and `tests/test_audit_wave2_regressions.py`.

## Paired Challenger & Attack Surface

- **Default Paired Challenger**: `virtual-lab`
- **Attack Surface**: Off-by-one `N` vs `N+1` address drift, 32-bit/64-bit word-swap mismatches, invalid `BITS` slices, `CMD_*` on read-only FC02/FC04, CSV formula injection, and incomplete Classic 64-bit splits.

## Mandatory Challenge Rubric

1. **Input & Boundary Gatekeeping**: Enforce valid FCs (`1..4`), addresses (`0..65535`), `BITS` (`startbit >= 0`, `length >= 1`, `startbit + length <= 16`), and valid action codes (`0`, `1`, `4`, `9`).
2. **Identity & Path Containment**: Prevent source/destination aliasing and enforce `staged_text_output` containment in vendor engines.
3. **Protocol, Numeric & Encoding Precision**: Guarantee UTF-8 without BOM, CRLF line endings, exact `Decimal` conversion in `.ini` tables, and canonical SunPM tags.
4. **Honest Outcomes & Side-Effect Isolation**: Never replace an existing `.csv` or `.ini` when strict validation fails; never emit `CMD_*` with `Action=4` in `production/`.
5. **Resource Bounds & Concurrency/Atomicity**: Enforce 125-unit Classic request count ceiling, bounded overlap diagnostics, and atomic file replacement.
6. **Packaging, Docs & Regression Falsifiability**: Prove `637/637` production 5-Pillar compliance and end-to-end wire decoding via `virtual-lab`.

## Veto & Escalation Rules

- `virtual-lab` issues a `VETO` if generated CSV/INI maps fail closed-loop Modbus TCP polling or decode mismatched physical values.
- After `retries >= 3` on the same root cause, `gatekeeper_main.py` escalates `owner_agent` to `"architecture"` (`architect`) with an ADR in `docs/adr/`.

## Verification Commands

- `python scripts/validate_production.py`
- `python -m pytest -p no:cacheprovider -q tests/test_def_gen.py tests/test_webdynsun_ini.py tests/test_5pillars_strict_certification.py tests/test_audit_wave2_regressions.py`
