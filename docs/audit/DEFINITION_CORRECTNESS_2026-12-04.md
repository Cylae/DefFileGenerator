# Definition correctness hardening audit

Date: 2026-12-04

## Changes

- SolarEdge loading now fails closed on malformed headers, row widths, function codes, addresses, actions, and non-numeric coefficients. Valid extended actions (`6`, `7`, `8`, and `10`) are preserved instead of being downgraded.
- FoxESS canonical validation now checks 11-column structure, sequential indexes, function codes, register bounds, occupied-register overlaps, finite non-zero scaling, and `VERSIONS.json` SHA-256 provenance.
- The production validator now rejects rows with excess columns instead of only rejecting short rows.

## Evidence

- Production five-pillar validation: 1,238/1,238 definitions passed.
- Focused correctness suite: 16 tests passed.
- Changed-module mypy check: 3 modules passed with no issues.
- FoxESS canonical source comparison covered all nine ranges, including the 1,705-register G-MAX map and the 1,280-register P3/H3 Pro map.

These checks validate structural and semantic invariants available from the checked-in source material. They do not replace commissioning against live equipment manuals or hardware.

## Follow-up on December 5, 2026

The WebdynSun Classic converter preserves the numeric value of CSV scales and
offsets at serialization. Empty fields retain the documented conversion defaults
of one and zero. Explicitly malformed or non-finite coefficients and non-zero
coefficients that underflow to zero stop conversion before file replacement
and report the invalid row. An offline review
identified 45 production coefficient fields susceptible to rounding by the old
converter. This finding applies to regeneration.

SolarEdge source loading enforces strict UTF-8 decoding and validates Webdyn
types and address spans, including the final word of a multi-register value.
Empty maps and non-finite coefficients fail before generation. Output files use
the project's atomic writer. These changes apply to future generation runs.

The production verifier passed all 1,238 definitions. An in-memory Classic
render covered 384,688 rows across those definitions, with no fatal coefficient
error and 3,046 row compatibility diagnostics. The focused SolarEdge, Classic,
versioning, FoxESS layout, and detailed validation suites passed all 43 tests.
