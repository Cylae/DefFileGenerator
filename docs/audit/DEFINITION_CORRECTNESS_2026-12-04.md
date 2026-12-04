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
