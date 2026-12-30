# Roadmap (draft)

> **Draft for the repository owner to edit.** This file is not a commitment. It only lists items already visible in the repository on 2026-12-30: accepted ADRs, `.autonomy/state.json`, skipped vendor targets, reviewed source candidates, and open GitHub pull requests. No GitHub issue (other than pull requests) was open at that date.

[Maintainers](docs/maintainers.md) · [ADRs](docs/adr/) · [Changelog](CHANGELOG.md)

## Current baseline

- Package version `0.5.0` (`DefFileGenerator/_version.py`, `pyproject.toml`); GitHub Release [`v0.5.0`](https://github.com/Cylae/DefFileGenerator/releases/tag/v0.5.0).
- Production catalog documented on `main` as 969 CSV/INI pairs across 166 manufacturers ([README.md](README.md)).
- Accepted architecture decisions: [ADR-0001](docs/adr/0001-verification.md) verification, [ADR-0002](docs/adr/0002-virtual-modbus-lab-and-fuzz-corpus.md) virtual lab, [ADR-0003](docs/adr/0003-stack-and-toolchain-decision.md) Python 3.11+ / uv / Ruff / mypy, [ADR-0004](docs/adr/0004-v2-modular-clean-architecture.md) V2 modular layout, [ADR-0005](docs/adr/0005-canonical-modbus-ir-and-multi-target-compiler.md) Canonical IR v3 and eight export backends.

## In flight (open pull requests)

These items are already proposed; they are not new work invented here.

| PR | Topic |
|---|---|
| [#735](https://github.com/Cylae/DefFileGenerator/pull/735) | Trunk CI recovery, support/equipment map fixes |
| [#736](https://github.com/Cylae/DefFileGenerator/pull/736) | Process engineering blueprints (`docs/process/`) |
| [#738](https://github.com/Cylae/DefFileGenerator/pull/738) | Continuity board and mandate copies |
| [#739](https://github.com/Cylae/DefFileGenerator/pull/739) | GitHub Actions minutes budget |

## Recorded next engineering work

From [`.autonomy/state.json`](.autonomy/state.json) `next_micro_task` (wording preserved):

- Resume Phase 4 Stream 4.4+ : remaining vendor and `range_consolidator` JSON refactors, then Phase 5 release readiness.

ADR-0004 still records remaining complexity hotspots (`C901 > 10`) after the V2 split. Further modularisation is maintenance work, not a new product surface.

## Catalog gaps already classified

Skipped or blocked equipment is listed in `.autonomy/state.json` → `vendor_watch.skipped`, including:

- Duplicate Teltonika maps (`RUTM50`, `TRB255`) withheld to avoid identical copies.
- Incomplete manuals: Kostal KSEM, Eastron SDM220, Wago 879-3000, Kaco APL, SunSpec 806/808/809 draft stubs.
- Alfen Eve Pro Line (no slave register map; mirror HTTP 403).
- DEIF AGC 150 (address list in a separate unavailable document).
- GossenMetrawatt / Woodward 37226C / Delta C2000 / Senseair S8 (leaflet, size cap, or raster-only tables).
- 37 `unlinked_legacy_vendors` already classified in `sources/MANIFEST.json`.

Reviewed but not yet production-certified candidates (pages and URLs) are in [docs/new_sources.md](docs/new_sources.md): Comet, Apogee Instruments, Campbell Scientific, Veris, Measurlogic. Download failures listed there (Accuenergy, Morningstar, Continental Control Systems) stay blocked until an official file is obtainable.

Qualification notes that affect field use, including the Sungrow TI_20251013 warning, are in [docs/qualification-2026-12-28.md](docs/qualification-2026-12-28.md).

## Sustainability (this draft)

- Keep [CONTRIBUTING.md](CONTRIBUTING.md), [SECURITY.md](SECURITY.md), [docs/maintainers.md](docs/maintainers.md), and [docs/releasing.md](docs/releasing.md) aligned with `main`.
- Owner decision: scheduled mirror to a second Git remote, and retention of every `v*` GitHub Release archive ([docs/maintainers.md](docs/maintainers.md#recover-if-the-maintainer-is-unavailable)).
- Next tagged release: follow [docs/releasing.md](docs/releasing.md) when Phase 5 release readiness is accepted. Do not retag `v0.5.0`.

## Out of scope until the owner edits this draft

No additional product features are listed here. New backends, GUI work, or catalog expansion need an official source, a failing test or a written owner decision, and a pull request against `main`.
