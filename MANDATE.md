# MANDATE — DefFileGenerator owner objective

This file is `USER_OBJECTIVE` for [UNIVERSAL_ENGINEERING_MISSION_v9](.autonomy/UNIVERSAL_ENGINEERING_MISSION_v9.md).

## Objective

Autonomous trunk hardening for **DefFileGenerator**: discover/audit, consolidate WIP into trunk, fix until green (ruff/mypy/tests/CI), keep `AGENTS.md` policy current, clean up, deliver terse evidence. Prefer push to `origin/main` after milestones when allowed; otherwise PR branch with explicit why.

## Standing owner rules (win over mission defaults)

1. **Writes only in this repository** (`Cylae/DefFileGenerator`). Shares, other repos, and external datasets are **read-only**. If an external write is ever truly required: **stop and flag it** — do not perform it.
2. **`\\WDN-FILES.WEBDYN.COM\` is strictly READ-ONLY** without explicit owner approval. Fixes go only into the repo.
3. Use **in-repo `sources/` first** for protocol SSOT; request share PDFs only for devices the repo does not cover (batch paths, &lt;100 MB).
4. Support/Equipementiers definition libraries are **field references**, not blind-import sources — normalize via DefFileGenerator (`Modbus` header, pillars, official maps).
5. Parallel sub-agents allowed; keep token usage lean.
6. Delivery for cloud agents: **PUSH_BRANCH_AND_PR** targeting `main` when direct main push is blocked.

## Current workstreams

- Green CI / AGENTS policy on PR branch.
- Cross-check support `DEF_PM_R&D` + Equipementiers defs vs `production/`.
- Resolve high-impact map discrepancies from **in-repo** manuals (Kehua SPI100, GoodWe GT, SAJ R6, Socomec DIRIS A40, header `Modbus`).
- Do not invent Modbus addresses; skip devices without verifiable protocol docs.
