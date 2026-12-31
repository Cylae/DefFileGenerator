# Continuity Progress Board

> **Relaunch rule:** Read this file first on every run. Do not re-explore the whole repo unless a listed path is stale or a gate fails. Update this file at the end of every run.

## Current focus

| Field | Value |
|-------|-------|
| **Stage** | Stage 2 integrated on `integration/cursor-overhaul` → ready for Stage 3 verification & PR consolidation |
| **This-run milestone preference** | One small PR per run; merge when CI green |
| **Active work branch tip** | `integration/cursor-overhaul` (`652bfd45c`, local) |
| **Language** | English only (code, docs, commits, PRs, reports) |

## Gate checklist

### Stage 0 / Trunk wrap (PR #735)

| Item | Status |
|------|--------|
| Support DEF / equip map fixes landed on branch | DONE |
| Mission v9 + write-scope / English rules in AGENTS | DONE |
| Zero-approximations evidence rule in AGENTS | DONE |
| Catalog metadata matches Kehua SPI100 CSV after CRLF/STRING fix | DONE — sizes 28618 / 14256 (verified via catalog sync + paired-metadata test) |
| Pillow `CVE-2026-137940` | **RESOLVED for core/security** — isolated to `[pdf]`/`[imaging]` extras (EXECUTED_PASS: `.[dev,web]` has no PIL; pip-audit clean) |
| Required CI green on `cursor/trunk-green-ci-248d` | DONE — 13/13 checks passed on `390f8f41` |

### Stage 1 — Process docs

| Item | Status |
|------|--------|
| Four process workflows + README | DONE (#736) |
| Dual-path / baseline survey / gate checklist | DONE (#736) |
| Continuity board + mandate copies | DONE (#738) |
| CI-minutes budget rule + lean CI | DONE on `cursor/lean-ci-budget-248d` (CI result: see the PR) |
| Stage 1 PR CI green | DONE — 8/8 checks passed on #736 (`9768dac3`) and #738 (`6b72690d`) |
| Merge #735→#736→#738 | PENDING — needs an owner-started turn or a manual merge |

### Stage 2–4

| Stage | Status |
|-------|--------|
| 2 Research / ADR | DONE on `integration/cursor-overhaul` (`652bfd45c`: `docs/analysis/*`, `docs/adr/0001-chosen-architecture.md`, `benchmarks/*`, `profiles/*`, `DefFileGenerator/core/paired_*.py`) |
| 3 Full build | IN PROGRESS — paired core + strict `IRModel.gateway_blocker()` + `compiler_layout=True` integrated; awaiting full `--full` / `--clean-room` gate run |
| 4 Final docs | NOT STARTED (strictly last) |

## Done (recent)

- **2026-12-31 Autonomous Multi-Agent Swarm & 1,000-Definition Milestone (`996 -> 1,000`)**:
  - Executed multi-agent Builder <-> Challenger orchestration (`Axis A/B Scouts`, `def-core-auditor`, `def-docs-ci-auditor`, `def-catalog-builder`, `def-remediation-builder`, `adversarial-qa` -> `VERDICT: PASS`).
  - Added 4 certified profiles (`Accuenergy/Acuvim_II_V3`, `ChauvinArnoux/ULYS_MD100_M`, `Finder/7E_78_86`, `Morningstar/TriStar_MPPT`) bringing `production/` to **1,000** CSV/INI pairs (**2,000** files, **223,307** CSV rows, **176** manufacturers), `sources/` to **633** SHA-256 archived docs (**135** vendors), and `webdyn-definitions.zip` to **1,024 CSV | 1,017 INI | 130 split64**.
  - Remediated `DFG-COMP-001`, `DFG-COMP-002` (`DefFileGenerator/core/compiler.py`), and `DFG-REGEN-001` (`scripts/regenerate_all_definitions.py`) with regression tests.
- **2026-12-30 Full Catalog Regeneration & Waves 1–3 Global Expansion (`969 -> 996`)**:
  - Added permanent 5-stage regeneration plan (`docs/process/catalog-regeneration-and-sourcing-plan.md`) and `python scripts/dev_actions.py regenerate-all` (`d70082bff`).
  - Live-sourced & archived official manuals under `sources/` (`Elsner_P03_3_Modbus_Manual2_0_EN.pdf`, `Morningstar_SunSaver_MPPT_Modbus_v11_EN.pdf`, `RI-F400-C-COMM-V01.pdf`, `WND-Modbus-Register-List-FW33.xls`, `Victron_dbus_modbustcp_attributes_latest.csv` -> **629** SHA-256 archived docs across **133** vendors).
  - Implemented `DefFileGenerator/vendors/global_expansion_maps.py` (`GlobalExpansionEngine`, **27** profiles across **10** vendors), packaged in `DefFileGenerator.spec`, verified via `tests/test_global_expansion_maps.py` & `tests/test_massive_regeneration_matrix.py`.
  - Regenerated 100% of `production/` (**996** CSV/INI pairs, **1,992** files, **223,190** CSV rows, **175** manufacturers), `generated_definitions/webdyn-definitions.zip` (**1,020 CSV | 1,013 INI | 130 split64**), and **1,020** wiring PNGs (`996` production + `24` catalog) + **21** HD CAD plates; upgraded `regenerate-all` with 4-tier `scripts/regenerate_all_definitions.py` (direct vendor engines, `production/` + `catalog/`, `build_candidates.py` 14 pairs, `profiles/*.json`) and synced `production/FoxESS/`.
- Integrated `origin/engineering/verified-pairs` Stage 2 & paired-core (`paired_domain`, `paired_source`, `paired_render`, `IRModel.gateway_blocker()`, strict `ir_ingest` checks, `compiler_layout=True`, `benchmarks/*`, `profiles/*`, `docs/analysis/*`, `docs/adr/0001-chosen-architecture.md`) on `integration/cursor-overhaul` (`652bfd45c`).
- Integrated Cursor sustainability & contributor docs (`CONTRIBUTING*.md`, `SECURITY.md`, `ROADMAP.md`, `docs/{maintainers,releasing}.md`, `CODEOWNERS`) (`d690b45c7`).
- Resolved `loopback_verify.py` forged skip-note bypass and committed reconciled Cursor module-split integration (`2013df874`).
- Lean CI for the 2,000 min/month budget; CI-minutes budget rule in `AGENTS.md` §0.
- Fixed `DefFileGenerator.spec` excluding `unittest` (frozen GUI crash).
- Pillow root-cause isolation on #735 (no gate exception).
- Clean-room red root cause fixed on #735: `cold()` syncs `--extra pdf --extra imaging` (CI: `ModuleNotFoundError: pdfplumber`; local EXECUTED_PASS extras regression).
- Stage1 restacked; continuity restacked; clean-room digests re-pinned on tips.
- AGENTS zero-approximations rule.

## Next milestones (ordered)

1. Merge #735 → #736 → #738 bottom-up (all green), or consolidate `integration/cursor-overhaul` into PRs.
2. Run full `--full` / `--clean-room` Stage 3 verification across `integration/cursor-overhaul` and finalize Stage 3/4.

## Open PRs

| PR | Branch | Base | Purpose | CI (last known) |
|----|--------|------|---------|-----------------|
| [#735](https://github.com/Cylae/DefFileGenerator/pull/735) | `cursor/trunk-green-ci-248d` | `main` | Trunk + Pillow isolation + clean-room extras | 13/13 passed on `390f8f41` |
| [#736](https://github.com/Cylae/DefFileGenerator/pull/736) | `cursor/stage1-process-blueprint-248d` | `cursor/trunk-green-ci-248d` | Stage 1 process docs | 8/8 passed on `9768dac3` |
| [#738](https://github.com/Cylae/DefFileGenerator/pull/738) | `cursor/continuity-progress-248d` | `cursor/stage1-process-blueprint-248d` | Continuity handoff | 8/8 passed on `6b72690d` |
| [lean CI PR](https://github.com/Cylae/DefFileGenerator/pulls?q=is%3Apr+head%3Acursor%2Flean-ci-budget-248d) | `cursor/lean-ci-budget-248d` | `cursor/continuity-progress-248d` | Lean CI + budget rule | NOT_TESTED when written |

## Blockers

1. Merging #735 was refused by the merge tool because the turn was not started by the user. The owner must merge or confirm in a new turn.
2. Stage 2+ waits for the Stage 1 stack merge.
3. CodeQL is `EXTERNALLY_BLOCKED` once the repository is private ([details](externally-blocked.md)).

## Share / external files needed (exact paths)

| Need | Exact index / path | Why |
|------|--------------------|-----|
| Optional | `Polier\Modbus\Sources\MTRROGMOD Compteur électrique POLIER Table Modbus.pdf` | Polier meter map when/if expanding production |
| Available (uploaded, RO) | `support_def.zip`, `vendor_proto_1-6.zip`, `equip_defs.zip` (+ `equipementiers_index.csv`) | Already used for discrepancy/equip audits |

## Owner standing rules (summary)

- English only; writes only in this repo; share read-only.
- Zero approximations — verified evidence only (`AGENTS.md` §1).
- No suppressions / force-push to `main`.

### CI-minutes budget

- The repository is going private on GitHub Free: **2,000 GitHub Actions minutes/month**.
- Keep CI lean without weakening gates: path filters, `concurrency` cancel-in-progress, caching, no redundant matrix legs. See [`ci-workflows.md`](ci-workflows.md) and `AGENTS.md` §0.
- Batch a milestone locally and push once. Do not push many tiny commits, and include this file's update in that same push.
- If any tool loses repository access, report it. Never work around it.
- Baseline before lean CI: run `52723808770` used 5,084 job-seconds. Cost after the change: NOT_TESTED until the first run finishes.

### Latest run stamp

```text
Date/UTC: 2026-12-30
Milestone done: Integrated Cursor module split (2013df874), sustainability docs (d690b45c7), and Stage 2 verified-pairs core/benchmarks/analysis (652bfd45c) on integration/cursor-overhaul
PRs: #735 #736 #738 + cursor/lean-ci-budget-248d + integration/cursor-overhaul (local)
CI: local quick/static/docs/governance/production/paired gates PASS; remote PRs unchanged
Next: Run full clean-room Stage 3 suite and consolidate/push milestone PRs
Blockers: remote merge/push awaits owner confirmation
Share paths requested: none
```
