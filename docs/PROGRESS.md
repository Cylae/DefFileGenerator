# Continuity Progress Board

> **Relaunch rule:** Read this file first on every run. Do not re-explore the whole repo unless a listed path is stale or a gate fails. Update this file at the end of every run.

## Current focus

| Field | Value |
|-------|-------|
| **Stage** | Stage 1 — Process engineering blueprints (docs only) |
| **This-run milestone preference** | One small PR per run; merge when CI green |
| **Active work branch tip** | See Open PRs below |
| **Language** | English only (code, docs, commits, PRs, reports) |

## Gate checklist

### Stage 0 / Trunk wrap (PR #735)

| Item | Status |
|------|--------|
| Support DEF / equip map fixes landed on branch | DONE |
| Mission v9 + write-scope / English rules in AGENTS | DONE |
| Catalog metadata matches Kehua SPI100 CSV after CRLF/STRING fix | DONE — `CATALOG.json` synced (28618 / 14256); await CI |
| pip-audit Pillow `CVE-2026-137940` | **EXTERNALLY_BLOCKED** — options evaluated; owner merge exception **pending** (do not merge on red) |
| Required CI green on `cursor/trunk-green-ci-248d` | **IN PROGRESS** — catalog PASS; digest re-pin; Pillow red by policy |

### Stage 1 — Process docs

| Item | Status |
|------|--------|
| `docs/process/development-workflow.md` | DONE (on #736) |
| `docs/process/debugging-workflow.md` | DONE (on #736) |
| `docs/process/documentation-research-workflow.md` | DONE (on #736) |
| `docs/process/definition-generation-workflow.md` | DONE — dual-path handoff included |
| `docs/process/README.md` index + diagrams | DONE — gate checklist complete |
| Internal consistency / OPEN-S2 markers | DONE |
| Baseline survey archived | DONE — `docs/process/baseline-survey.md` |
| Pillow remove/optional/replace evaluation | DONE — `docs/externally-blocked.md` (cannot clear via optional alone) |
| Continuity board + mandate copies + AGENTS pointers | DONE (this PR #738) |
| Stage 1 PR CI green + merge after #735 | **BLOCKED** — owner Pillow exception pending |

### Stage 2 — Research / deps / ADR

| Item | Status |
|------|--------|
| Branch + scaffolding | NOT STARTED |
| `docs/analysis/dependencies.md` | NOT STARTED |
| `docs/analysis/case-studies.md` | NOT STARTED |
| `docs/analysis/architecture-comparison.md` + benchmarks | NOT STARTED |
| Chosen-architecture ADR (new id; do not overwrite ADR-0001 verification) | NOT STARTED |
| Carry-forward study gaps from baseline survey §7 | QUEUED (IR dual-path, provenance, glossary, count drift, clean-room baseline) |

### Stage 3 — Full build / tests / generation

| Item | Status |
|------|--------|
| Implementation per ADR | NOT STARTED |

### Stage 4 — Final docs + validation report

| Item | Status |
|------|--------|
| Post-validation doc overhaul | NOT STARTED (strictly last) |

## Done (recent)

- PR #735: trunk CI hardening, support/equip discrepancy handling, Kehua/GoodWe production fixes, mandate/mission wiring.
- PR #736: Stage 1 process blueprints (stacked on #735).
- Continuity: `docs/PROGRESS.md`, `docs/mandate/*` committed copies, AGENTS relaunch workflow.
- Stage1 baseline survey archived (`docs/process/baseline-survey.md`); §7 → Stage 2 queue.

## Next milestones (ordered)

1. Await owner Pillow security-exception decision (no merge on red until then).
2. Confirm non-Pillow CI green on #735/#736/#738 after latest pushes.
3. After owner go-ahead: merge #735 → #736 → #738; then Stage 2 branch.

## Open PRs

| PR | Branch | Base | Purpose | CI (last known) |
|----|--------|------|---------|-----------------|
| [#735](https://github.com/Cylae/DefFileGenerator/pull/735) | `cursor/trunk-green-ci-248d` | `main` | Trunk green + map fixes + mission | Catalog sync pushed; CI re-running; Pillow EXTERNALLY_BLOCKED |
| [#736](https://github.com/Cylae/DefFileGenerator/pull/736) | `cursor/stage1-process-blueprint-248d` | `cursor/trunk-green-ci-248d` | Stage 1 process docs | Restacked; CI re-running |
| [#738](https://github.com/Cylae/DefFileGenerator/pull/738) | `cursor/continuity-progress-248d` | `cursor/stage1-process-blueprint-248d` | Continuity + Pillow evidence + Stage1 dual-path note | Restacked; CI re-running |

## Blockers

1. **Pillow CVE-2026-137940** — no upstream fix; EXTERNALLY_BLOCKED; also fails on `main` (not introduced by #735). Do not weaken audit gate.
2. Stage 2+ must not start until Stage 1 gate merges (process docs + continuity).
3. Await re-green of catalog/clean-room jobs after Kehua `CATALOG.json` sync on #735.

## Share / external files needed (exact paths)

Owner fetches; agents never write to the share.

| Need | Exact index / path | Why |
|------|--------------------|-----|
| Optional | `Polier\Modbus\Sources\MTRROGMOD Compteur électrique POLIER Table Modbus.pdf` | Polier meter map when/if expanding production |
| Available (uploaded, RO) | `support_def.zip`, `vendor_proto_1-6.zip`, `equip_defs.zip` (+ `equipementiers_index.csv`) | Already used for discrepancy/equip audits |

## Owner standing rules (summary)

- English only everywhere under the mandate.
- Writes only in this repository; `\\WDN-FILES.WEBDYN.COM\` and all other externals are read-only datasets.
- No assertion weakenings, test skips to greenwash, `--no-verify`, or force-push to `main`/`master`.
- Canonical mandate copies: [`docs/mandate/`](mandate/README.md). Live pointers also at repo-root `MANDATE.md` and `.autonomy/UNIVERSAL_ENGINEERING_MISSION_v9.md`.

## End-of-run update template

```text
Date/UTC:
Milestone done:
PRs:
CI:
Next:
Blockers:
Share paths requested:
```

### Latest run stamp

```text
Date/UTC: 2026-12-30 ~09:50Z
Milestone done: Pillow options verdict; Stage1 gate polish on #736 (survey, dual-path, checklist)
PRs: #736 be6e2b1a; #738 restacked; #735 awaiting owner exception
CI: no merge (owner: don't merge on Pillow red)
Next: Owner Pillow decision; then merge stack
Blockers: Pillow CVE — cannot remove/optional away (pdfplumber transitive); wait upstream or Stage2 ADR
Share paths requested: none
```
