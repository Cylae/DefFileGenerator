# Continuity Progress Board

> **Relaunch rule:** Read this file first on every run. Do not re-explore the whole repo unless a listed path is stale or a gate fails. Update this file at the end of every run.

## Current focus

| Field | Value |
|-------|-------|
| **Stage** | Stage 1 gate → merge stack when CI green |
| **This-run milestone preference** | One small PR per run; merge when CI green |
| **Active work branch tip** | See Open PRs below |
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
| Required CI green on `cursor/trunk-green-ci-248d` | **IN PROGRESS** — clean-room extras fix pushed; await CI |

### Stage 1 — Process docs

| Item | Status |
|------|--------|
| Four process workflows + README | DONE (#736) |
| Dual-path / baseline survey / gate checklist | DONE (#736) |
| Continuity board + mandate copies | DONE (#738) |
| Stage 1 PR CI green + merge after #735 | PENDING (await green; then merge #735→#736→#738) |

### Stage 2–4

| Stage | Status |
|-------|--------|
| 2 Research / ADR | NOT STARTED |
| 3 Full build | NOT STARTED |
| 4 Final docs | NOT STARTED (strictly last) |

## Done (recent)

- Pillow root-cause isolation on #735 (no gate exception).
- Clean-room red root cause fixed on #735: `cold()` syncs `--extra pdf --extra imaging` (CI: `ModuleNotFoundError: pdfplumber`; local EXECUTED_PASS extras regression).
- Stage1 restacked; continuity restacked; clean-room digests re-pinned on tips.
- AGENTS zero-approximations rule.

## Next milestones (ordered)

1. Confirm CI green on #735 (esp. security pip-audit + clean-room).
2. Merge #735 → #736 → #738 bottom-up when green.
3. Open Stage 2 branch from merged tip.

## Open PRs

| PR | Branch | Base | Purpose | CI (last known) |
|----|--------|------|---------|-----------------|
| [#735](https://github.com/Cylae/DefFileGenerator/pull/735) | `cursor/trunk-green-ci-248d` | `main` | Trunk + Pillow isolation + clean-room extras | Await CI on tip |
| [#736](https://github.com/Cylae/DefFileGenerator/pull/736) | `cursor/stage1-process-blueprint-248d` | `cursor/trunk-green-ci-248d` | Stage 1 process docs | Restacked onto trunk tip |
| [#738](https://github.com/Cylae/DefFileGenerator/pull/738) | `cursor/continuity-progress-248d` | `cursor/stage1-process-blueprint-248d` | Continuity handoff | Restacked; this update |

## Blockers

1. Await CI green after clean-room `pdf`+`imaging` extras fix — conclusions NOT_TESTED until GitHub checks finish.
2. Stage 2+ waits for Stage 1 stack merge.

## Share / external files needed (exact paths)

| Need | Exact index / path | Why |
|------|--------------------|-----|
| Optional | `Polier\Modbus\Sources\MTRROGMOD Compteur électrique POLIER Table Modbus.pdf` | Polier meter map when/if expanding production |
| Available (uploaded, RO) | `support_def.zip`, `vendor_proto_1-6.zip`, `equip_defs.zip` (+ `equipementiers_index.csv`) | Already used for discrepancy/equip audits |

## Owner standing rules (summary)

- English only; writes only in this repo; share read-only.
- Zero approximations — verified evidence only (`AGENTS.md` §1).
- No suppressions / force-push to `main`.

### Latest run stamp

```text
Date/UTC: 2026-12-30
Milestone done: clean-room pdf+imaging extras on #735; restack #736/#738; digests re-pinned
PRs: #735 #736 #738
CI: NOT_TESTED on newest heads (await GitHub)
Next: Merge #735→#736→#738 when green
Blockers: none structural
Share paths requested: none
```
