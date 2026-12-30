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
| Catalog metadata matches Kehua SPI100 CSV after CRLF/STRING fix | **BLOCKED** — CI: `size_bytes` 28618 vs catalog 28160 |
| pip-audit Pillow `CVE-2026-137940` | **EXTERNALLY_BLOCKED** — no fix version yet |
| Required CI green on `cursor/trunk-green-ci-248d` | **IN PROGRESS / RED** (catalog + CVE jobs) |

### Stage 1 — Process docs

| Item | Status |
|------|--------|
| `docs/process/development-workflow.md` | DONE (on #736) |
| `docs/process/debugging-workflow.md` | DONE (on #736) |
| `docs/process/documentation-research-workflow.md` | DONE (on #736) |
| `docs/process/definition-generation-workflow.md` | DONE (on #736) |
| `docs/process/README.md` index + diagrams | DONE (on #736) |
| Internal consistency / OPEN-S2 markers | DONE |
| Continuity board + mandate copies + AGENTS pointers | **THIS PR** |
| Stage 1 PR CI green + merge after #735 | PENDING |

### Stage 2 — Research / deps / ADR

| Item | Status |
|------|--------|
| Branch + scaffolding | NOT STARTED |
| `docs/analysis/dependencies.md` | NOT STARTED |
| `docs/analysis/case-studies.md` | NOT STARTED |
| `docs/analysis/architecture-comparison.md` + benchmarks | NOT STARTED |
| `docs/adr/0001-chosen-architecture.md` | NOT STARTED |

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

## Next milestones (ordered)

1. **Fix #735 catalog drift:** refresh `production/CATALOG.json` (+ VERSIONS) for Kehua SPI100 after CSV size change; push; confirm catalog job green.
2. Re-record Pillow CVE as EXTERNALLY_BLOCKED in evidence (do not suppress pip-audit).
3. Restack #736 onto updated #735 head; await CI; merge Stage 1 when green.
4. Open Stage 2 branch `cursor/stage2-research-adr-248d` from merged Stage 1 tip.

## Open PRs

| PR | Branch | Base | Purpose | CI (last known) |
|----|--------|------|---------|-----------------|
| [#735](https://github.com/Cylae/DefFileGenerator/pull/735) | `cursor/trunk-green-ci-248d` | `main` | Trunk green + map fixes + mission | Catalog FAIL; Security FAIL (Pillow CVE); other jobs mixed/in progress |
| [#736](https://github.com/Cylae/DefFileGenerator/pull/736) | `cursor/stage1-process-blueprint-248d` | `cursor/trunk-green-ci-248d` | Stage 1 process docs | Stacked; restack after #735 catalog fix |
| [#738](https://github.com/Cylae/DefFileGenerator/pull/738) | `cursor/continuity-progress-248d` | `cursor/trunk-green-ci-248d` (stack tip via #736) | Continuity handoff docs | Pushed; await CI |

## Blockers

1. **Kehua catalog `size_bytes` mismatch** — actionable in-repo: run catalog refresh for `production/Kehua/SPI100-250K-B/...Generic.csv` (actual size 28618).
2. **Pillow CVE-2026-137940** — no upstream fix version; EXTERNALLY_BLOCKED (do not weaken audit gate).
3. Stage 2+ must not start until Stage 1 gate merges (process docs + continuity).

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
Date/UTC: 2026-12-30 ~09:20Z
Milestone done: Continuity board + mandate copies + AGENTS relaunch rules
PRs: #738 (this); #736 Stage1; #735 trunk (still red)
CI: docs-audit PASS locally; #735 catalog+Pillow FAIL; #738 CI pending
Next: Refresh Kehua CATALOG/VERSIONS on #735
Blockers: Kehua size_bytes; Pillow CVE-2026-137940 EXTERNALLY_BLOCKED
Share paths requested: none new (Polier PDF optional, already listed)
```
