# Development Mechanics Workflow

**Stage:** 1 — Process engineering (no production-code redesign in this document).  
**Authority:** [`MANDATE.md`](../../MANDATE.md), [`AGENTS.md`](../../AGENTS.md), [`docs/development.md`](../development.md), [`docs/ci-workflows.md`](../ci-workflows.md).

## 1. Purpose

Define how engineers change DefFileGenerator safely: structure, branching, typing, errors, reviews, CI/hooks, config/secrets, deterministic builds, and releases — without breaking WebdynSun / WebdynSunPM / Modbus / SunSpec contracts.

## 2. Repository structure conventions

| Area | Path | Rule |
|------|------|------|
| Library / CLI / GUI core | `DefFileGenerator/` | Package code; no large binaries |
| Web Studio | `web/` (`routers/`, `frontend/`, `static/`) | Rebuild bundle via `scripts/build_web_frontend.py` |
| Certified catalog | `production/<Manufacturer>/<Range>/` | `WebdynSunPM/*.csv`, `WebdynSun/*.ini`, `VERSIONS.json` |
| Source archive | `sources/<Manufacturer>/` | One blob per document; index in `MANIFEST.json` |
| Tests | `tests/` | Domain suites; no new `test_coverage_wave*` / zero-test scripts |
| Scripts | `scripts/` | `dev_actions.py` is local↔CI SSOT runner |
| Process docs | `docs/process/` | This Stage 1 set |
| Governance | `.autonomy/` | Gatekeeper, ledger, challenge protocol |
| Agent skills | `.agent/skills/` | Triggered workflows (verification, domain, worktrees) |
| Hooks | `.githooks/` | `core.hooksPath=.githooks` |

**Forbidden tracked artifacts:** `__pycache__/`, lock Office files, logs/tmp, `.worktrees/`, compiled wheels/exes in-tree, oversized fixtures (`AGENTS.md` hygiene).

**Size ceilings:** tests ≤ 100 KiB/file; first-party code/docs/scripts ≤ 512 KiB (except known SSOT JSON); never commit > 25 MiB.

## 3. Branching & checkpoint strategy

1. **Default branch:** `main` (protected).
2. **Task branches:** `cursor/<topic>-248d` (cloud) or `wt/<slug>` (local worktrees). One concern per branch.
3. **Micro-commit cadence:** 1 verified micro-task = 1 local commit; push once per milestone after local gates (`AGENTS.md` §0 CI-minutes budget, §8). Prefer PR to `main` over direct push when protection blocks.
4. **Worktrees:** `git worktree add .worktrees/<slug> -b wt/<slug>`; pin `PYTHONPATH` to worktree; never enable `extensions.worktreeConfig` / sparse-checkout inside worktrees (Antigravity constraint).
5. **Checkpoints:** before risky catalog regenerations, tag or note SHA in `.autonomy/state.json` `work_log`. Do not `git reset --hard` / `git clean -fd` on user-owned dirty trees.
6. **WIP park:** unfinished work → clean commit on `wip/<topic>` + `state.json` `next_micro_task`.

## 4. Module boundaries

```
extractors/* / pdf_parser / excel_modbus_extractor
        ↓ candidate rows + optional SourceFact fields
def_gen.Generator / core/ir adapters
        ↓ IRModel (IR v3)
core/compiler.DefinitionCompiler + production_governor / semantics
        ↓ approved rows
backends: webdyn_sunpm | webdyn_classic | …
        ↓ atomic write
production/ or operator-selected destination
```

- **Do not** serialize from raw extractor dicts without validation when targeting production.
- **Do not** invent Modbus addresses/types/scales; missing docs → skip + reason (`vendor_watch`).
- Shared UI/CLI/Web must call the same compiler path (ADR-0004 / ADR-0005).

## 5. Coding & typing standards

| Gate | Tool | Command |
|------|------|---------|
| Lint | Ruff | `ruff check .` |
| Format | Ruff | `ruff format --check .` |
| Types | Mypy | `mypy DefFileGenerator web` |
| Security (SAST) | Bandit | `bandit -r DefFileGenerator web scripts -ll` |
| Tests | Pytest | `pytest --cov=DefFileGenerator --cov=web --cov-fail-under=75` |

- Python ≥ 3.11; lockfile `uv.lock`; prefer `uv sync --frozen`.
- Strict typing on public APIs; no bare `except:`; no silent success on failure (`AGENTS.md` invariant 4).
- Identifiers, comments, docs, commits: **English** (`MANDATE.md` §0).

## 6. Error-handling taxonomy

| Class | Behavior | Example codes / sinks |
|-------|----------|------------------------|
| Input invalid / incomplete | Fail closed; actionable diagnostic | `error_codes.py`, extractor `E_*` |
| Ambiguous extraction | Quarantine / `needs_review`; no silent publish | `SourceFact.needs_review` |
| Domain conflict (overlap, dup unique tag) | Reject serialization | `production_governor`, compiler |
| External I/O timeout / cancel | Bound timeout; cleanup; non-zero exit | virtual lab, live prober |
| Dependency missing optional | Explicit error, not crash-loop | OCR / RTU extras |

Never return exit 0 or increment success counters on partial failure.

## 7. Review checklist (human or Challenger)

1. Contract impact: CSV/INI/IR/schema/CLI flags unchanged or migrated with tests.
2. Provenance: new registers cite `sources/` + hash.
3. Pillars: `verify_file_pillars` / `validate_production` when `production/` touched.
4. Sibling sweep: same root cause fixed everywhere.
5. Falsifiable regression present.
6. Docs/help text match behavior.
7. Builder ≠ Challenger on ledger streams (`.autonomy/CHALLENGE_PROTOCOL.md`).

## 8. CI/CD quality gates (local parity)

Single runner: `python scripts/dev_actions.py {quick,full,security,catalog,docs-audit,governance-audit,repo-hygiene}`.

| Workflow | Role |
|----------|------|
| `ci.yml` | Matrix 3.11 + 3.14, clean-room on 3.12, Windows smoke: ruff/mypy/bandit/hygiene/docs/governance/pillars/frontend/pytest≥75%. Skipped for documentation-only changes |
| `catalog-integrity.yml` | Catalog + sources + wiring + docs, plus sign-off, Ruff format, governance and docs-contract tests |
| `security-and-codeql.yml` | Bandit, pip-audit, workflow hygiene, CodeQL (public repo or `CODEQL_ENABLED=true`) |
| `pr-assistant.yml` | Domain impact, version parity, CSV↔INI companions (version and `production/` changes) |
| `performance-and-stress.yml` | Stress/fuzz benches |
| `release-prepare.yml` / `build-exe.yml` | Release artifacts |
| `zero-defect-hygiene.yml` | Extra hygiene |

**CI-minutes budget:** 2,000 Actions minutes/month. Keep the path filters, cancellation, caching and reduced matrix described in [`docs/ci-workflows.md`](../ci-workflows.md) without weakening gates.

**Pillow CVE isolation:** Core/security install (`.[dev,web]`) must not include Pillow — see [`docs/externally-blocked.md`](../externally-blocked.md) (RESOLVED for audited core via `[pdf]`/`[imaging]` extras). Do not `--ignore-vuln` / suppress pip-audit.

## 9. Git hooks

```bash
git config core.hooksPath .githooks
```

Pre-commit runs staged hygiene / gatekeeper staged checks. Never `--no-verify`.

## 10. Configuration, secrets, builds, versioning

- Config via env / CLI flags; no secrets in repo, logs, or reports.
- Deterministic builds: `uv.lock`, frozen sync; wheel includes package-data (`ir_schema_v3.json`, backends).
- Version SSOT: `DefFileGenerator/_version.py` ↔ `pyproject.toml` (enforced by PR assistant).
- Releases: SemVer via `release-prepare.yml`; Windows exes via `build-exe.yml`.

## 11. Safe incremental change vs subsystem replacement

| Mode | Procedure |
|------|-----------|
| Incremental | Branch → micro-fix + test → `dev_actions quick` → PR |
| Catalog pair | Generate via DefFileGenerator → pillars → `regenerate-ini` → `validate_production` → `refresh-catalog` |
| Subsystem replace | ADR (Stage 2+) → dual-run differential on fixtures → cutover flag → remove legacy only after green differential |

Preserve fixtures and golden files; experiments only under OS temp / gitignored scratch.

## 12. OPEN-S2 items

- Formal policy for pip-audit failures with no upstream fix (waive vs pin vs vendor).
- Whether `docs/fr/*` remains mirrored or English-only per mandate (translation lag risk).
- Worktree automation vs Antigravity `go-git` constraints in CI agents.
