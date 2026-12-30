# GitHub Actions & Developer Workflows Guide

DefFileGenerator runs **10 specialized GitHub Actions workflows** backed by one unified local command runner ([`scripts/dev_actions.py`](../scripts/dev_actions.py)) so every quality, catalog, security, benchmark, and release action executes identically locally and in CI.

---

## 1. GitHub Actions Workflows Matrix (`.github/workflows/`)

| Workflow | File | Triggers | What It Verifies / Produces |
|---|---|---|---|
| **CI** | [`ci.yml`](../.github/workflows/ci.yml) | Push & PR to `main` (except documentation-only changes), manual | Clean-room on Python `3.12`, Ubuntu matrix `3.11` / `3.14`, Windows smoke. `3.11`: Ruff lint/format, Mypy, Bandit, `repo-hygiene`, `docs-audit`, `governance-audit`, `build_web_frontend.py --check`, Web DOM parity, JS frontend contracts, wheel isolation smoke, full pytest + branch coverage (`>=75%`). `3.14`: full pytest. Both: CLI zero-warning startup, Production 5 Pillars, catalog verify, oracle and fuzz tests. |
| **Catalog, Sources & Docs Integrity** | [`catalog-integrity.yml`](../.github/workflows/catalog-integrity.yml) | Push/PR on catalog/docs/scripts/autonomy, weekly Mon `04:00 UTC`, manual | Validates production CSV/INI pairs, archived source hashes, checked-in wiring plates, FoxESS/X7 layouts, catalog metadata, and documentation paths. Also runs review sign-off (push/PR), `ruff format --check`, `governance-audit`, and the workflow, gatekeeper and error-code contract tests. |
| **Security, CodeQL & Supply Chain** | [`security-and-codeql.yml`](../.github/workflows/security-and-codeql.yml) | Push/PR on code/deps/workflows, weekly Mon `05:00 UTC`, manual | `uv lock --check --offline`, Bandit (`DefFileGenerator`, `web`, `scripts`), `pip-audit` dependency CVE scan, workflow security hygiene guard, and GitHub CodeQL analysis (`python` & `javascript-typescript`) on public repositories or with `CODEQL_ENABLED=true`. |
| **PR Impact & Governance Check** | [`pr-assistant.yml`](../.github/workflows/pr-assistant.yml) | PR opened/synchronized/reopened on `main` touching `_version.py`, `pyproject.toml` or `production/` | Classifies touched domains, verifies `_version.py` <-> `pyproject.toml` parity, verifies companion `.ini` existence (`WebdynSun/<stem>.ini`) when `production/` CSVs change, and writes a structured Job Summary. |
| **On-Demand Catalog & Atlas Maintenance** | [`catalog-maintenance.yml`](../.github/workflows/catalog-maintenance.yml) | Manual (`workflow_dispatch`) | Runs `audit-and-duplicates-report`, `refresh-catalog`, or `refresh-wiring`. Uploads reports and generated range diagrams as workflow artifacts. A catalog refresh on `main` can optionally open a PR with the regenerated indexes (`open_pr=true`). |
| **Stress, Fuzz & Performance Benchmarks** | [`performance-and-stress.yml`](../.github/workflows/performance-and-stress.yml) | Weekly Sun `03:00 UTC`, manual (`quick`/`full`) | Runs torture, gigantic (5,000-row), and synthetic stress batteries + `SemanticValidator` (1k & 4k) and 5-Pillar peak-memory benchmarks + Dyness definition & core optimization tests. |
| **Release Candidate & Version Bump** | [`release-prepare.yml`](../.github/workflows/release-prepare.yml) | Manual (`workflow_dispatch`) | Validates SemVer, optionally bumps version across `_version.py` & `pyproject.toml`, builds wheel + sdist + `SHA256SUMS.txt`, runs packaging/regression checks, uploads artifacts, and optionally opens `release/vX.Y.Z` PR. |
| **Build Windows Executables** | [`build-exe.yml`](../.github/workflows/build-exe.yml) | Push to `main` touching build inputs, tags `v*`, manual (`all`/`gui`/`cli`) | Builds standalone Windows x64 `DefFileGenerator-GUI.exe` + `deffilegen.exe` + ZIP + `SHA256SUMS.txt`, runs smoke tests, and publishes a GitHub Release on `v*` tags. |
| **Jules Auto-Merge** | [`jules-auto-merge.yml`](../.github/workflows/jules-auto-merge.yml) | `workflow_run` on successful `CI` | Safely enables squash auto-merge exclusively for same-repo, owner-authored Jules PRs after CI passes. |
| **Zero-Defect Hooks & CI Hygiene** | [`zero-defect-hygiene.yml`](../.github/workflows/zero-defect-hygiene.yml) | Push/PR on hooks/workflows/deps, manual | Checks Git hooks and workflow invariants (permissions, concurrency, timeouts, pinned refs). |

### CI-minutes budget

On GitHub Free a private repository has **2,000 Actions minutes per month**. The owner rule in [`AGENTS.md`](../AGENTS.md) §0 requires lean CI without weaker gates. Before this change, CI run `52723808770` (PR #736) used 5,084 seconds across six jobs.

- **Path filters.** `ci.yml` ignores `docs/**/*.md`, `AGENTS.md`, `CLAUDE.md`, `CHANGELOG.md`, `PROGRESS.md`, `MANDATE.md`, `README.fr.md`, `.autonomy/challenge_ledger.json` and `.autonomy/state.json`. Any other changed file starts full CI. `README.md` is package metadata, so it always starts full CI. Every ignored path triggers `catalog-integrity.yml`, which runs the gates those files can affect. `tests/test_dev_actions_and_workflows.py` fails if an ignored path is uncovered, if an ignored file name is invalid on Windows, or if a test outside that workflow names one of these paths literally. When a test starts reading these files another way, add it to `catalog-integrity.yml`.
- **Matrix.** `3.11` and `3.14` bound the supported range and `3.12` runs the full suite with coverage in clean-room. The only interpreter-specific branch in first-party code is `>= 3.12` in `range_consolidator.py`. Within the matrix, version-independent checks run once, on `3.11`, which matches the Ruff and Mypy target.
- **Cancellation.** Read-only workflows cancel superseded runs. Workflows that write to the repository and tag builds keep running.
- **Caching.** Dependency installs use the pip cache keyed on `pyproject.toml`. Clean-room stays uncached by design. `ci.yml` artifacts are kept 14 days.
- **Builds.** `build-exe.yml` runs on `main` only when a build input changes. Tags always build. The smoke-test step stops after 5 minutes.
- **CodeQL.** See [externally blocked findings](externally-blocked.md).
- **Push discipline.** Batch a milestone locally and push once.

Known limits: GitHub evaluates path filters on the first 3,000 changed files, so after a larger change to `main` start `build-exe.yml` manually if it did not run. A documentation-only Jules PR does not start `ci.yml`, so it is not auto-merged. If required status checks are added later, a skipped workflow leaves its checks pending.

---

## 2. Local Developer Action Runner (`scripts/dev_actions.py`)

Run any CI or maintenance action locally with one command:

```powershell
# List all available actions
.\.venv\Scripts\python.exe scripts/dev_actions.py list

# Fast pre-commit gate (Ruff, Mypy, Bandit, Repo Hygiene, DOM parity, JS contracts, fast tests)
.\.venv\Scripts\python.exe scripts/dev_actions.py quick

# Repository SSOT, size caps, zero tracked junk & test hygiene
.\.venv\Scripts\python.exe scripts/dev_actions.py repo-hygiene

# Repeat against the staged files, as the pre-commit hook does
.\.venv\Scripts\python.exe scripts/dev_actions.py repo-hygiene --staged

# Full local verification suite with the CI coverage floor
.\.venv\Scripts\python.exe scripts/dev_actions.py full

# Catalog, source manifest, checked-in wiring plates and layout contracts
.\.venv\Scripts\python.exe scripts/dev_actions.py catalog

# Verify 0 personal paths and 0 broken local Markdown links
.\.venv\Scripts\python.exe scripts/dev_actions.py docs-audit

# Verify Builder <-> Challenger governance, agent specs, backlog, ledger, spec & wheel SSOT
.\.venv\Scripts\python.exe scripts/dev_actions.py governance-audit

# Security scan (Bandit + pip check + GitHub workflow security guard)
.\.venv\Scripts\python.exe scripts/dev_actions.py security

# Stress/torture/gigantic batteries + performance benchmarks
.\.venv\Scripts\python.exe scripts/dev_actions.py stress --json-out build/bench.json
```

### Adding a New Equipment Range (End-to-End Developer Playbook)

```powershell
# 1. Scaffold an Apollo-compliant <Manufacturer>/<Range>/ directory
.\.venv\Scripts\python.exe scripts/dev_actions.py scaffold-range `
  --manufacturer "Acme" --range "SmartMeter_X1" --category MET `
  --source-url "https://vendor.example/modbus-manual.pdf"

# 2. Populate verified registers in production/Acme/SmartMeter_X1/WebdynSunPM/*.csv
#    and record verified UART/TCP/endianness details in the range's NOTES.md

# 3. Rebuild indexes, manifest, vendor sources catalog & wiring diagrams
.\.venv\Scripts\python.exe scripts/dev_actions.py refresh-catalog
.\.venv\Scripts\python.exe scripts/dev_actions.py refresh-wiring

# 4. Run full integrity verification before opening your PR
.\.venv\Scripts\python.exe scripts/dev_actions.py catalog
.\.venv\Scripts\python.exe scripts/dev_actions.py docs-audit
.\.venv\Scripts\python.exe scripts/dev_actions.py quick
```

### Preparing a New Release (`vX.Y.Z`)

1. Update [`CHANGELOG.md`](../CHANGELOG.md) under `## [X.Y.Z] - YYYY-MM-DD`.
2. Bump and validate the version locally or via **Actions → Release Candidate & Version Bump**:
   ```powershell
   .\.venv\Scripts\python.exe scripts/dev_actions.py bump-version 0.6.0 --dry-run
   .\.venv\Scripts\python.exe scripts/dev_actions.py bump-version 0.6.0
   .\.venv\Scripts\python.exe scripts/dev_actions.py release-check --out-dir build/release-dist
   ```
3. Merge the release PR into `main`, then create and push the signed/annotated tag `vX.Y.Z` so [`build-exe.yml`](../.github/workflows/build-exe.yml) compiles Windows binaries and publishes the GitHub Release automatically.

---

## 3. Repository Governance & Templates

- **Dependabot** ([`.github/dependabot.yml`](../.github/dependabot.yml)): Weekly grouped updates for Python (`dev-tools`, `web-stack`, `parsers`) and `github-actions`.
- **Pull Request Template** ([`.github/PULL_REQUEST_TEMPLATE.md`](../.github/PULL_REQUEST_TEMPLATE.md)): Standard Apollo verification checklist.
- **Issue Forms** ([`.github/ISSUE_TEMPLATE/`](../.github/ISSUE_TEMPLATE/)): Structured YAML templates for **Bug Reports**, **Feature Requests**, and **New Equipment Definition Requests** (requiring official vendor documentation URLs and communication specs).
