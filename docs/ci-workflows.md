# GitHub Actions & Developer Workflows Guide

DefFileGenerator runs **9 specialized GitHub Actions workflows** backed by one unified local command runner ([`scripts/dev_actions.py`](../scripts/dev_actions.py)) so every quality, catalog, security, benchmark, and release action executes identically locally and in CI.

---

## 1. GitHub Actions Workflows Matrix (`.github/workflows/`)

| Workflow | File | Triggers | What It Verifies / Produces |
|---|---|---|---|
| **CI** | [`ci.yml`](../.github/workflows/ci.yml) | Push & PR to `main` | Python `3.11` / `3.12` / `3.13` Ubuntu matrix + Windows smoke: Ruff lint/format, Mypy, Bandit, CLI zero-warning startup, `repo-hygiene`, `docs-audit`, `governance-audit`, Production 5 Pillars, `build_web_frontend.py --check`, Web DOM parity, JS frontend contracts, wheel isolation smoke, full pytest + branch coverage (`>=75%`). |
| **Catalog, Sources & Docs Integrity** | [`catalog-integrity.yml`](../.github/workflows/catalog-integrity.yml) | Push/PR on catalog/docs/scripts/autonomy, weekly Mon `04:00 UTC`, manual | Validates production CSV/INI pairs, archived source hashes, checked-in wiring plates, FoxESS/X7 layouts, catalog metadata, and documentation paths. |
| **Security, CodeQL & Supply Chain** | [`security-and-codeql.yml`](../.github/workflows/security-and-codeql.yml) | Push/PR on code/deps/workflows, weekly Mon `05:00 UTC`, manual | `uv lock --check --offline`, Bandit (`DefFileGenerator`, `web`, `scripts`), `pip-audit` dependency CVE scan, workflow security hygiene guard, and GitHub CodeQL analysis (`python` & `javascript-typescript`). |
| **PR Impact & Governance Check** | [`pr-assistant.yml`](../.github/workflows/pr-assistant.yml) | PR opened/synchronized/reopened on `main` | Classifies touched domains, verifies `_version.py` <-> `pyproject.toml` parity, verifies companion `.ini` existence (`WebdynSun/<stem>.ini`) when `production/` CSVs change, and writes a structured Job Summary. |
| **On-Demand Catalog & Atlas Maintenance** | [`catalog-maintenance.yml`](../.github/workflows/catalog-maintenance.yml) | Manual (`workflow_dispatch`) | Runs `audit-and-duplicates-report`, `refresh-catalog`, or `refresh-wiring`. Uploads reports and generated range diagrams as workflow artifacts. A catalog refresh on `main` can optionally open a PR with the regenerated indexes (`open_pr=true`). |
| **Stress, Fuzz & Performance Benchmarks** | [`performance-and-stress.yml`](../.github/workflows/performance-and-stress.yml) | Weekly Sun `03:00 UTC`, manual (`quick`/`full`) | Runs torture, gigantic (5,000-row), and synthetic stress batteries + `SemanticValidator` (1k & 4k) and 5-Pillar peak-memory benchmarks + Dyness definition & core optimization tests. |
| **Release Candidate & Version Bump** | [`release-prepare.yml`](../.github/workflows/release-prepare.yml) | Manual (`workflow_dispatch`) | Validates SemVer, optionally bumps version across `_version.py` & `pyproject.toml`, builds wheel + sdist + `SHA256SUMS.txt`, runs packaging/regression checks, uploads artifacts, and optionally opens `release/vX.Y.Z` PR. |
| **Build Windows Executables** | [`build-exe.yml`](../.github/workflows/build-exe.yml) | Push to `main`, tags `v*`, manual (`all`/`gui`/`cli`) | Builds standalone Windows x64 `DefFileGenerator-GUI.exe` + `deffilegen.exe` + ZIP + `SHA256SUMS.txt`, runs smoke tests, and publishes a GitHub Release on `v*` tags. |
| **Jules Auto-Merge** | [`jules-auto-merge.yml`](../.github/workflows/jules-auto-merge.yml) | `workflow_run` on successful `CI` | Safely enables squash auto-merge exclusively for same-repo, owner-authored Jules PRs after CI passes. |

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
