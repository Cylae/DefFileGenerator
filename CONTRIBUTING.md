# Contributing to DefFileGenerator

[Français](CONTRIBUTING.fr.md) · [Developer guide](docs/development.md) · [CI workflows](docs/ci-workflows.md) · [Maintainers](docs/maintainers.md)

This file is the GitHub entry point for contributors. Detailed commands live in the linked guides. Keep pull requests focused, preserve existing CLI flags and Webdyn file layouts, and ground every definition in official manufacturer documentation.

## Development setup

Requirements: Python 3.11 or newer, Git, [uv](https://docs.astral.sh/uv/), and Node.js 22+ for frontend contract tests.

```bash
git clone https://github.com/Cylae/DefFileGenerator.git
cd DefFileGenerator
uv sync --locked --extra dev --extra web --extra build
uv run --frozen python -m DefFileGenerator.main --version
git config core.hooksPath .githooks
```

A pip editable install is also documented in [docs/development.md](docs/development.md). Use a full checkout (not sparse) before catalog maintenance, the full test suite, or `repo-hygiene`. See [Lightweight checkout](docs/development.md#lightweight-checkout).

Optional extras: `gui` (CustomTkinter), `ocr` (Tesseract), `rtu` (pyserial), `e2e` (Playwright).

## Test and lint commands

Run these from the repository root with the project environment active:

| Gate | Command |
|---|---|
| Fast local gate | `python scripts/dev_actions.py quick` |
| Full local gate | `python scripts/dev_actions.py full` |
| Lint | `ruff check .` |
| Format | `ruff format --check .` |
| Types | `mypy DefFileGenerator web` |
| Security scan | `bandit -r DefFileGenerator web scripts -ll` |
| Tests | `python -m pytest -p no:cacheprovider` |
| Coverage floor | `python -m pytest -p no:cacheprovider --cov=DefFileGenerator --cov=web --cov-fail-under=75` |
| Docs links | `python scripts/dev_actions.py docs-audit` |
| Catalog | `python scripts/validate_production.py` and `python -m DefFileGenerator.main catalog verify --json` |
| Cold verification | `python .autonomy/gatekeeper --clean-room` |

The pre-commit hook runs `python .autonomy/gatekeeper --staged`. The 5-Pillar production audit is required whenever `production/` changes.

## Branch and pull request conventions

1. Branch from `main`. Keep one bug, feature, catalog slice, or isolated refactor per pull request.
2. Open the pull request against `main` and fill [`.github/PULL_REQUEST_TEMPLATE.md`](.github/PULL_REQUEST_TEMPLATE.md).
3. Do not force-push `main`. Do not commit caches, virtualenvs, `scratch/`, `definitions_history/`, or files larger than the repository size ceilings in [AGENTS.md](AGENTS.md).
4. Record user-facing changes under `## [Unreleased]` in [CHANGELOG.md](CHANGELOG.md).
5. Use the issue forms for [bugs](.github/ISSUE_TEMPLATE/bug_report.yml), [equipment requests](.github/ISSUE_TEMPLATE/new_equipment_definition.yml), and [features](.github/ISSUE_TEMPLATE/feature_request.yml).
6. Treat `\\WDN-FILES.WEBDYN.COM` as read-only. Never invent a Modbus address, type, scale factor, or function code.

Versioning follows [Semantic Versioning](https://semver.org/). The package version lives in `DefFileGenerator/_version.py` and `pyproject.toml`. Release steps are in [docs/releasing.md](docs/releasing.md).

## How CI works

Pushes and pull requests targeting `main` run [`.github/workflows/ci.yml`](.github/workflows/ci.yml): a clean-room gatekeeper job plus a Python 3.11–3.14 matrix (Ruff, Mypy, Bandit, docs-audit, governance-audit, 5-Pillar production validation, frontend contracts, pytest with branch coverage ≥ 75%).

Other workflows:

| Workflow | Role |
|---|---|
| [`catalog-integrity.yml`](.github/workflows/catalog-integrity.yml) | Catalog, sources, docs, and wiring integrity |
| [`security-and-codeql.yml`](.github/workflows/security-and-codeql.yml) | `uv lock`, Bandit, pip-audit, CodeQL |
| [`pr-assistant.yml`](.github/workflows/pr-assistant.yml) | Domain footprint, version parity, companion `.ini` |
| [`build-exe.yml`](.github/workflows/build-exe.yml) | Windows `.exe` build; publishes a GitHub Release on `v*` tags |
| [`release-prepare.yml`](.github/workflows/release-prepare.yml) | Manual SemVer bump, wheel/sdist, `release-check` |
| [`catalog-maintenance.yml`](.github/workflows/catalog-maintenance.yml) | Manual catalog/wiring refresh |
| [`performance-and-stress.yml`](.github/workflows/performance-and-stress.yml) | Weekly stress and benchmarks |
| [`jules-auto-merge.yml`](.github/workflows/jules-auto-merge.yml) | Auto-merge for eligible owner Jules PRs after CI |

Dependabot opens weekly grouped updates ([`.github/dependabot.yml`](.github/dependabot.yml)). The full matrix is described in [docs/ci-workflows.md](docs/ci-workflows.md).

## Security reports

Report vulnerabilities privately as described in [SECURITY.md](SECURITY.md). Do not open a public issue for a suspected vulnerability.
