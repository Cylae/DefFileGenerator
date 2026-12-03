# Apollo-Standard Validation Record: DefFileGenerator

This record documents earlier runs. For the December 2026 working tree and the migration to paired catalog directories, see the [current workspace audit](WORKSPACE_AUDIT_2026-12-03.md).

## 1. Test Environment & Execution Profile

- **Operating System**: Microsoft Windows 11 (x86_64)
- **Python Runtime**: CPython 3.15.0 (`.venv\Scripts\python.exe`)
- **Node Runtime**: Node.js (`node`)
- **Active Release**: `0.4.0` (`DefFileGenerator/_version.py`)
- **Starting Commit**: `346e4546` (`main`, clean working tree)

---

## 2. Baseline Verification Snapshot (Pre-Edit at `346e4546`)

| Gate | Exact Command | Result | Observed Output |
|---|---|---|---|
| **Ruff Lint** | `.\.venv\Scripts\ruff.exe check .` | `EXECUTED_FAIL` | 43 lint errors (`F401`: 24, `I001`: 9, `F841`: 4, `UP015`: 3, `F541`: 2, `B007`: 1) across `sma_definitions_engine.py`, `sunspec/*`, `web/app.py`, `scripts/*`, `tests/*` |
| **Ruff Format** | `.\.venv\Scripts\ruff.exe format --check .` | `EXECUTED_FAIL` | 18 files unformatted, 250 formatted |
| **Mypy Type Check** | `.\.venv\Scripts\mypy.exe DefFileGenerator web` | `EXECUTED_FAIL` | 1 error (`web\app.py:1079: error: Need type annotation for "registers"`) across 189 source files |
| **Bandit Security** | `.\.venv\Scripts\bandit.exe -r DefFileGenerator web -ll` | `EXECUTED_PASS` | 0 Medium/High issues across 61,269 LOC |
| **Pytest Full Suite** | `.\.venv\Scripts\python.exe -m pytest -q --tb=short` | `EXECUTED_FAIL` | 4,701 collected: 4,693 passed, **3 failed**, 5 skipped in 109.57s (`test_health_check`, `test_frontend_validity_download_and_stale_request_contracts`, `test_mypy_typecheck_passes`) |
| **Frontend Contracts** | `node DefFileGenerator/tests/interface_frontend_contracts.js web/static/app.js` | `EXECUTED_FAIL` | Exit 1 (`ReferenceError: localStorage is not defined` at `app.js:226`) |
| **Production 5 Pillars** | `.\.venv\Scripts\python.exe scripts/validate_production.py` | `EXECUTED_PASS` | 1,194 / 1,194 passed (note: `strict_crlf=False` at baseline) |
| **CLI Entrypoint** | `.\.venv\Scripts\python.exe -m DefFileGenerator --version` | `EXECUTED_PASS` | `deffilegen 0.4.0` (exit 0) |

---

## 3. Final Verified State Ledger (Post-Reorganization & Remediation)

| Gate | Exact Command | Result | Observed Output |
|---|---|---|---|
| **Ruff Lint** | `.\.venv\Scripts\ruff.exe check .` | `EXECUTED_PASS` | 0 lint errors across entire repository |
| **Mypy Type Check** | `.\.venv\Scripts\mypy.exe DefFileGenerator web --no-error-summary` | `EXECUTED_PASS` | 0 type errors across `DefFileGenerator` and `web` |
| **Bandit Security** | `.\.venv\Scripts\bandit.exe -r DefFileGenerator web -ll -q` | `EXECUTED_PASS` | 0 Medium/High security findings |
| **Frontend Contracts** | `node DefFileGenerator/tests/interface_frontend_contracts.js web/static/app.js` | `EXECUTED_PASS` | Exit 0 (`localStorage` guard & Discovery/tab DOM contracts verified) |
| **Pytest Full Suite** | `.\.venv\Scripts\python.exe -m pytest -q --tb=short` | `EXECUTED_PASS` | 4,855 passed, 0 failed, 5 skipped (external G-Drive / offline share paths), 351 subtests passed |
| **Targeted Meter & Dual-Format Suites** | `.\.venv\Scripts\python.exe -m pytest DefFileGenerator/tests/test_webdynsun_ini.py DefFileGenerator/tests/test_chint_dtsu666_json.py DefFileGenerator/tests/test_production_meters.py DefFileGenerator/tests/test_definitions_library.py -x --tb=short -q` | `EXECUTED_PASS` | 476 passed, 32 subtests passed |
| **Targeted Production & BOM Suites** | `.\.venv\Scripts\python.exe -m pytest DefFileGenerator/tests/test_utf8_without_bom_audit.py DefFileGenerator/tests/test_production_suite.py DefFileGenerator/tests/test_production_batteries.py -x --tb=short -q` | `EXECUTED_PASS` | 2,628 passed |
| **Packaging & Build Tests** | `.\.venv\Scripts\python.exe -m pytest DefFileGenerator/tests/test_packaging_and_entrypoints.py DefFileGenerator/tests/test_build_exe.py DefFileGenerator/tests/test_version_consistency.py -x --tb=short -q` | `EXECUTED_PASS` | 15 passed |
