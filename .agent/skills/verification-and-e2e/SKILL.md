---
name: verification-and-e2e
description: Run targeted and full regression tests, Ruff lint/format, Mypy type checks, Bandit security scans, Node.js frontend contract tests, and Apollo 5-Pillar production validation cleanly inside worktrees and sandboxes.
---

# Verification & End-to-End Quality Gates

Every change in `DefFileGenerator` must be verified against the active worktree using `.venv` and `PYTHONPATH` pinned to the worktree root.

- **Trigger**: Before any commit, merge, PR, or release candidate check (`--quick` for inner loop, `--full` for complete release gates).
- **Inputs**: Active repository or worktree root, `.venv` Python interpreter, and `PYTHONPATH` pinned to the target root.
- **Expected Result**: Exit code `0` across CLI version, Web DOM parity, JS contracts, Ruff lint/format, Mypy strict type checking, Bandit, the 5-Pillar audit of all catalog definitions, packaging checks, and pytest.
- **Failure Recovery**: Inspect the failing gate's log output, verify `PYTHONPATH` points to the active worktree, use sandbox-safe cache flags (`-p no:cacheprovider`, `--no-cache`, `--no-incremental --cache-dir`), and re-run the isolated gate after fixing the root cause.

---

## 1. One-Command Verification Runner (`verify_all.py`)

Use the bundled verification runner from the worktree (or repo) root:

```powershell
# Fast inner-loop gate (~15-30s): CLI, JS contracts, Ruff, Mypy, Bandit, fast regression tests
.\.venv\Scripts\python.exe .agent/skills/verification-and-e2e/scripts/verify_all.py --quick

# Full release gate: adds scripts/validate_production.py, wheel check, and full pytest + coverage
.\.venv\Scripts\python.exe .agent/skills/verification-and-e2e/scripts/verify_all.py --full
```

Inside a worktree, point to the root `.venv` Python:
```powershell
$env:PYTHONPATH = (Get-Location).Path
..\..\.venv\Scripts\python.exe .agent/skills/verification-and-e2e/scripts/verify_all.py --quick
```

`verify_all.py` automatically:
- Sets `PYTHONPATH` to the target repository/worktree root.
- Uses an isolated temporary directory for `mypy --cache-dir`, `COVERAGE_FILE`, and `pip wheel`, plus `-p no:cacheprovider` and `ruff --no-cache` so all gates pass even in read-only Windows sandboxes.
- Prints a summary table and exits non-zero if any gate fails.

---

## 2. Individual Gate Commands (Copy-Paste Reference)

Assume current directory is the repo or worktree root and `PYTHONPATH` is set to it:

| Gate | Command |
|---|---|
| **CLI Entrypoint** | `python -m DefFileGenerator.main --version` |
| **Ruff Lint** | `ruff check --no-cache .` |
| **Ruff Format** | `ruff format --check --no-cache .` *(also checks Python fenced blocks in `.md` files)* |
| **Mypy Strict Check** | `mypy --no-incremental --cache-dir "$env:TEMP\mypy_cache" DefFileGenerator web` *(POSIX: `"${TMPDIR:-/tmp}/mypy_cache"`)* |
| **Bandit Security** | `bandit -r DefFileGenerator web -ll` |
| **Frontend JS Contracts** | `node tests/interface_frontend_contracts.js web/static/app.js` |
| **5-Pillar Production Audit** | `python scripts/validate_production.py` |
| **Categorized Production Layout** | `python scripts/validate_production.py --check-layout` |
| **Catalog Documentation and Provenance** | `python scripts/dev_actions.py catalog` and `python scripts/dev_actions.py docs-audit` |
| **Fast Targeted Pytest** | `python -m pytest -p no:cacheprovider tests/test_version_consistency.py tests/test_build_exe.py tests/test_definitions_library.py tests/test_webdynsun_ini.py tests/test_5pillars_strict_certification.py` |
| **Full Suite + Coverage** | `python -m pytest -p no:cacheprovider --cov=DefFileGenerator --cov=web --cov-fail-under=70 --cov-report=term-missing` |

Run the layout audit on a staged rebuild with `python scripts/validate_production.py <local-candidate-directory> --check-layout`. Repeat it on `production/` after local promotion. Catalog validation reads the local checkout.

---

## 3. Wheel Packaging Verification

Verify the built wheel includes the `web/static/*` assets and root modules while excluding `tests/`:

```powershell
python -m pip wheel . --no-deps --wheel-dir "$env:TEMP\wheel_check"
```
*(On Linux/macOS, substitute `"${TMPDIR:-/tmp}/wheel_check"`.)*

---

## 4. Reporting Standard (`AGENTS.md` §7)

Classify every gate honestly in your final handoff:
- `EXECUTED_PASS` — ran on the final unedited code state and exited 0.
- `EXECUTED_FAIL` — ran and failed (include exact failing test/file).
- `EXTERNALLY_BLOCKED` — blocked by environment (e.g., offline SMB share `\\WDN-FILES.WEBDYN.COM` or restricted loopback socket).
- `NOT_APPLICABLE` — out of scope for the change.
