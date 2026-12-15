---
name: worktree-parallel-dev
description: Reproducible virtual environment setup, isolated git worktree creation/cleanup, PYTHONPATH isolation, disjoint write boundaries, and manual conflict resolution for parallel DefFileGenerator development.
---

# Parallel Development with Git Worktrees

Use isolated `git worktree` checkouts so concurrent engineering streams never collide on working files, generated outputs, or Python module imports.

- **Trigger**: Spinning up or merging an isolated development stream, bootstrapping `.venv`, or cleaning up `.worktrees/*`.
- **Inputs**: Repository root path, unique branch/worktree `<slug>`, base commit SHA, and disjoint file ownership list.
- **Expected Result**: Active `.venv`, isolated `.worktrees/<slug>` with `PYTHONPATH` pinned to it, verified `verify_all.py` pass, clean merge, and zero leftover worktrees.
- **Failure Recovery**: If `.git/` is read-only inside a sandbox, run worktree commands outside the sandbox or use `worktree-manager` MCP tools; if Windows fails with `Filename too long` during checkout, pass `-c core.longpaths=true`; if `import DefFileGenerator` resolves to the root checkout instead of the worktree, re-pin `PYTHONPATH` to `<repo>\.worktrees\<slug>`.

---

## 1. Reproducible Environment Setup (`.venv`)

Run once from the main repository root:

### Windows (PowerShell)
```powershell
# Recommended (uv)
uv venv .venv
uv pip install -e ".[dev,web]"

# Standard Python venv
python -m venv .venv
.\.venv\Scripts\python.exe -m pip install --upgrade pip
.\.venv\Scripts\python.exe -m pip install -e ".[dev,web]"

# Configure Git hooks (.githooks), verify CLI startup, and run repo-hygiene
.\scripts\bootstrap.ps1
```

### Linux / macOS (Bash)
```bash
python3 -m venv .venv
.venv/bin/python -m pip install --upgrade pip
.venv/bin/python -m pip install -e ".[dev,web]"

# Configure Git hooks (.githooks), verify CLI startup, and run repo-hygiene
./scripts/bootstrap.sh
```

> [!NOTE]
> Worktrees share the root `.venv` interpreter. Do **not** create separate `.venv` folders inside `.worktrees/*`; instead, invoke the root `.venv` Python binary with `PYTHONPATH` pinned to your worktree.

---

## 2. Spinning Up an Isolated Worktree

> [!NOTE]
> Inside a restricted Windows sandbox where `.git/` is read-only, use the `worktree-manager` MCP tools (`worktree_add`, `worktree_remove`, `worktree_prune`) or run `git worktree` commands outside the sandbox.

### Windows (PowerShell)
```powershell
$slug = "feature-slug"
git -c core.longpaths=true worktree add ".worktrees/$slug" -b "wt/$slug"

# If Windows reports "dubious ownership" on the new worktree:
git config --global --add safe.directory "C:/path/to/DefFileGenerator/.worktrees/$slug"

Set-Location ".worktrees/$slug"
$env:PYTHONPATH = (Get-Location).Path
```

### Linux / macOS (Bash)
```bash
slug="feature-slug"
git worktree add ".worktrees/$slug" -b "wt/$slug"
cd ".worktrees/$slug"
export PYTHONPATH="$(pwd)"
```

---

## 3. Strict Isolation & Cache Rules

Because `.venv` has an editable install pointing at the main checkout, **forgetting `PYTHONPATH` silently imports code from the root repo instead of your worktree!**

1. **Always pin working directory and `PYTHONPATH`**:
   - PowerShell: `Set-Location "<repo>\.worktrees\<slug>"; $env:PYTHONPATH = "<repo>\.worktrees\<slug>"`
   - Bash: `cd "<repo>/.worktrees/<slug>" && export PYTHONPATH="$(pwd)"`
2. **Verify import resolution** before running tests:
   ```powershell
   ..\..\.venv\Scripts\python.exe -c "import DefFileGenerator; print(DefFileGenerator.__file__)"
   ```
   Confirm the printed path starts inside `.worktrees\<slug>`.
3. **Avoid writing caches into read-only or shared locations** (especially in Windows AppContainer sandboxes):
   - Pytest: `-p no:cacheprovider` (or `-o cache_dir="$env:TEMP\pytest_cache"`)
   - Ruff: `--no-cache` (note: `ruff format --check --no-cache .` also checks Python fenced code blocks inside Markdown files)
   - Mypy: `--no-incremental --cache-dir "$env:TEMP\mypy_cache"`
4. **Disjoint Write Boundaries**:
   - Read and edit **only** files inside your assigned worktree and owned file set.
   - Keep all test outputs inside `tmp_path` (`output_root=tmp_path`); never modify `sources/` or run `generate_all(REPO_ROOT)` against live `production/` during tests.
   - **Never** create, modify, overwrite, move, or delete files or folders on `\\WDN-FILES.WEBDYN.COM` (strictly read-only per `AGENTS.md`).

---

## 4. Merge & Conflict Resolution Protocol

Follow `AGENTS.md` Section 3 strictly:

1. **Inspect before merging**: Check `git status` and `git diff` in both the worktree and target branch (`main`).
2. **Never blindly accept "ours", "theirs", or "both"**:
   - Understand the exact intent and domain invariants of both sides.
   - Preserve 11-column WebdynSunPM schema rules, CSV sanitization, atomic writes (`staged_text_output`), and SunSpec architectural separation.
   - Manually rewrite ambiguous sections so both contracts hold.
3. **Verify immediately after merge**:
   ```powershell
   .\.venv\Scripts\python.exe .agent/skills/verification-and-e2e/scripts/verify_all.py --full
   ```

---

## 5. Worktree & Branch Cleanup

Only remove a worktree **after** its changes are merged or explicitly discarded:

```powershell
Set-Location "<repo>"
git worktree remove ".worktrees/$slug"
git branch -d "wt/$slug"
git worktree prune
```

*(If `.git/` is read-only to the sandbox, call `worktree_remove` and `worktree_prune` via `worktree-manager` or run cleanup outside the sandbox.)*
