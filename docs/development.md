# Developer Guidelines & Engineering Practices

[Français](fr/development.md) · [Cold verification](verification.md) · [Documentation](index.md)

<p align="center">
  <a href="../README.md"><b>README</b></a> •
  <a href="quickstart.md"><b>Quickstart</b></a> •
  <a href="architecture.md"><b>Architecture</b></a> •
  <a href="security.md"><b>Security</b></a> •
  <a href="ci-workflows.md"><b>CI Workflows</b></a>
</p>

---

## 🛠️ Environment Setup

To set up an isolated development environment with all required QA and build tooling:

```bash
# 1. Create and activate a virtual environment
python -m venv .venv
source .venv/bin/activate  # On Windows: .\.venv\Scripts\Activate.ps1

# 2. Install editable package with dev/web/build (+ pdf/imaging for full verification)
pip install --upgrade pip
pip install -e ".[dev,web,gui,build,pdf,imaging]"
```

---

## 🧪 Quality Assurance Commands

All code modifications must pass the established quality gates with zero errors before pull request submission:

| Check | Tool | Command | Description |
|---|---|---|---|
| **Linting** | Ruff | `ruff check .` | Checks syntax, imports, and static quality rules |
| **Formatting** | Ruff | `ruff format --check .` | Verifies adherence to Black/Ruff styling conventions |
| **Auto-Format** | Ruff | `ruff format .` | Automatically formats all Python code |
| **Type Checking** | Mypy | `mypy DefFileGenerator web` | Strict static type verification |
| **Security Audit** | Bandit | `bandit -r DefFileGenerator web scripts -ll` | Static security scanner for high/medium vulnerabilities |
| **Governance Audit** | Dev Actions | `python scripts/dev_actions.py governance-audit` | Verifies Builder <-> Challenger protocol, specs, backlog & packaging parity |
| **Docs Audit** | Dev Actions | `python scripts/dev_actions.py docs-audit` | Checks zero workstation paths and zero broken local/anchor Markdown links |
| **Test Suite** | Pytest | `pytest` | Runs the automated test suite; an optional equipment corpus requires local manufacturer fixtures |
| **Test Coverage** | Pytest-Cov | `pytest --cov=DefFileGenerator --cov=web --cov-fail-under=75` | Measures runtime code (75% branch floor); test modules are excluded from the denominator |
| **Wheel Build** | Build / UV | `uv build` (or `python -m build`) | Verifies packaging contract and asset inclusions |

---

### Range classification

Edit the packaged [range rules](../DefFileGenerator/vendors/data/range_consolidator.json) in a source checkout. The first matching rule wins within each list. Put specific models before broad families. FoxESS matches the full uppercase filename stem. Most other vendors match the uppercase model after the equipment prefix and manufacturer have been removed.

- Each object rule needs a destination `range` and at least one condition. Use nonempty arrays for `exact`, `any_of` and `all_of`. Use strings for `startswith`, `endswith` and `regex`. The simpler `generic_range_rules` entries are pairs of the form `[substring, range]`.
- Conditions are alternatives. To require every token from one list **and** at least one from another, pair `all_of` with `all_any_of` only.
- Use a single folder name for each destination. List ranges that must remain separate despite identical register data under `protected_intentional_ranges`.

The module checks the JSON at import and caches it. Start a fresh process after each edit. The first command should print `H3` without moving any files. The second runs the regression tests, including generation in temporary directories.

```bash
python -c "from DefFileGenerator.range_consolidator import canonical_range; print(canonical_range('FoxESS', 'INV_FoxESS_H3.csv'))"
python -m pytest -q tests/test_vendor_declarative_parity.py -k consolidator
```

### Reproducible dependency installation

The checked-in `uv.lock` records the resolved dependency versions. Use `uv sync --frozen --extra dev --extra web --extra build --extra pdf --extra imaging` to reproduce the full verification environment, then run checks with `uv run --frozen`. Security CI stays on `.[dev,web]` (no Pillow). Astral `uv` and `Ruff` are the primary package and lint/format tools (`GO`); Astral `ty` (`1.4.0`) was evaluated and rated `NO-GO` due to `customtkinter`, fallback import-ignore, and decorator false positives, so `mypy` (`>=1.10`, tested on `2.3.1`) remains the authoritative type checker. The `build` extra adds PyInstaller. Include `--extra gui` when building the themed desktop executable. The base CLI and the `web` extra work without CustomTkinter or darkdetect. Running the desktop command still requires Tk and uses standard Tk widgets when the `gui` extra is absent.

When the operating-system temporary directory is unavailable, use a writable workspace directory with `pytest --basetemp=work/pytest-temp`. Pytest deletes that directory before use, so choose a dedicated disposable path.

The wheel includes `generate_webdyn_def` and `doc_to_webdyn`, the CLI entry points, and web runtime assets. Validate imports from an installed wheel outside the source tree when changing package discovery; editable installs alone can conceal missing modules.

### Lightweight checkout

Start a new checkout for work on the application code. The partial clone keeps the branch's commit history and downloads file contents as they are needed. Sparse checkout keeps large data directories out of the working tree until you request them.

```bash
git clone --filter=blob:none --sparse --single-branch https://github.com/Cylae/DefFileGenerator.git
cd DefFileGenerator
git sparse-checkout set DefFileGenerator web docs examples scripts tests .agent .autonomy .github .githooks
```

Fetch one manufacturer's source directory with `git sparse-checkout add sources/FoxESS`. Run `git sparse-checkout disable` before catalog maintenance, the full test suite, or the repository hygiene check. Those checks use the entire inventory, including `sources/` and `production/`.

The source archive accounts for most of a complete checkout. Git also retains the contents of earlier commits, including retired artifacts. A cleanup commit updates the files in the current tree. Partial clones download historical file contents on demand.

---

## 🛡️ Testing Strategy

- **Deterministic & Network-Free**: All unit tests must execute deterministically without requiring internet or external server access.
- **End-to-End Pipelines**: Integration tests must cover the complete flow: document extraction $\rightarrow$ heuristic mapping $\rightarrow$ data normalization $\rightarrow$ overlap checks $\rightarrow$ atomic writing.
- **Regression Invariance**: Every bug fix must introduce a minimal reproducing test case in [`tests/`](../tests/).
- **Stress & Benchmark Testing**: Benchmark suites evaluate performance on large register maps (5,000+ registers) via [`scripts/dev_actions.py`](../scripts/dev_actions.py) (`python scripts/dev_actions.py stress`).
- **Dead-Code Auditing**: Run `vulture` periodically to detect dead code and unused imports:
  ```bash
  vulture DefFileGenerator web build_exe.py generate_webdyn_def.py --min-confidence 80
  ```

---

## 📜 Contribution Rules

1. **Single Responsibility**: Each pull request must address a single, well-defined bug fix, feature, or refactoring task.
2. **Backward Compatibility**: Preserve existing CLI flags, public programmatic APIs (`GeneratorConfig`, `generate_webdyn_definition`), and official WebdynSunPM CSV layouts.
3. **Memory Efficiency**: Always favor generator pipelines (`yield`) over large in-memory list allocations for rows and records. Never return a generator attached to an already closed file resource.
4. **Code Cleanliness**: Maintain zero warnings under `ruff` and `mypy`. Avoid committing transient caches (`.pytest_cache`, `.mypy_cache`, `dist/`, `build/`).

---

<p align="center">
  <a href="../README.md"><b>⬅ Back to README</b></a> •
  <a href="security.md"><b>Security Model ➡</b></a>
</p>
