# Developer Guidelines & Engineering Practices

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

# 2. Install editable package with dev, web, and build extras
pip install --upgrade pip
pip install -e ".[dev,web,build]"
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
| **Security Audit** | Bandit | `bandit -r DefFileGenerator web -ll` | Static security scanner for high/medium vulnerabilities |
| **Test Suite** | Pytest | `pytest` | Runs the automated test suite; an optional equipment corpus requires local manufacturer fixtures |
| **Test Coverage** | Pytest-Cov | `pytest --cov=DefFileGenerator --cov=web` | Measures runtime code; test modules are excluded from the coverage denominator |
| **Wheel Build** | Build / UV | `uv build` (or `python -m build`) | Verifies packaging contract and asset inclusions |

---

### Reproducible dependency installation

The checked-in `uv.lock` records the resolved dependency versions. Use `uv sync --frozen --extra dev --extra web` to reproduce that environment, then run checks with `uv run --frozen`. The `build` extra adds PyInstaller for Windows executables.

When the operating-system temporary directory is unavailable, use a writable workspace directory with `pytest --basetemp=work/pytest-temp`. Pytest deletes that directory before use, so choose a dedicated disposable path.

The wheel includes `generate_webdyn_def` and `doc_to_webdyn`, the CLI entry points, and web runtime assets. Validate imports from an installed wheel outside the source tree when changing package discovery; editable installs alone can conceal missing modules.

### Lightweight checkout

Start a new checkout for work on the application code. The partial clone keeps the branch's commit history and downloads file contents as they are needed. Sparse checkout keeps large data directories out of the working tree until you request them.

```bash
git clone --filter=blob:none --sparse --single-branch https://github.com/Cylae/DefFileGenerator.git
cd DefFileGenerator
git sparse-checkout set DefFileGenerator web docs examples scripts tests .agent .github .githooks
```

Fetch one manufacturer's source directory with `git sparse-checkout add sources/FoxESS`. Run `git sparse-checkout disable` before catalog maintenance, the full test suite, or the repository hygiene check. Those checks use the entire inventory, including `sources/` and `production/`.

The source archive accounts for most of a complete checkout. Git also retains the contents of earlier commits, including retired artifacts. A cleanup commit updates the files in the current tree. Partial clones download historical file contents on demand.

### Local production catalog rebuild

Use the complete checkout for a catalog rebuild. Copy applicable source documents from `\\WDN-FILES.WEBDYN.COM` to local storage in read-only mode. Keep canonical vendor originals under `sources/<Manufacturer>/`. Prepare any newly verified WebdynSunPM CSVs in a separate local override tree with paths in the form `<Manufacturer>/<Category>/<Range>/WebdynSunPM/<file>.csv`. For source-linked overrides, place the reviewed provenance in the range's `VERSIONS.json`.

```powershell
python scripts/rebuild_production.py --baseline production --output production-preview --sources sources
python scripts/validate_production.py production-preview --check-layout
```

Add `--overrides <local-directory>` to include verified changes. Choose a destination that does not exist and whose parent already exists. The rebuild validates the gateway pairs and generates manufacturer, category, and range READMEs, per-range version ledgers, and the machine-readable catalog. The optional `--sources` path defaults to the `sources/` directory next to the baseline. A local `--range-categories <json-file>` can specify category exceptions by `Manufacturer/Range`.

Keep the current catalog until the candidate passes validation and its changes have been reviewed. After replacing the local `production/` tree, refresh the indexes and check the final checkout.

```powershell
python scripts/dev_actions.py refresh-catalog
python scripts/validate_production.py --check-layout
python scripts/dev_actions.py docs-audit
```

New source-derived content requires explicit distribution approval before being sent to the public remote. [Storage and distribution policy](security.md#catalog-storage-and-distribution)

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
