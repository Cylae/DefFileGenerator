# ADR-0003: Stack Evolution and Astral Toolchain Audit (Phase 1)

- **Status**: Accepted
- **Date**: 2026-12-16
- **Scope**: Core runtime stack (`Python >= 3.11`) and Astral developer toolchain (`uv`, `ruff`, `ty`)

## Context

As part of the Principal Owner Mission, the repository's technology stack and developer toolchain were evaluated against three architectural options and empirical measurements on `START_SHA` (`09558c04`):

- **Option A**: Evolve and harden the existing Python 3.11+ stack (`DefFileGenerator/`, `web/`, `scripts/`).
- **Option B**: Hybrid architecture (compiled Rust/Go core + Python/Web frontends).
- **Option C**: Clean-slate rewrite in another language.

## Decision 1: Stack Selection (Weighted Matrix)

| Criterion | Weight | Option A (Python 3.11+) | Option B (Hybrid) | Option C (Rewrite) |
|---|---:|---:|---:|---:|
| Correctness & type/memory safety | 25% | 4.2 (strict mypy on 68 modules) | 4.6 | 4.8 |
| Ingestion ecosystem (PDF/Excel/CSV/XML/SunSpec) | 15% | 5.0 (`pdfplumber`, `openpyxl`, `xlrd`, `lxml`, `defusedxml`) | 3.0 | 2.0 |
| Windows & Linux install friction | 15% | 4.8 (`uv` + `pyproject.toml` + wheel) | 2.5 | 3.0 |
| Maintainability & contributor clarity | 15% | 4.6 (single language, 4,017 tests) | 2.5 | 2.0 |
| Batch performance | 10% | 4.2 (648-pair 5-pillar audit in ~3.8s) | 4.8 | 5.0 |
| CI reliability | 10% | 4.8 (Ubuntu 3.11–3.13 + Windows 3.12) | 3.0 | 2.5 |
| Migration cost & risk | 10% | 5.0 (zero rewrite risk) | 1.5 | 1.0 |
| **Weighted Total (out of 5.00)** | **100%** | **4.62** | **3.22** | **3.02** |

**Outcome**: **Option A** is selected. Python's document-ingestion ecosystem, 100% strict `mypy` coverage across all 68 runtime modules, and 4,017-test regression suite decisively outweigh any rewrite benefit.

## Decision 2: Astral Toolchain Audit (Measured on `START_SHA`)

| Tool | Version | Command & Raw Outcome | Verdict |
|---|---|---|---|
| `uv` | `0.13.1` | `uv lock --check` -> `Resolved 61 packages in 14ms` (exit `0`) | **GO** — keep `uv.lock` as canonical lockfile |
| `ruff` | `0.17.0` / `0.16.7` | `ruff check --no-cache .` & `ruff format --check --no-cache .` -> `291 files already formatted`, 0 issues (0.26s) | **GO** — keep as sole linter and formatter |
| `ty` | `1.4.0` | `uvx ty check --python .\.venv\Scripts\python.exe DefFileGenerator web` -> exit `1`, 18 diagnostics (4 `import-not-found` on legacy script-fallback `# type: ignore[import-not-found, no-redef]`, 5 `@contextmanager -> Iterator` deprecation warnings, 7 `customtkinter \| ttk` union/object diagnostics in `gui.py`, 2 real `extractor.py` issues at lines 133 and 1389); lacks per-module strict overrides parity with `pyproject.toml` | **NO-GO** as `mypy` replacement — retain strict `mypy 2.3.1` as primary type checker, and fix the valid `extractor.py`, context-manager annotation, and `gui.py` typing findings exposed by `ty` |
