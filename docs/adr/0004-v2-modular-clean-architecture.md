# ADR-0004: V2 Modular Clean Architecture

- **Status:** Implemented (2026-12-23)
- **Date:** 2026-12-23
- **Baseline:** `edf288f1` (`95` source files, `72,807` lines, `174` `C901 > 10` hotspots, `864` certified `production/` pairs, `24` `catalog/` pairs, `426` SHA-256 archived sources, `888` unique wiring PNGs)

---

## Context

`DefFileGenerator` evolved organically from single-script converters into a full multi-interface platform (CLI, FastAPI Web Studio, CustomTkinter GUI, 28 vendor engines, SunSpec, Discovery, Virtual Modbus Lab). While runtime correctness and test coverage (`85.37%`) are strong, maintainability suffered from monolithic modules (`classic.py` 5,486L, `goodwe.py` 4,576L, `carlogavazzi.py` 3,748L, `app.js` 3,208L, `sma.py` 3,178L, `knowledge_miner.py` 2,911L, `extractor.py` 2,876L, `def_gen.py` 2,837L, `gui.py` 2,396L, `main.py` 2,387L, `web/app.py` 1,771L), circular `import web.app as web_app` dependencies across `web/` routers, and `174` high-complexity (`C901 > 10`) functions.

## Decision

Execute a **7-phase V2 Clean Modular Architecture rebuild** on `v2/architecture-rebuild` while preserving **100% backward compatibility** via thin facade modules and **zero drift** on all `864` `production/` pairs, `24` `catalog/` pairs, `426` `sources/`, and `888` wiring PNGs:

1. **Phase 1 — `DefFileGenerator/core/` & `DefFileGenerator/semantics/`**: Decompose `def_gen.py` into `core/{models,sanitization,types_and_addresses,validator,csv_writer}.py` and `knowledge_miner.py` into `semantics/{tags,rules,trainer,auditor}.py`, preserving `def_gen.py` and `knowledge_miner.py` as thin facades.
2. **Phase 2 — `DefFileGenerator/extractors/`**: Decompose `extractor.py` into `extractors/{security,columns,excel,pdf,structured,mapper}.py` with bounded archive/PDF guards and thin `extractor.py` facade.
3. **Phase 3 — `DefFileGenerator/cli/`**: Decompose `main.py` into `cli/{metadata,commands_convert,commands_quality,commands_catalog,parser}.py` with thin `main.py` facade.
4. **Phase 4 — `DefFileGenerator/vendors/` & `DefFileGenerator/sunspec/` Data Externalization**: Externalize large inline register tables (`classic.py`, `goodwe.py`, `carlogavazzi.py`, `sma.py`, `sunspec/models_registry.py`) into validated JSON datasets (`sunspec/data/models.json`, `vendors/data/{classic,goodwe,sma,carlogavazzi}.json`) with PyInstaller `datas` bundling and 88/88 SHA-256 golden parity.
5. **Phase 5 — Web Studio Backend & Frontend Modularization**: Eliminate all `18` circular `import web.app as web_app` edges via shared `web/services/{library_cache,documents,hooks}.py`, and split `web/static/app.js` into 7 ordered modules under `web/frontend/01..07_*.js` with deterministic bundler `scripts/build_web_frontend.py --check`.
6. **Phase 6 — Desktop GUI (`DefFileGenerator/gui_parts/`)**: Split `gui.py` into `gui_parts/{metadata,convert_tab,validator_tab,templates_logs_tabs}.py` with thin `gui.py` facade.
7. **Phase 7 — Static Quality, Complexity & Full Release Verification**: Eliminate `RUF100` unused `# noqa` directives (enforced in `pyproject.toml`), wire frontend bundle sync check into CI, synchronize docs, and pass `.agent/skills/verification-and-e2e/scripts/verify_all.py --full` (followed by Web Studio CORS/CSP/hook unification and `_run_cli`/`_verify_ini_content`/`_convert_document` complexity decomposition).

## Delivered Outcomes

- **Monolith Reductions**: `def_gen.py` (2,837L → 738L), `knowledge_miner.py` (2,911L → 218L), `extractor.py` (2,876L → 406L), `main.py` (2,387L → 270L), `gui.py` (2,396L → 276L), `sunspec/models_registry.py` (3,076L → 183L), `vendors/classic.py` (5,486L → 334L), `vendors/goodwe.py` (4,576L → 570L), `vendors/sma.py` (3,178L → 1,319L), `vendors/carlogavazzi.py` (3,748L → 167L), `web/app.py` (1,771L → 1,099L).
- **Circular Imports (`web.app`)**: `18` → `0`.
- **Unused `# noqa` (`RUF100`)**: `119` (baseline) → `0` (enforced in Ruff lint config).
- **Complexity Hotspots (`C901 > 10`)**: `174` → `160`.

## Consequences

- Every new submodule under `DefFileGenerator/` is registered in [`DefFileGenerator.spec`](../../DefFileGenerator.spec) (`collected_hiddenimports`) and locked under strict `mypy` in [`pyproject.toml`](../../pyproject.toml).
- Legacy entrypoints (`deffilegen`, `doc_to_webdyn.py`, `generate_webdyn_def.py`, `DefFileGenerator.def_gen`, `DefFileGenerator.knowledge_miner`) remain 100% functional without breaking any existing test or downstream caller.
