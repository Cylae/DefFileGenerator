# ADR-0004: V2 Modular Clean Architecture

- **Status:** Accepted
- **Date:** 2026-12-23
- **Baseline:** `edf288f1` (`95` source files, `72,807` lines, `174` `C901 > 10` hotspots, `864` certified `production/` pairs, `24` `catalog/` pairs, `426` SHA-256 archived sources, `888` unique wiring PNGs)

---

## Context

`DefFileGenerator` evolved organically from single-script converters into a full multi-interface platform (CLI, FastAPI Web Studio, CustomTkinter GUI, 28 vendor engines, SunSpec, Discovery, Virtual Modbus Lab). While runtime correctness and test coverage (`85.37%`) are strong, maintainability suffered from monolithic modules (`classic.py` 5,486L, `goodwe.py` 4,576L, `carlogavazzi.py` 3,748L, `app.js` 3,208L, `sma.py` 3,178L, `knowledge_miner.py` 2,911L, `extractor.py` 2,876L, `def_gen.py` 2,837L, `gui.py` 2,396L, `main.py` 2,387L, `web/app.py` 1,771L), circular `import web.app as web_app` dependencies across `web/` routers, and `174` high-complexity (`C901 > 10`) functions.

## Decision

Execute a **7-phase V2 Clean Modular Architecture rebuild** on `v2/architecture-rebuild` while preserving **100% backward compatibility** via thin facade modules and **zero drift** on all `864` `production/` pairs, `24` `catalog/` pairs, `426` `sources/`, and `888` wiring PNGs:

1. **Phase 1 — `DefFileGenerator/core/` & `DefFileGenerator/semantics/`**: Decompose `def_gen.py` into `core/{models,sanitization,types_and_addresses,validator,csv_writer}.py` and `knowledge_miner.py` into `semantics/{tags,rules,trainer,auditor}.py`, preserving `def_gen.py` and `knowledge_miner.py` as thin facades.
2. **Phase 2 — `DefFileGenerator/extractors/`**: Decompose `extractor.py` into bounded archive/Excel/PDF/CSV/XML/JSON/normalization modules and unify shared extraction utilities with `discovery/`.
3. **Phase 3 — `DefFileGenerator/cli/`**: Decompose `main.py` into `cli/{app,commands_convert,commands_catalog,commands_ops}.py` with thin `main.py` facade.
4. **Phase 4 — `DefFileGenerator/vendors/` Registry & Data Externalization**: Externalize giant inline register tables (`classic.py`, `goodwe.py`, `carlogavazzi.py`, `sma.py`, `sunspec/models_registry.py`) into validated JSON/module data with unified engine dispatch.
5. **Phase 5 — Web Studio Backend & Frontend Modularization**: Eliminate `18` circular `import web.app as web_app` edges via shared `web/services/` + `web/deps.py`, and split `web/static/app.js` into modular ES/source files under `web/frontend/`.
6. **Phase 6 — Desktop GUI (`DefFileGenerator/gui_parts/`) & Tooling (`scripts/`)**: Split `gui.py` into `gui_parts/` tabs/workers and streamline `scripts/dev_actions.py`.
7. **Phase 7 — Static Quality, Complexity & Full Release Verification**: Eliminate `RUF100` unused `# noqa`, drive down `C901` complexity hotspots, pass `verify_all.py --full`, `release-check`, and Challenger gatekeeper signoff.

## Consequences

- Every new submodule under `DefFileGenerator/` is registered in [`DefFileGenerator.spec`](../../DefFileGenerator.spec) (`collected_hiddenimports`) and locked under strict `mypy` in [`pyproject.toml`](../../pyproject.toml).
- Legacy entrypoints (`deffilegen`, `doc_to_webdyn.py`, `generate_webdyn_def.py`, `DefFileGenerator.def_gen`, `DefFileGenerator.knowledge_miner`) remain 100% functional without breaking any existing test or downstream caller.
