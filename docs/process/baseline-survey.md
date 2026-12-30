# Stage 1 Process Baseline Survey (archived)

> **Correction (post-survey):** `docs/process/*` blueprints now exist on PR #736 / stack tip #738. Sections below that claim the tree is missing are historical (survey ran against a tip before or without those files). Stage 2 open questions in §7 remain valid inputs for `docs/analysis/*`.
>
> Source agent: Stage1 baseline survey (`bc-9988caca-7744-52aa-bdcc-3b5076235a26`).

---

**Repo:** `/workspace` (branch `cursor/stage1-process-blueprint-248d`)  
**Survey date:** 2026-12-30  
**Mandate:** `MANDATE.md` Stage 1 calls for `docs/process/*` blueprints; **that tree does not exist yet** (gap vs mandate).

---

## 1) Repo layout & entrypoints

**Top-level directories (functional)**
- `DefFileGenerator/` — core Python package (extraction, IR, compile, vendors, discovery, virtual lab, CLI façade)
- `web/` — FastAPI Web Studio + bundled `frontend/` → `static/` via `scripts/build_web_frontend.py`
- `production/` — canonical published catalog (`<Mfg>/<Range>/WebdynSunPM/*.csv`, `WebdynSun/*.ini`, `VERSIONS.json`)
- `sources/` — one archive copy per manufacturer document + `MANIFEST.json`
- `catalog/` — supplementary Gill/IMT catalog (24 configs), separate from `production/`
- `tests/` — ~190 test modules, fuzz under `tests/fuzz/`; `examples/` samples
- `scripts/` — `dev_actions.py` (local/CI parity), `validate_production.py`, catalog/wiring generators
- `.agent/skills/` — agent runbooks; `.autonomy/` — gatekeeper, challenge protocol, `state.json`
- `.github/workflows/` — 10 workflow YAML files (+ Dependabot, PR/issue templates)
- Root helpers: `generate_webdyn_def.py`, `doc_to_webdyn.py`, `build_exe.py`, `pyproject.toml`, `uv.lock`

**Package entrypoints (`pyproject.toml` scripts)**
- `deffilegen` → `DefFileGenerator.main:main` (CLI: convert, compile, run, catalog, discover, lab, quality, …)
- `deffilegen-gui` → `DefFileGenerator.gui:main` (CustomTkinter; `gui_parts/*`)
- `deffilegen-web` → `web.app:run_server_cli` (FastAPI; routers under `web/routers/`)

**DefFileGenerator internal map (high level)**
- `extractor.py` + `extractors/` — untrusted ingestion (PDF/Excel/CSV/HTML/MD/DOCX/YAML/OCR)
- `def_gen.py` — legacy `Generator` (row validation, SunPM CSV semantics)
- `core/` — IR v3 (`ir.py`, `ir_schema_v3.json`), `compiler.py` (`DefinitionCompiler`), 8 `backends/`
- `webdynsun_ini.py` — Classic `.ini` coalescing / SPLIT64
- `semantics/` — domain packs, metrology, tag attribution
- `vendors/` — manufacturer-specific maps + `data/*.json`
- `discovery/` — offline-first autonomous pipeline (orchestrator, semantic validator, exporter)
- `catalog_service.py`, `production_governor.py`, `range_consolidator.py` — catalog ops & 5 Pillars
- `sunspec/`, `virtual_lab/` — SunSpec + Modbus sim / live prober

---

## 2) CI workflows (`.github/workflows/`) — what they gate

| Workflow | Gates / produces |
|----------|------------------|
| `ci.yml` | **Main gate:** Ruff lint/format, Mypy, Bandit, CLI `--version`, `repo-hygiene`, `docs-audit`, `governance-audit`, `validate_production.py` (5 Pillars), `catalog verify --json`, oracle + hostile fuzz subset, web frontend bundle check, DOM/JS contracts, pytest + **≥75% branch coverage**; matrix Py 3.11–3.14; Windows smoke; **`clean-room` job** via `.autonomy/gatekeeper --clean-room` |
| `catalog-integrity.yml` | Production CSV/INI pairs, source hashes, wiring plates, FoxESS/X7 layouts, catalog metadata, doc paths |
| `security-and-codeql.yml` | `uv lock --check`, Bandit, `pip-audit`, workflow security guard, CodeQL (py + JS) |
| `pr-assistant.yml` | PR domain classification, version parity, companion `.ini` when `production/` CSVs change |
| `catalog-maintenance.yml` | Manual: audit/refresh-catalog/refresh-wiring; optional PR on `main` |
| `performance-and-stress.yml` | Weekly stress/torture/gigantic + SemanticValidator benchmarks |
| `release-prepare.yml` | Manual SemVer bump, wheel/sdist, release-check artifacts |
| `build-exe.yml` | Windows PyInstaller GUI+CLI on `main` / tags |
| `jules-auto-merge.yml` | Auto-merge eligible Jules PRs after CI |
| `zero-defect-hygiene.yml` | Git hooks (POSIX `sh -n`, LF, mode), workflow YAML invariants, hook/workflow policy |

**Local parity:** `scripts/dev_actions.py` (`quick`, `full`, `catalog`, `security`, `stress`, …) — documented in `docs/ci-workflows.md`.

---

## 3) Docs / process paths & ADRs

**Existing doc roots**
- `docs/architecture.md` — authoritative data-flow & module table (Mermaid)
- `docs/ci-workflows.md`, `development.md`, `verification.md`, `input-format.md`, `tags-reference.md`, `wiring-guide*.md`, `discovery-specification.md`, `catalog-audit.md`, `security.md`, `pqi.md`, `qualification-2026-12-28.md`
- `docs/fr/*` — French mirrors for several guides
- `docs/agents/domain.md`, `issue-tracker.md` — agent conventions (`.scratch/` tickets; **no root `GLOSSARY.md`** yet)
- `docs/images/` — wiring plates + `docs/images/ranges/` per-range diagrams
- `README.md`, `MANDATE.md`, `AGENTS.md`, `.autonomy/CHALLENGE_PROTOCOL.md`, `.autonomy/README.md`

**Missing vs MANDATE Stage 1**
- `docs/process/README.md`, `development-workflow.md`, `debugging-workflow.md`, `documentation-research-workflow.md`, `definition-generation-workflow.md` — **not present**
- `docs/analysis/*` — **not present** (Stage 2 dependency/case-study/benchmark docs)

**ADRs (`docs/adr/`)**
- `0001-verification.md` — verification strategy
- `0002-virtual-modbus-lab-and-fuzz-corpus.md`
- `0003-stack-and-toolchain-decision.md`
- `0004-v2-modular-clean-architecture.md`
- `0005-canonical-modbus-ir-and-multi-target-compiler.md` — IR v3 + 8 export backends; bridges discovery vs Webdyn action codes

---

## 4) Pipeline stages as implemented (extraction → IR → validate → serialize)

**A. Document → candidate rows (untrusted)**
- `Extractor.extract_file()` (`extractor.py`) → format plugins in `extractors/{pdf,excel,…}.py`
- Security bounds in `extractors/security.py` (size caps, zip/XML guards)
- `map_and_clean()` (`extractors/mapper.py`) — header inference, type/scale normalization, SunSSF, footnotes

**B. Rows → canonical IR v3**
- `ir_from_extracted_rows()` / `ir_from_csv_text()` (`core/ir.py`) — `SourceFact`, `IRRegister`, `IRModel`
- `ir_from_canonical_model()` — adapter from `discovery/models.py` (`CanonicalEquipmentModel`)
- ADR-0005 documents prior enum/action/endian mismatches between discovery and WebdynSunPM

**C. Validation & quality**
- Row/CSV validation inside `def_gen.Generator` (used by governor + compiler paths)
- `DefinitionCompiler.compile_rows()` (`core/compiler.py`) — builds validation report, `QualityScorecard`, optional virtual loopback
- `production_governor.verify_file_pillars()` — **5 Apollo Pillars** on `production/` CSVs
- `discovery/semantic_validator.SemanticValidator` — discovery pipeline gates (overlaps, OCR review, dispositions)
- `scripts/validate_production.py` — CI production sweep; CLI `deffilegen catalog verify`

**D. Serialize / multi-target export**
- `DefinitionCompiler` + `BackendRegistry` — `webdyn_sunpm`, `webdyn_classic`, `sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json`
- `webdynsun_ini.render_webdynsun_ini_from_rows()` — Classic INI (coalesce, SPLIT64, skip unusable types)
- Vendor fast-path: `vendors/*.py` can bypass generic extract for known families

**E. Catalog / provenance promotion**
- Layout: `project_layout.py`; ingestion governor in `production_governor.py`
- `catalog_service.py` — search/verify/regenerate-ini (CLI + `/api/catalog`)
- `scripts/dev_actions.py refresh-catalog` → `generate_definitions_catalog.py` updates `production/CATALOG.json`, `README.md`
- `discovery/orchestrator.py` — end-to-end discover→extract→validate→export with evidence + 3-tier SHA cache

**Parallel legacy vs modern paths:** Many `production/` assets were built via `def_gen.Generator` + manual curation; greenfield compile uses `DefinitionCompiler.compile_file()` (extract → map → `compile_rows`). Both must stay consistent per ADR-0005 adapters.

---

## 5) Pain points (AGENTS.md, tests, autonomy state, skips)

**Process / hygiene (AGENTS.md)**
- Strict micro-commit + immediate push; `gatekeeper --quick` pre-commit; no force-push `main`
- Builder≠Challenger governance (`governance-audit` enforces ledger + agent specs)
- Worktree/Antigravity constraints: no `extensions.worktreeConfig`, no sparse-checkout in worktrees
- SMB `\\WDN-FILES.WEBDYN.COM` read-only reference; tests must not mutate `sources/` / live `production/`
- Zero catalog divergences on `CMD_*` Action codes; 75% branch coverage floor; file size caps under `tests/`

**Operational backlog (`.autonomy/state.json`)**
- Vendor gaps: HYXI / OTMETRIC / POLIER sourcing triage
- Support-def crosscheck: large “missing/fuzzy” definition counts vs external R&D spreadsheet
- **Pillow CVE:** `EXTERNALLY_BLOCKED` (no `13.1.0` on PyPI; pin `>=13.0.0` in `pyproject.toml`)
- Retries on several `repair-*` backlog items (some ≥3 → architect/ADR escalation rule)

**Test / environment blocks**
- `tests/test_web_playwright_e2e.py` — EXTERNALLY_BLOCKED without Playwright/Chromium (offline agents)
- `PROGRESS.md` — seven optional tests need private manuals or shared dirs (EXTERNALLY_BLOCKED)
- Heavy suite (~49k LOC in `test_*.py` alone); CI runs broad matrix + clean-room rebuild

**Structural tensions**
- **321 / 969** production files tagged `legacy_unlinked` in `CATALOG.json` scorecard (provenance debt)
- Dual representations (raw dict rows vs IR v3 vs discovery canonical model) — documented in ADR-0005 but broad call-site coverage unclear without Stage 1 handoff doc
- `definitions_history/` present in workspace (should be git-ignored artifact; hygiene enforced in CI)

---

## 6) Provenance: `sources/MANIFEST.json` & `production/CATALOG.json`

**`sources/MANIFEST.json` (schema 2.0.0)**
- Top-level: `schema_version`, `last_updated`, `total_documents` (624), `total_manufacturers` (129), `total_unlinked_legacy_vendors` (37)
- `documents[]` entries: `document_id`, `manufacturer`, `category`, `document_role`, `range_or_family`, `title`, `filename`, `relative_path`, `file_format`, `size_bytes`, **`sha256`**, `protocol_details` (baud, FCs, address_base, word_order), `models_covered[]`, `definitions_generated[]`, `indexed_at`

**`production/CATALOG.json` (generated index)**
- Aggregates: `total_files` (969), `prefixes` (INV/MET/… counts), `manufacturers_count` (166), per-mfg counts
- `scorecard_summary.production` — avg QualityScorecard ~82.31, provenance mix (`verified_primary`, `sunspec_pics`, `legacy_unlinked`, …), overlap stats
- `legacy_range_aliases` — search aliases for renamed/consolidated ranges
- `definitions[]` — per-file record: `filename`, `path`, `prefix`, `manufacturer`, `model`, `registers`, `size_bytes`, embedded `quality_scorecard`, `source_provenance_status`
- Role: Web Studio library scan + human audit dashboards; regenerated via `scripts/generate_definitions_catalog.py` / `dev_actions refresh-catalog` (not hand-edited)

**Related**
- Per-range `VERSIONS.json` under `production/`; optional CAS in `definitions_history/` via `deffilegen commit/history`
- `production/SOURCES.md`, `sources/README.md` — human provenance narrative
- Supplementary `catalog/<Mfg>/definitions.index.json` for Gill/IMT subset

---

## 7) Open Stage-2 study questions (docs vs code gaps)

1. **Stage 1 deliverable gap:** Write four `docs/process/*.md` + index — currently only specified in `MANDATE.md`, not in repo; must reconcile with existing `docs/architecture.md`, `.agent/skills/*`, and `AGENTS.md` without contradiction.
2. **Architecture selection (MANDATE Stage 2):** ADRs 0003–0005 describe incremental Python evolution, not the mandated “3–4 candidate” benchmark (Rust/Go hybrid, etc.); need `docs/analysis/architecture-comparison.md` + possible `0006` or superseding ADR.
3. **Single pipeline narrative:** Formal handoff boundaries between `def_gen.Generator`, `DefinitionCompiler`, `discovery/orchestrator`, and `vendors/*` — where is IR v3 mandatory vs optional today?
4. **Provenance at register granularity:** `SourceFact` in IR v3 vs production CSVs that lack per-row provenance; policy for backfill vs greenfield-only.
5. **Legacy_unlinked (321 files):** Acceptable for publication or migration program to `sources/` links + MANIFEST `definitions_generated`?
6. **GLOSSARY / domain SSOT:** `docs/agents/domain.md` expects root `GLOSSARY.md` — absent; Modbus terms scattered across `tags-reference.md`, skills, ADR-0005.
7. **Count drift:** MANIFEST `total_documents` (624) vs `state.json` fact “543 SHA-256 archived” — define authoritative counting rules for Stage 1 sourcing workflow.
8. **Externally blocked deps/tests:** Pillow CVE resolution path; Playwright in CI vs optional; private `\\WDN-FILES` and external R&D spreadsheets — document NOT_AVAILABLE boundaries.
9. **Stage 2 case-study matrix:** MANDATE lists acc64/endian/hostile PDF corpus — map to existing `tests/fuzz/test_hostile_manuals_fuzz.py`, `virtual_lab`, and fixture generation patterns.
10. **Clean-room vs dev install:** CI `gatekeeper --clean-room` vs default `.venv` editable install — document reproducible baseline for benchmarks (Stage 2 gate).

---

*End of baseline. No repository files were modified.*