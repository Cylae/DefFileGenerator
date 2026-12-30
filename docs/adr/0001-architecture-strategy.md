# ADR-0001: Architecture Strategy — Deep Overhaul & Partial Replacement

- **Status:** Accepted (2026-12-29)
- **Baseline:** `baseline-pre-overhaul` (`486e8ac2`, `feat/range-consolidation`)
- **Strategy Verdict:** **`PARTIALLY REPLACE`** (Deep Overhaul on Python 3.11+ / `uv` / Strict `mypy` / Canonical IR v3)

---

## 1. Empirical Autopsy of Legacy Foundation (`486e8ac2`)

A full-repository forensic audit and baseline benchmark across `DefFileGenerator` revealed strong foundational assets alongside concrete Critical/High defects:

### Verified Assets
- **969 certified `production/` CSV + `.ini` golden pairs** passing 100% of the 5-Pillar audit (`validate_production.py` in ~0.50s for 100 files / 57,707 rows/s).
- **5,324 automated tests**, strict `mypy` (0 issues across 159 modules), `ruff` (0 lint/format issues across 742 files), and `bandit` (0 Medium/High findings across 64,675 LOC).
- **Rich Python document-ingestion ecosystem** (`pdfplumber`, `openpyxl`, `xlrd`, `lxml`, `defusedxml`, `PyYAML`).

### Verified Structural & Correctness Failure Modes
1. **Three Diverging Pipelines**: Core/CLI (`def_gen.py` + `core/compiler.py`), Autonomous Discovery (`discovery/document_extractor.py`, `register_normalizer.py`, `semantic_validator.py`, `definition_exporter.py`), and SunSpec/Vendors (`sunspec/generator.py`, `vendors/_base.py`) each re-implement type/endianness normalization, overlap detection, and CSV serialization with incompatible semantics (`DCBA` -> `CDAB` corruption in `definition_exporter.py`, bit-slice overlap false positives/negatives in `semantic_validator.py`, missing span overflow and multi-word overlap checks in `register_normalizer.py`).
2. **Classic `.ini` 64-Bit Silent Drop & Endianness Gaps**: `core/compiler.py` and `WebdynClassicBackend` silently fall back to `split_64bit=False` when any co-located register triggers a Classic layout skip, dropping all `U64`/`I64`/`F64` (`acc64`) registers while reporting `success=True`. `UNREPRESENTABLE_CLASSIC_SWAPS` was duplicated and incomplete (`FLOAT32_WB` missing), and `_sanitize_ini_field` did not neutralize `{`/`}` block terminators.
3. **Fail-Open Quarantine & Non-Determinism**: `ir_from_extracted_rows()` silently defaulted unrecognized types to `U16` and invalid FCs to `3` instead of quarantining to `unresolved_rows`. `IRModel.to_json()` and `IRJsonBackend` omitted `sort_keys=True`.
4. **Untrusted Parser DoS & Runtime `unittest.mock` Coupling**: `extract_from_yaml()` used unbounded `yaml.safe_load()` (alias bomb DoS), `extract_sunspec_model_dict()` lacked a global row cap across nested groups, `discovery/document_extractor.py` lacked HTML colspan/rowspan bounds and lossless CSV decoding, and 3 production runtime modules imported `unittest.mock` despite `DefFileGenerator.spec` excluding `unittest`.
5. **Web, CLI, Performance & CI/CD Gaps**: `/api/convert/batch` was omitted from `UPLOAD_PATHS` / `UploadRoute` (1,000-file multipart spool DoS), 12/14 Web POST routes lacked `Origin`/`Sec-Fetch-Site` CSRF checks, `/api/lab/simulate` allowed unbounded `repeat=None` without concurrency/deadline caps, CLI cold-start took **1,375.4 ms**, `DefinitionCompiler.compile_rows()` performed 8 `fsync()` staging writes per compile (**362.14 ms**), and `.github/workflows/build-exe.yml` had a `${{ github.ref }}` shell injection alongside 5x CI duplication and `uv.lock` bypasses.

---

## 2. Comparative Architecture Evaluation

| Option | Correctness & Integrity | Ingestion Ecosystem | Security & Reliability | Maintainability & Testability | Deployment & CI/CD Parity | Verdict |
|---|---|---|---|---|---|---|
| **1. Python 3.11+ Deep Overhaul (`PARTIALLY REPLACE`)** | High: strict `mypy`, Pydantic IR v3, Decimal scaling, 5,324-test oracle | **5/5**: `pdfplumber`, `openpyxl`, `xlrd`, `defusedxml`, `lxml` native | High: fix all parser DoS, Web CSRF/spool, Classic INI, CI injection | High: single language, shared helpers, zero IPC boundary | **5/5**: `uv.lock`, PyInstaller EXEs, 969 golden pairs preserved | **SELECTED** |
| **2. Clean-Slate Rust/Go Rewrite (`FULLY REWRITE`)** | Very High (algebraic types) | **1/5**: No mature Rust/Go equivalent for messy PDF tables + legacy `.xls` + OOXML | High, but new parser bugs during rewrite | Medium: loses 5,324 regression tests; no `rustc`/`go` on host | Low: complete rewrite of CLI, FastAPI Web Studio, Tk GUI, 28 vendors | **REJECTED** |
| **3. Hybrid Rust Core + Python Workers (`PARTIALLY REPLACE`)** | High core, but IPC serialization friction | High (Python workers) | Medium: subprocess/IPC boundary + Windows packaging complexity | Low: dual-language build, FFI/IPC schema drift | Low: `rustc` unavailable on host; breaks single-venv `uv` workflow | **REJECTED** |
| **4. TypeScript/Bun + WASM Studio (`FULLY REWRITE`)** | Medium-High (TS types) | **2/5**: Weak PDF table & `.xls` ecosystem | Medium | Low: rewrites 64k LOC + 5,324 tests | Low: no `bun` on host; drops desktop GUI | **REJECTED** |

---

## 3. Decision & Public Contract Preservation

Commit to **`PARTIALLY REPLACE`**:
1. **Replace broken/divergent subsystems in place**: unify Classic INI swap guards, eliminate silent 64-bit drops, fix Discovery `DCBA` (`_WB`) & bit-slice/overlap validation, enforce fail-closed quarantine in `ir_from_extracted_rows()`, harden YAML/SunSpec/HTML/CSV parsers, remove runtime `unittest.mock`, close Web CSRF/spool/DoS gaps, optimize lazy CLI imports & in-memory staging, and prune/harden `.github/workflows/`.
2. **Preserve verified public & backward-compatibility contracts**:
   - Keep `DefFileGenerator.def_gen.Generator`, `DefinitionCompiler`, `deffilegen` CLI, FastAPI Web Studio, and `CustomTkinter` GUI entrypoints intact.
   - Preserve intentional legacy test contracts (`normalize_address_val("012") == "18"`, `normalize_type("float32 big endian") == "F32_WB"`).
   - Keep all **969 `production/`** CSV + `.ini` golden pairs intact (emit `WARNING` `ZERO_COEF_A` rather than `ERROR` on the 24 legacy production files with `CoefA = 0.000000`).
