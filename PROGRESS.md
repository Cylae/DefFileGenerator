# Engineering progress

> **CI-minutes budget:** GitHub Actions is capped at 2,000 minutes/month on the private repository. Keep CI lean without weakening gates and push once per milestone. See [`AGENTS.md`](AGENTS.md) §0 and [`docs/PROGRESS.md`](docs/PROGRESS.md).

- Baseline at `917b5b89` on Python 3.12.10 and Node 24.22.3. The CLI reported 0.5.0. The dependency lock resolved 61 packages. A separate empty environment installed 58 locked dependencies.
- The initial full run found undefined root variables in two vendor CLIs, a duplicate hygiene function and four formatting failures. Production validation passed 625 of 627 pairs. Two CSV renames left their unchanged INI companions under the canonical names.
- Parallel worktrees cover Modbus, document extraction and Web Studio. The integration branch owns the gatekeeper, catalog, CLI and evidence. See [the task graph](.autonomy/backlog.json) and [resume instructions](.autonomy/RESUME.md).

## 2026-12-14

- Integrated the three isolated streams into `autonomy/verified-hardening`. The catalog [audit](docs/catalog-audit.md) compares hashes, row counts and Classic output without writing into the dataset.
- A complete audit of 180,663 rows at revision 04b90f28 took 27.488 s. With per-audit caching it took 9.449 s on the same machine. Both reported zero errors, 832 warnings and 36,705 informational messages. Single runs are sensitive to machine load.
- Reproduced 23 initial integration failures. Fixed offset validation, batch collisions and worker limits, disabled placeholder handling and download parity. Independent review identified JSON bank conflicts, precision loss, unsupported Classic layouts and final ledger synchronization. The follow-up parser, API, Classic, corpus and batch selection passed 190 tests. Two compatibility failures in the first full suite led to stricter handling of duplicate supplied tags and restoration of the helper signature.
- [Bilingual manuals](docs/index.md) and [verification procedure](docs/verification.md).

- The first cold invocation stopped because a CSV change was still pending. The next cold pass revealed that the FoxESS manual uses N/A for a gain that does not apply. Explicit N/A now emits a diagnostic, while zero and non-finite divisors remain errors.
- Read-only SHA-256 verification matched all 360 manifest documents across 57 manufacturers. No source or knowledge dataset refresh was needed.

## Engineering report · Rapport de vérification

[Candidate evidence](.autonomy/DONE.json) · [Decision record](docs/adr/0001-verification.md) · [Bilingual documentation](docs/index.md)

Candidate `8381987b810000424292abbd51d6a09fe09fefac` · Windows · Python 3.12.10 · 2026-12-14

| Command | Result | Observed output |
|---|---|---|
| `.venv/Scripts/python.exe .autonomy/gatekeeper --clean-room` | EXECUTED_PASS | Exit 0, 10 outer gates, 12 verification checks, 28 verified tasks |
| `python .agent/skills/verification-and-e2e/scripts/verify_all.py --full` (cold runner with temporary JSON report) | EXECUTED_PASS | 3,749 passed, 7 skipped, 5 warnings in 408.73 s |
| `python scripts/validate_production.py` | EXECUTED_PASS | 627 / 627 passed |
| `python scripts/dev_actions.py docs-audit` | EXECUTED_PASS | PERSONAL_PATH_HITS=0, BROKEN_LOCAL_LINKS=0 |
| `python -m pytest -p no:cacheprovider -q tests/test_gatekeeper.py tests/test_manual_corpus.py tests/test_extractor.py tests/test_100_equipements_battery.py::test_live_extraction_foxess_industrial_pdf tests/test_paired_catalog_metadata.py --tb=short` | EXECUTED_PASS | 92 passed in 21.94 s |

**English.** Combined coverage reached 82.13%, including 5,168 of 6,836 branches (75.60%). The locked build installed successfully and converted and validated a meter outside the checkout. The previous cold run failed on the FoxESS gain marker, a Windows environment limit for an oversized pytest parameter ID and import formatting under the locked Ruff release. Short case names preserve the full hostile inputs. The final pass used a fresh environment. The seven optional tests requiring private manuals or shared directories were unavailable (EXTERNALLY_BLOCKED). Five warnings concerned test client deprecations and unsupported WMF drawings. Loopback simulation covers synthetic devices only. For an absent gain use JSON null or omit the field. Tabular manuals may use N/A. Zero gain is rejected.

**Français.** La couverture globale atteint 82,13 %, avec 5 168 branches couvertes sur 6 836 (75,60 %). Le paquet installé a converti et validé un compteur hors du dépôt. La passe précédente avait échoué sur la mention FoxESS, la limite Windows de longueur des identifiants de test et le formatage des imports avec la version verrouillée de Ruff. Les identifiants courts conservent les entrées de test intégrales. La dernière passe utilise un nouvel environnement. Sept tests facultatifs nécessitaient des manuels privés ou des répertoires partagés indisponibles. Les cinq avertissements concernent des interfaces de test dépréciées et des illustrations WMF non prises en charge. La simulation en boucle locale utilise uniquement des appareils synthétiques. Pour un gain absent, utilisez null en JSON ou omettez le champ. Les tableaux acceptent N/A. Un gain nul est refusé.

## 2026-12-14 (v2 — CI recovery, Web containment & vendor atomic writes)

Candidate `64c2540b7803a383b06dcdc58141f78f39aad427` on `autonomy/hardening-evolution-v2` · Windows · Python 3.12.10:

- Fixed `ruff format --check` failure in `web/app.py` (line 2130, introduced by PR #733 CodeQL autofix) that broke `CI` run `49215244012` on `origin/main` (`436a6de2`).
- Extended uniform library path-containment verification (`_ensure_library_path_contained`) across `inspect_library_file`, `_build_wiring_range_response`, `_build_companion_ini_response`, and `_build_paired_bundle_bytes` with escape-path tests in `tests/test_web_api.py`.
- Replaced in-place `open(..., "w")` writes with atomic `staged_text_output` in `DefFileGenerator/vendors/{classic,goodwe,sma,x7}.py` and added mid-write failure preservation tests in `tests/test_audit_wave2_regressions.py`.
- Cleared 3 duplicate legacy camelCase tags (`RealPower`, `CosPhi`, `GridFrequency`) in `BAT_FoxESS_G_MAX_Generic.csv` and synchronized companion `.ini`, `VERSIONS.json`, `CATALOG.json`, and `MANIFEST.json`.
- `.venv/Scripts/python.exe .autonomy/gatekeeper --clean-room`: `EXECUTED_PASS` (exit 0, 10/10 outer gates, 12/12 inner checks, 30/30 backlog tasks `VERIFIED`, 3,751 passed, 7 skipped, 82.49% combined coverage / 75.67% branch coverage, 627/627 5-pillar PASS).

## 2026-12-15 (v2.0 Edition — Virtual Modbus TCP Lab, Hostile-Manual Fuzz Corpus & Control-Plane Hardening)

Candidate `9562839c6d82368e75746b07caae4e37aafa93f0` on `autonomy/hardening-evolution-v2` · Windows · Python 3.12.10 ([ADR-0002](docs/adr/0002-virtual-modbus-lab-and-fuzz-corpus.md)):

- Implemented loopback `VirtualModbusServer` (`DefFileGenerator/virtual_lab/modbus_sim.py` + lazy package init) modeling Unit 1 Inverter (`STATUS`, `F32 P_AC`, `U64 E_TOT` + Classic `.ini` `split_64bit=True`), Unit 2 Smart Meter (`I16` SF, `F32` voltage, scaled `U16`, `address_offset=-1`), and Unit 3 Flagship BESS (`260` FC04 cell voltages + `80` offset temperatures), registered in `DefFileGenerator.spec` and `pyproject.toml`, verified by `tests/virtual_lab/test_closed_loop.py`.
- Implemented deterministic hostile-manual generator (`scripts/generate_hostile_manuals.py`, seeded SHA-256 mixing without `random` + deterministic XLSX `core.xml`/ZIP timestamps) and adversarial fuzz suite (`tests/fuzz/test_hostile_manuals_fuzz.py`).
- Hardened `.autonomy/` control plane (`.autonomy/README.md`, 8 `.autonomy/agents/*.md` specs, `--full` and `--check {audit-artifacts,sandbox,security-fuzz}`, cold `Virtual Modbus lab` gate in `Run.cold()`, `32`-task `backlog.json`).
- `.venv/Scripts/python.exe .autonomy/gatekeeper --clean-room`: `EXECUTED_PASS` (exit 0, 11/11 outer gates, 12/12 inner checks, 32/32 tasks `VERIFIED`, `3,760` passed, `7` skipped, `0` failed, `82.40%` combined / `75.45%` branch coverage, wheel SHA-256 `5bee03e6eb17e90e38314baab0c82197d5b58ddeed1c83334470435b6f784860`).

## 2026-12-15 (Full Integration, 9 New Manufacturers / 637 Pairs & Clean-Room Release Gate)

Candidate `1181a236033ee3be54f6cd81addb7af781012e6b` on `autonomy/hardening-evolution-v2` · Windows · Python 3.12.10:

- Integrated 7 unmerged worktree fix commits covering Studio SunSpec target validation (`web/sunspec.py`), serialized snapshot locking (`DefFileGenerator/version_manager.py`), optional desktop deps (`--extra gui`), extraction bank preservation, ledger identity protection (`def_gen.py`, `webdynsun_ini.py`, `io_utils.py`, `main.py`), `32 bit FP` / `ASCII (N bytes)` type normalization, `Format`-vs-`Type` disambiguation (`extractor.py`), read-only FC02/FC04 `CMD_*` guard (`knowledge_miner.py`), and placeholder unit stripping (`-`, `N/A`, `--`).
- Archived 13 manufacturer specifications under `sources/` (`379` documents across `69` manufacturers) and generated 10 certified SunPM/Classic definitions across 9 new manufacturers (`637` CSV/INI pairs / `146` manufacturers / `185,353` CSV data rows; `637 / 637` 5-Pillar PASS).
- `.venv/Scripts/python.exe .autonomy/gatekeeper --clean-room`: `EXECUTED_PASS` (exit 0, 11/11 outer gates, 12/12 inner checks, 37/37 backlog tasks `VERIFIED`, `3,907` passed, `7` skipped, `0` failed, `82.43%` combined / `75.90%` branch coverage `5,345 / 7,042`, wheel SHA-256 `49df2aba52a59cb3ed188e33b03cbc655c28a3bf0c8abd3df2bddaca4567bf72`).

## 2026-12-15 (Architecture Streamlining & Workspace Declutter)

- Extracted `DefFileGenerator/vendors/_base.py` (`ModbusRegisterDef`, `BaseVendorDefinitionsEngine`, `BaseCategoryVendorEngine`, `BaseProductionVendorEngine`, `BaseSearchVendorEngine` using atomic `staged_text_output`), registered it in `DefFileGenerator.spec`, refactored all 11 duplicate vendor engines (`abb`, `carlogavazzi`, `fronius`, `growatt`, `huawei`, `kaco`, `schneider`, `socomec`, `solaredge`, `solis`, `sungrow`), and added `tests/test_vendor_base_engine.py`.
- Modularized `web/app.py` by extracting the 23 Pydantic models into `web/schemas.py` and HTTP upload/security middleware into `web/middleware.py` with backward-compatible re-exports and dynamic size getters.
- Updated `docs/architecture.md`, `docs/fr/architecture.md`, and `scripts/README.md`; purged 10 stale worktrees, 10 obsolete local branches, disposable caches/outputs, and compacted `.git`.

## 2026-12-15 (Builder <-> Challenger Governance, Packaging Parity & Docs Alignment)

- Established the permanent Builder <-> Challenger multi-agent architecture: created [`.autonomy/CHALLENGE_PROTOCOL.md`](.autonomy/CHALLENGE_PROTOCOL.md) and [`.autonomy/challenge_ledger.json`](.autonomy/challenge_ledger.json), upgraded all 8 `.autonomy/agents/*.md` specs with the 6 mandatory H2 sections and live module paths, updated [`.autonomy/agents/roles.md`](.autonomy/agents/roles.md), normalized `.autonomy/backlog.json` (`owner_agent` & `challenger_agent != owner_agent`), and updated `.autonomy/README.md`, `.autonomy/RESUME.md`, `.autonomy/state.json`, and `AGENTS.md`.
- Hardened `.autonomy/gatekeeper_main.py` with in-memory `AGENT_REGISTRY` / `LEGACY_AGENT_ALIASES` / `DEFAULT_CHALLENGER`, `owner_agent != challenger_agent` DAG enforcement, `--check governance`, cold `Governance audit`, and a `75%` branch coverage floor (`--cov-fail-under=75` across `ci.yml`, `verify_all.py`, `gatekeeper_main.py`, and docs).
- Added `audit_governance` (`scripts/dev_actions.py governance-audit`) and same-file `#anchor` TOC validation in `audit_docs_and_paths`, synchronized `CLI_WEB_HIDDENIMPORTS` in `DefFileGenerator.spec` and `REQUIRED_WHEEL_FILES` across `scripts/dev_actions.py`, `verify_all.py`, and `.github/workflows/ci.yml`, and reconciled `README.md`, `README.fr.md`, `docs/catalog-audit.md` (`637` / `1,274` / `185,353` / `146`), `docs/development.md`, `docs/quickstart.md`, `docs/tags-reference.md`, `docs/security.md`, `docs/ci-workflows.md`, `.github/ISSUE_TEMPLATE/config.yml`, and `.agent/skills/{verification-and-e2e,worktree-parallel-dev}/SKILL.md`.

## 2026-12-16 (Astral Audit, Windows Atomic Retry & 6 New Official Equipment Definitions / 643 Pairs)

- Audited Astral toolchain (`uv 0.13.1` = `GO`, `Ruff 0.16.7` = `GO`, `ty 1.4.0` = `NO-GO`; retained `mypy 2.3.1`), resolved the 9 real narrowing diagnostics surfaced by `ty`, enabled 100% strict `mypy` across `DefFileGenerator/extractor.py` and `DefFileGenerator/excel_modbus_extractor.py`, added bounded Windows `PermissionError` retry in `DefFileGenerator/io_utils.py:_atomic_replace`, and added `T_FLOAT` / `T_STR<N>` normalization in `DefFileGenerator/def_gen.py`.
- Archived 6 official PDFs (`Vaisala_WXT530_Modbus_M212248EN.pdf`, `Finder_7M24_7M38_Modbus.pdf`, `Eastron_SDM120_Modbus_Protocol_V2.4.pdf`, `Circutor_CVM_C10_Manual.pdf`, `Circutor_CEM_C31_Manual.pdf`, `Janitza_UMG96-PA_Modbus_Address_List.pdf`) under `sources/` (`385` documents across `72` manufacturers) and generated 9 certified CSV/INI pairs (`Vaisala/WXT530`, `Finder/7M24`, `Finder/7M38`, `Eastron/SDM120_Modbus`, `Circutor/CVM_C10`, `Circutor/CEM_C31`, `Janitza/UMG96-PA`, `Janitza/UMG96RM`, `Janitza/UMG104`), bringing `production/` to `646` CSV/INI pairs (`1,292` files, `185,629` CSV rows, `148` manufacturers, `646 / 646` 5-Pillar PASS, zero stale `.ini` mismatches).

## 2026-12-16 (Canonical `catalog_service`, Wave 4 Official Catalog Expansion & 100% Golden Parity)

- Executed Stack Decision Gate (retained & evolved Python 3.12 + FastAPI + Vanilla JS stack; `uv 0.13.1` GO, `Ruff 0.16.7` GO, `ty 1.4.0` NO-GO / `mypy 2.3.1` strict across all `68` runtime modules).
- Shipped single canonical `DefFileGenerator/catalog_service.py` wired to both CLI (`deffilegen catalog {search,verify,regenerate-ini}`) and Web Studio API (`GET /api/catalog/search`, `GET /api/catalog/verify`) with full unit, CLI, and Web API interoperability tests (`tests/test_catalog_service.py`) and packaging SSOT registration.
- Archived 2 official primary PDFs in Wave 4 (`Siemens_SENTRON_PAC4200_System_Manual_A5E02316180B-03.pdf`, `Lufft_WS200_WS600_UMB_Operating_Manual_EN.pdf` -> `387` SHA-256 archived documents across `72` manufacturers) and added verified SunPM/Classic definitions `Siemens/SENTRON_PAC4200` (67 registers) and `Lufft/WS501_UMB` (54 registers), bringing `production/` to `648` CSV/INI pairs (`1,296` files, `185,750` CSV data rows, `148` manufacturers; `648 / 648` 5-Pillar PASS, `648 / 648` INI byte-parity, `1,292 / 1,292` pre-existing SHA-256 golden baseline parity).

## 2026-12-22 (Full Regeneration Matrix, 655/152 Catalog, Unique Wiring Illustrations & Project Polish)

- Executed the full double-pass regeneration matrix across all 18 vendor engines, 655 `production/` INIs, 24 `catalog/` pairs, and 394 `sources/MANIFEST.json` SHA-256 archives (`tests/test_massive_regeneration_matrix.py`), enriched `Shelly/Pro_3EM` (23 -> 69 registers), and certified 7 new official definitions (`Eastron/SDM230_Modbus`, `Eastron/SDM72D_M`, `Shelly/Pro_EM_50`, `Lovato/DMG_Series`, `Lambrecht/uSonic_Modbus`, `Moxa/ioLogik_E1242`, `Teltonika/RUTX11`), bringing `production/` to `655` CSV/INI pairs (`1,310` files, `185,893` CSV data rows, `152` manufacturers) and `sources/MANIFEST.json` to `394` documents across `77` manufacturers.
- Generated `655 / 655` unique per-equipment/reference wiring PNGs (`scripts/dev_actions.py refresh-wiring`) with on-demand Web Studio rendering (`web/wiring_bundle.py`), refreshed bilingual documentation & navigation (`README.md`, `README.fr.md`, `docs/index.md`, `docs/wiring-guide*.md`, `production/README.md`), and synchronized HD atlas plates & project hygiene.

## 2026-12-23 (Coherent Waves 1–10 Rebuild — 864/164 Catalog, Per-Vendor `README_DOC.md`, Wiring & Docs Overhaul)

- Executed Coherent Waves 1–10 on `feature/catalog-rebuild-20261223`, expanding `production/` to **`864` certified CSV/INI pairs (`1,728` files, `205,521` CSV data rows) across `164` manufacturers** backed by **`426` SHA-256 verified primary sources across `93` vendors** (`0` unmapped source vendors) and **`257` per-manufacturer `README_DOC.md` guides** (`93` in `sources/` + `164` in `production/`).
- Added deterministic full-pack rebuild (`scripts/rebuild_definitions.py`: `888` CSV / `881` INI / `111` lossless `classic-split64/` variants), **`864 / 864` unique per-reference wiring PNGs**, synchronized HD CAD plates, and overhauled `README.md`, `README.fr.md`, and `docs/*.md` for readability.

## 2026-12-25 (V2 Modular Clean Architecture, M1–M6 Hardening & Phase 0 Baseline on `feat/v1.0.0`)

Baseline `0bdd0aa0` (`feat/v1.0.0`, synced with `main` · Windows · Python `3.12.10`, [ADR-0003](docs/adr/0003-stack-and-toolchain-decision.md), [ADR-0004](docs/adr/0004-v2-modular-clean-architecture.md)):

- Completed the V2 modular decomposition (`DefFileGenerator/{core,extractors,semantics,cli,gui_parts}`, `vendors/data/*.json`, `web/services/`, `web/frontend/01..07_*.js`) and Milestones M1–M6 security, protocol-intelligence, INI coalescing, `DefinitionCompiler` + `QualityScorecard` (`DefFileGenerator/core/compiler.py`, `DefFileGenerator/core/protocol_intel.py`), and `>250`-register loopback hardening (`4eca105d..0bdd0aa0`).
- **Phase 0 Baseline Audit on `0bdd0aa0`** (before Phase 0 fixes):

| Gate / Command | Result | Observed Metrics |
|---|---|---|
| `verify_all.py --full` | `EXECUTED_FAIL` (`11/12` gates PASS) | `4,802` passed, **`1` failed** (`tests/test_gui.py::TestDefFileGenAppFallbackTkinter::test_fallback_on_conversion_success`), `7` skipped, `12` warnings; **`84.84%`** combined / **`78.16%`** branch / `87.63%` statement coverage; Ruff (`629` files), Mypy (`115` files under `DefFileGenerator` + `web`), Bandit (`47,814` LOC, `0` High/Medium), Production 5 Pillars (`864/864`), Web DOM (`224/224`), JS Contracts, UV Lock, Wheel PASS |
| `deffilegen catalog verify --json` | `EXECUTED_PASS` | `864/864` valid CSVs, `0` invalid/missing/stale |
| `deffilegen catalog regenerate-ini --check --json` | `EXECUTED_PASS` | `864/864` up-to-date, `0` stale/errors |
| `deffilegen audit production --json` | `EXECUTED_PASS` | `864/864` valid, `205,521` registers, `0` errors, `951` warnings (`944` `ADDRESS_OVERLAP`, `7` `LEGACY_TAG`), `44,333` infos |
| `python -m DefFileGenerator.virtual_lab.modbus_sim --self-test` | `EXECUTED_PASS` | `PASS`, `3` units, `346` signals verified |
| `scripts/dev_actions.py governance-audit` / `docs-audit` | `EXECUTED_PASS` | `GOVERNANCE_ISSUES=0`, `PERSONAL_PATH_HITS=0`, `BROKEN_LOCAL_LINKS=0` |

- **Phase 0 Fix (`5532d11f`)**: Fixed the pre-existing `TestDefFileGenAppFallbackTkinter::test_fallback_on_conversion_success` failure (`_tkinter.TclError: unknown option "-state"` on `CTkButton`) by pinning `_use_ctk` on `DefFileGenApp` and routing `DefFileGenerator/gui_parts/{convert_tab,validator_tab,templates_logs_tabs}.py` through `is_customtkinter_enabled()` in `DefFileGenerator/gui_parts/metadata.py` (`tests/test_gui.py`: `20/20` passed, `mypy`: `0` issues, Challenger `90d0cf27` sign-off, Gate 1 `12/12` PASS).

## 2026-12-25 — Phase 1: Canonical IR v3, Multi-Target Backends, Universal Extractors & Explainable Semantics (`28dc16eb`)

Integrated Phase 1 streams (`1A` `f980f69f`, `1B` `bd9c49ca`, `1C` `747422f7`, wiring `70269b3f`, Gate 1/2 repair `28dc16eb`) on `feat/v1.0.0` ([ADR-0005](docs/adr/0005-canonical-modbus-ir-and-multi-target-compiler.md)):

- **Stream 1A — Canonical Modbus IR v3 & Multi-Target Compiler**: Added 3-layer `SourceFact` / `IRRegister` / `IRModel` + `ir_schema_v3.json` (`DefFileGenerator/core/ir.py`) and 8 deterministic lowering backends under `DefFileGenerator/core/backends/` (`webdyn_sunpm`, `webdyn_classic`, `sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json`) wired into `DefinitionCompiler` and `deffilegen compile` / `run`, preserving CRLF, `windows-1252` round-trips, `--force`/source overwrite guards, and `sort_registers` + `deduplicate_policy="drop"` provenance alignment.
- **Stream 1B — Universal Document Extraction & OCR Gate**: Added first-class extractors for `.md` (`markdown.py`), `.html` (`html.py`), `.docx` (`docx.py`), `.yaml`/SunSpec JSON (`yaml_sunspec.py`), plus pluggable OCR (`ocr.py`, optional `.[ocr]` extra `pytesseract>=0.3.10`, and explicit `E_PDF_SCANNED_OCR_REQUIRED` gating on scanned raster PDFs).
- **Stream 1C — Explainable Semantic Engine & Metrological Validation**: Decomposed semantic matching into 8 domain packs under `DefFileGenerator/semantics/packs/` (`pv_inverter`, `bess_bms`, `meters_pq`, `weather_sensors`, `evse`, `hvac_thermal`, `drives_io`, `commands_status`), added `TagAttribution` confidence/evidence provenance, and enforced physical unit/type/FC metrology rules (`DefFileGenerator/semantics/metrology.py`).

| Gate / Command | Result | Observed Metrics (`28dc16eb`) |
|---|---|---|
| `verify_all.py --full` | `EXECUTED_PASS` (`12/12` gates PASS) | `4,853` passed, `0` failed, `10` skipped, **`84.14%`** coverage; Ruff (`659` files), Mypy (`141` source files), Bandit (`0` High/Medium), `uv lock --check` (`62` packages), Production 5 Pillars (`864/864`), Wheel `def_file_generator-0.5.0-py3-none-any.whl` PASS |
| `deffilegen catalog verify --json` | `EXECUTED_PASS` | `864/864` valid, `0` stale/invalid |
| `deffilegen catalog regenerate-ini --check` | `EXECUTED_PASS` | `864/864` `up_to_date` |
| `python -m DefFileGenerator.virtual_lab.modbus_sim --self-test` | `EXECUTED_PASS` | `PASS`, `3` units, `346` signals |
| `scripts/dev_actions.py governance-audit` / `docs-audit` | `EXECUTED_PASS` | `GOVERNANCE_ISSUES=0`, `PERSONAL_PATH_HITS=0`, `BROKEN_LOCAL_LINKS=0` |
| Gate 2 Reviewer + Challenger Sign-Off | `SIGNED_OFF` / `PASS` | All 5 extraction formats, 8 export backends, CRLF preservation, `windows-1252` round-trip, `--force`/source guards, and `sort_registers`+`deduplicate_policy="drop"` provenance alignment verified |

## 2026-12-25 — Phase 2: Virtual Modbus Lab, Fault Injection & Read-Only Live Prober (`a0cede6e`)

Integrated Phase 2 streams (`2A` `d3a866bd`, `2B` `551cd5c6`, integration & SSOT packaging `b0a0217c`, and cross-word `BITS` / `FC01-02` repair `a0cede6e`) on `feat/v1.0.0`:

- **Stream 2A — Generalized Virtual Modbus TCP Lab & Deterministic Fault Injection (`DefFileGenerator/virtual_lab/modbus_sim.py`, `fault_injection.py`)**: Expanded `VirtualModbusServer` to support FC01–FC04 and the complete WebdynSunPM type matrix (`BITS` including cross-word `bit_offset`, `U8`/`I8`, `U16`..`F64`, `_W`/`_B`/`_WB` endianness variants, `STRING`/`STR<N>`/`RAW`, `IP`/`IPV6`/`MAC`), plus 11 deterministic `FaultMode`s (`fault_injection.py`). Verified across all `888/888` catalog profiles (`864` `production/` + `24` `catalog/`) in `tests/virtual_lab/test_full_catalog_loopback.py`.
- **Stream 2B — Read-Only-by-Default Live Commissioning Prober & CLI (`DefFileGenerator/virtual_lab/live_prober.py`, `DefFileGenerator/cli/commands_lab.py`)**: Implemented `LiveProber` with read-only-by-default enforcement (`allow_writes=False`, `E_LIVE_READ_ONLY_VIOLATION`), target identity pinning, `N`/`N+1` + `ABCD`/`CDAB`/`BADC`/`DCBA` fingerprinting, live SunSpec discovery (`40000`/`40001`/`50000`), optional `.[rtu]` (`pyserial` / `E_RTU_DEPENDENCY_MISSING`), and CLI subcommands `deffilegen verify-live` and `deffilegen probe --sunspec`.

| Gate / Command | Result | Observed Metrics (`a0cede6e`) |
|---|---|---|
| `verify_all.py --full` | `EXECUTED_PASS` (`12/12` gates PASS) | `4,898` passed, `0` failed, `7` skipped, **`84.48%`** coverage; Ruff (`664` files), Mypy (`144` source files), Bandit (`0` High/Medium), `uv lock --check` (`63` packages), Production 5 Pillars (`864/864`), Wheel `def_file_generator-0.5.0-py3-none-any.whl` PASS |
| `tests/virtual_lab/test_full_catalog_loopback.py` | `EXECUTED_PASS` | `888/888` (`864` `production/` + `24` `catalog/`) closed-loop TCP CSV+INI verified across FC01–04 and all WebdynSunPM types |
| `DefFileGenerator/virtual_lab/fault_injection.py` | `EXECUTED_PASS` | All `11` deterministic `FaultMode`s verified |
| `python -m DefFileGenerator.virtual_lab.modbus_sim --self-test` | `EXECUTED_PASS` | `PASS`, `3` units, `346` signals |
| `deffilegen catalog verify --json` | `EXECUTED_PASS` | `864/864` valid, `0` stale/invalid |
| `scripts/dev_actions.py governance-audit` / `docs-audit` | `EXECUTED_PASS` | `GOVERNANCE_ISSUES=0`, `PERSONAL_PATH_HITS=0`, `BROKEN_LOCAL_LINKS=0` |
| Challenger Sign-Off (`CHG-2026-12-25-PHASE2-VIRTUAL-LAB-LIVE-PROBER`) | `SIGNED_OFF` / `PASS` | `virtual-lab` <-> `modbus-validator` (`3` rounds); read-only safety, target pinning, fingerprinting, SunSpec discovery, optional `.[rtu]`, and cross-word `BITS` (`bit_offset`) verified |

## 2026-12-25 — Phase 3: Web Studio v2 & Desktop GUI Parity (`11abe996`)

Integrated Phase 3 streams (`3A` `15e681d9`, `3B` `dd1f68f2`, integration & SSOT packaging `601c0a5c`, and Round 2->3 Challenger VETO-1/VETO-2/`delay_s` repairs `b5cbb0fa`, `11abe996`) on `feat/v1.0.0`:

- **Stream 3A — Web Studio v2 Modularization & Workbench (`web/routers/{convert,catalog,validation,inspector,lab,system}.py`, `web/services/`, `web/frontend/01..08_*.js`)**: Decomposed `web/app.py` into 6 focused FastAPI routers and `web/services/{documents,lab,library_cache,hooks}.py`, expanded frontend to 8 bundled modules (`219,563` bytes, `288` DOM IDs) adding inline spreadsheet editing, Classic INI packing visualizer, Catalog Quality Observatory (LRU cached), Side-by-Side Diff Workbench, Batch & Virtual Modbus Lab tab (`/api/lab/simulate`), EN/FR i18n, WCAG 2.1 AA accessibility, and Playwright browser E2E (`tests/test_web_playwright_e2e.py`).
- **Stream 3B — Desktop GUI Parity (`DefFileGenerator/gui_parts/`)**: Aligned the Desktop CustomTkinter/Tkinter GUI with `DefinitionCompiler` and decomposed `convert_tab.py` into `gui_parts/{convert_ui,convert_worker,convert_preview}.py`, alongside `scorecard_panel.py` (`QualityScorecard`), `catalog_browser_tab.py` (`Catalog Browser`), and `wiring_preview_dialog.py` (`Wiring Preview`).

| Gate / Command | Result | Observed Metrics (`11abe996`) |
|---|---|---|
| `verify_all.py --full` | `EXECUTED_PASS` (`12/12` gates PASS) | `4,924` passed, `0` failed, `7` skipped, **`84.76%`** coverage; `288` Web DOM IDs, `8` frontend modules (`219,563` bytes), Mypy (`158` source files / `31` Web+GUI files `0` issues), Bandit (`0` High/Medium), Production 5 Pillars (`864/864`), Wheel `def_file_generator-0.5.0-py3-none-any.whl` PASS |
| `tests/test_web_playwright_e2e.py` | `EXECUTED_PASS` | `1/1` PASS |
| `tests/test_gui.py` | `EXECUTED_PASS` | `28/28` PASS |
| `scripts/dev_actions.py governance-audit` / `docs-audit` | `EXECUTED_PASS` | `GOVERNANCE_ISSUES=0`, `PERSONAL_PATH_HITS=0`, `BROKEN_LOCAL_LINKS=0` |
| Challenger Sign-Off (`CHG-2026-12-25-PHASE3-WEB-STUDIO-GUI-PARITY`) | `SIGNED_OFF` / `PASS` | `cli-web-ux` <-> `adversarial-qa` (`3` rounds); Round 2->3 VETO-1 (`/api/convert` `DefinitionCompiler` alignment), VETO-2 (Classic INI packing breakdown parity), and `delay_s` / async batch cleanup / LRU quality cache fixes verified |
