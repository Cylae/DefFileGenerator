# DefFileGenerator Architecture

DefFileGenerator converts equipment documentation into WebdynSunPM definitions and, for supported values, WebdynSun companion files. Manufacturer-specific engines maintain device-level interpretation alongside the general document extractors and the SunSpec tooling.

## Data flow

```mermaid
flowchart LR
    Sources["Deduplicated sources/<Manufacturer>/"] --> Extract["Extract tables and normalize register records"]
    Local["Operator-supplied documents"] --> Extract
    Extract --> Vendors["DefFileGenerator/ (core + vendors/)"]
    Vendors --> Production["production/<Mfg>/<Range>/"]
    Production --> Library["Web Studio catalog (/api/library)"]
    Production --> Bundle["Partner delivery bundles"]
    Production --> History["Optional local CAS history (definitions_history/)"]
```

The diagram shows the maintenance workflow. CLI generators and manufacturer engines can write directly to explicitly selected destinations. Validation and promotion depend on the command or operator workflow.

| Responsibility | Entry point or implementation |
|---|---|
| CLI, desktop and web interfaces | `DefFileGenerator/main.py` (`DefFileGenerator/cli/`, including `commands_lab.py` for `verify-live` & `probe --sunspec`), `DefFileGenerator/gui.py` (`DefFileGenerator/gui_parts/{convert_ui,convert_worker,convert_preview,catalog_browser_tab,scorecard_panel,wiring_preview_dialog,convert_tab,validator_tab,templates_logs_tabs,metadata}.py`), `web/app.py`, `web/routers/{convert,catalog,validation,inspector,lab,system}.py`, `web/middleware.py`, `web/schemas.py`, `web/services/{documents,lab,library_cache,hooks}.py`, `web/sunspec.py`, `web/versions_discovery.py`, `web/wiring_bundle.py`, `web/frontend/01..08_*.js` (`scripts/build_web_frontend.py`) and `web/static/` |
| Document extraction | `DefFileGenerator/extractor.py` (`DefFileGenerator/extractors/`: PDF, Excel, CSV, XML, JSON, `.md`, `.html`, `.docx`, `.yaml`, SunSpec JSON, and pluggable OCR via optional `.[ocr]` extra / `E_PDF_SCANNED_OCR_REQUIRED`), `DefFileGenerator/excel_modbus_extractor.py`, and `DefFileGenerator/pdf_parser.py` |
| SunPM field normalization, Canonical IR v3 & multi-target compilation | `DefFileGenerator/def_gen.py` (`DefFileGenerator/core/`), `DefFileGenerator/core/ir.py` (stable facade over `ir_types.py`, `ir_models.py`, `ir_schema.py`, `ir_parse.py`, `ir_ingest.py`, `ir_webdyn.py`, `ir_adapters.py`; `SourceFact`, `IRRegister`, `IRModel`, `ir_schema_v3.json`), `DefFileGenerator/core/backends/` (8 lowering backends: `webdyn_sunpm`, `webdyn_classic`, `sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json`), `DefFileGenerator/core/compiler.py` (`DefinitionCompiler`, `QualityScorecard`), and `DefFileGenerator/core/protocol_intel.py` |
| Explainable SunPM semantics, metrology & manufacturer register maps | `DefFileGenerator/knowledge_miner.py`, `DefFileGenerator/semantics/` (8 domain packs under `semantics/packs/`, `TagAttribution`, and physical unit/type/FC validation in `metrology.py`), `DefFileGenerator/vendors/_base.py`, `DefFileGenerator/vendors/*.py`, and `DefFileGenerator/vendors/data/*.json` |
| WebdynSun companion generation and structural checks | `DefFileGenerator/webdynsun_ini.py` |
| Equipment wiring diagrams | [Shared renderer](../DefFileGenerator/wiring_illustrations.py) used by [Web Studio](../web/wiring_bundle.py) and the [batch generator](../scripts/generate_wiring_illustrations.py) |
| SunSpec PICS relevance evaluation and generation | `DefFileGenerator/sunspec/` (`sunspec/data/models.json`) |
| Modbus discovery, retrieval and offline export | `DefFileGenerator/discovery/` and the `discover` CLI command |
| Virtual Modbus lab & live commissioning prober | `DefFileGenerator/virtual_lab/modbus_sim.py` (stable facade over `register_codec.py`, `sim_server.py`, `sim_client.py`, `definition_pollers.py`, `loopback_verify.py`, `sim_self_test.py`; `VirtualModbusServer` across `FC01`–`FC04` & all WebdynSunPM types), `DefFileGenerator/virtual_lab/fault_injection.py` (`11` deterministic `FaultMode`s), and `DefFileGenerator/virtual_lab/live_prober.py` (stable facade over `live_engine.py`, `live_verify.py`, `modbus_transport.py`, `modbus_crc.py`, `live_results.py`, `live_errors.py`, `live_constants.py`; read-only `allow_writes=False` / `E_LIVE_READ_ONLY_VIOLATION`, target pinning, `N`/`N+1` + `ABCD`/`CDAB`/`BADC`/`DCBA` fingerprinting, live SunSpec discovery `40000`/`40001`/`50000`, optional `.[rtu]` `pyserial` / `E_RTU_DEPENDENCY_MISSING`) |
| Catalog search, provenance, verification & INI sync | `DefFileGenerator/catalog_service.py` (shared canonical core behind `deffilegen catalog {search,verify,regenerate-ini}` and `/api/catalog/{search,verify}`), `DefFileGenerator/production_governor.py`, `DefFileGenerator/range_consolidator.py` and `scripts/` |
| Autonomous Builder <-> Challenger governance | [`.autonomy/CHALLENGE_PROTOCOL.md`](../.autonomy/CHALLENGE_PROTOCOL.md), [`.autonomy/gatekeeper_main.py`](../.autonomy/gatekeeper_main.py), [`.autonomy/challenge_ledger.json`](../.autonomy/challenge_ledger.json), [agent specs](../.autonomy/agents/roles.md) and ADRs ([0001](adr/0001-verification.md), [0002](adr/0002-virtual-modbus-lab-and-fuzz-corpus.md), [0003](adr/0003-stack-and-toolchain-decision.md), [0004](adr/0004-v2-modular-clean-architecture.md), [0005](adr/0005-canonical-modbus-ir-and-multi-target-compiler.md), [0006](adr/0006-sources-corpus-storage.md)) |
| Content hashes and version history | `DefFileGenerator/versioning.py` for range ledgers and `DefFileGenerator/version_manager.py` for snapshots |

## Storage and provenance

The [project layout module](../DefFileGenerator/project_layout.py) resolves repository paths for the Web Studio and maintenance commands. The Web Studio serves one HTML page from `web/static/index.html`. Unit, integration, and browser tests live under `tests/`, and reusable sample inputs live in `examples/`.

The canonical catalog layout is `production/<Manufacturer>/<Range>/`, containing `WebdynSunPM/` (`.csv`), `WebdynSun/` (`.ini`), and `VERSIONS.json`. Only canonical consolidated ranges are published under `production/`; `Legacy_*` ranges are prohibited by repository hygiene checks.

Store each manufacturer document once under `sources/<Manufacturer>/`. SHA-256 identifies the original archived bytes in `sources/MANIFEST.json`. The source and production indexes link to that copy, including when several ranges use the same manual. The shared network location `\\WDN-FILES.WEBDYN.COM` is read-only. [Source archive](../sources/README.md) · [Production sources index](../production/SOURCES.md)

`production/` is the single canonical catalog for publication. Regenerate `production/README.md` and `production/CATALOG.json` with `python scripts/generate_definitions_catalog.py --production`. The Web Studio scans `production/` and identifies each entry by its library source and relative path. [Production catalog](../production/README.md)

Range `VERSIONS.json` files record per-output SHA-256 hashes and semantic version history. Optional local content-addressed snapshots can be managed with `deffilegen commit` / `history` / `diff` / `restore` (ignored `definitions_history/` by default).

Keep small, intentional sample inputs in `examples/` or `tests/fixtures/`. Tests can read the canonical archive and should generate large synthetic inputs and output files in temporary directories. The Web Studio serves the published wiring plates from `docs/images/`. Generated per-range diagrams under `docs/images/ranges/`, maintenance reports, logs, caches, virtual environments, and editor settings are local artifacts. [Repository ignore rules](../.gitignore)

## Validation and release

- The production verifier checks CSV structure, encoding, names, addressing and tags across `production/`, alongside same-stem companion `.ini` files and `VERSIONS.json`. [Production verifier](../scripts/validate_production.py)
- The WebdynSun encoder groups contiguous reads within a 32-unit coalescing limit. A supported individual value may use a larger request. The verifier enforces a 125-unit request-count ceiling and checks the full request span against the address space. [WebdynSun converter](../DefFileGenerator/webdynsun_ini.py)
- Review the CSV and INI against the model, register space, scaling, firmware and source evidence before publication. Structural validation addresses the serialized format; [the wiring guide](wiring-guide.md) documents physical deployment rules and field adapters.
- The [discovery specification](discovery-specification.md) documents the offline scaffold, constraints, and roadmap in `DefFileGenerator/discovery/`.
- `python scripts/dev_actions.py repo-hygiene` checks the repository's tracked files against its source deduplication, artifact, size, and test rules. The pre-commit hook uses `--staged` to check the versions selected for the commit. [Pre-commit hook](../.githooks/pre-commit)
- `python scripts/dev_actions.py governance-audit` verifies the permanent Builder <-> Challenger protocol, 8-agent specs, `owner_agent != challenger_agent` separation, `DefFileGenerator.spec` module coverage, and `REQUIRED_WHEEL_FILES` parity across packaging scripts and CI.
- `python scripts/dev_actions.py docs-audit` verifies zero personal workstation paths and zero broken local/anchor Markdown links.

Tests live under [`tests/`](../tests/). CI runs lint, formatting, type checks, catalog integrity, governance and documentation audits, security scans, and the test suite (`>= 75%` branch coverage). [CI workflows guide](ci-workflows.md) · [CI workflow](../.github/workflows/ci.yml)
