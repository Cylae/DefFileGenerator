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
| CLI, desktop and web interfaces | `DefFileGenerator/main.py`, `DefFileGenerator/gui.py`, `web/app.py` and `web/static/` |
| Document extraction | `DefFileGenerator/extractor.py` and `DefFileGenerator/excel_modbus_extractor.py` |
| SunPM field normalization, CSV generation and schema checks | `DefFileGenerator/def_gen.py` |
| SunPM tag attribution and manufacturer-specific register maps | `DefFileGenerator/knowledge_miner.py` and `DefFileGenerator/vendors/*.py` |
| WebdynSun companion generation and structural checks | `DefFileGenerator/webdynsun_ini.py` |
| SunSpec PICS relevance evaluation and generation | `DefFileGenerator/sunspec/` |
| Modbus discovery, retrieval and offline export | `DefFileGenerator/discovery/` and the `discover` CLI command |
| Catalog validation, consolidation and maintenance | `DefFileGenerator/production_governor.py`, `DefFileGenerator/range_consolidator.py` and `scripts/` |
| Content hashes and version history | `DefFileGenerator/versioning.py` for range ledgers and `DefFileGenerator/version_manager.py` for snapshots |

## Storage and provenance

The [project layout module](../DefFileGenerator/project_layout.py) resolves repository paths for the Web Studio and maintenance commands. The Web Studio serves one HTML page from `web/static/index.html`. Unit, integration, and browser tests live under `tests/`, and reusable sample inputs live in `examples/`.

The canonical catalog layout is `production/<Manufacturer>/<Range>/`, containing `WebdynSunPM/` (`.csv`), `WebdynSun/` (`.ini`), and `VERSIONS.json`. Published historical profiles keep their original filenames in paired `Legacy_*` ranges and remain distinct during source refresh and Generic consolidation.

The top-level `sources/<Manufacturer>/` archive holds deduplicated manufacturer source documents (zero duplicate SHA-256 blobs and zero EOL-only duplicate text files) indexed by `sources/MANIFEST.json`, `sources/README.md`, and `production/SOURCES.md`. The shared network location `\\WDN-FILES.WEBDYN.COM` is read-only. Temporary generated files, logs, and caches belong outside versioned directories. [Source archive](../sources/README.md) · [Production sources index](../production/SOURCES.md)

`production/` is the single canonical catalog for publication. Regenerate `production/README.md` and `production/CATALOG.json` with `python scripts/generate_definitions_catalog.py --production`. The Web Studio scans `production/` and identifies each entry by its library source and relative path. [Production catalog](../production/README.md)

Range `VERSIONS.json` files record per-output SHA-256 hashes and semantic version history. Optional local content-addressed snapshots can be managed with `deffilegen commit` / `history` / `diff` / `restore` (ignored `definitions_history/` by default).

## Validation and release

- The production verifier checks CSV structure, encoding, names, addressing and tags across `production/`, alongside same-stem companion `.ini` files and `VERSIONS.json`. [Production verifier](../scripts/validate_production.py)
- The WebdynSun encoder groups contiguous reads within a 32-unit coalescing limit. A supported individual value may use a larger request. The verifier enforces a 125-unit request-count ceiling and checks the full request span against the address space. [WebdynSun converter](../DefFileGenerator/webdynsun_ini.py)
- Review the CSV and INI against the model, register space, scaling, firmware and source evidence before publication. Structural validation addresses the serialized format; [the wiring guide](wiring-guide.md) documents physical deployment rules and field adapters.
- The [discovery specification](discovery-specification.md) documents the offline scaffold, constraints, and roadmap in `DefFileGenerator/discovery/`.
- Repository hygiene (`python scripts/dev_actions.py repo-hygiene` and `.githooks/pre-commit`) enforces SSOT source deduplication, zero tracked ignored/temporary files, per-directory size caps (`<= 100 KiB` in `tests/`, `<= 512 KiB` code/docs/scripts, `<= 2 MiB` production definitions, `<= 25 MiB` hard cap), zero binary fixtures in `tests/`, and clean test structure.

Tests live under [`tests/`](../tests/). CI runs lint, formatting, type checks, catalog integrity, security scans, and the test suite. [CI workflows guide](ci-workflows.md) · [CI workflow](../.github/workflows/ci.yml)
