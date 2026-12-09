# DefFileGenerator Architecture

DefFileGenerator converts equipment documentation into WebdynSunPM definitions and, for supported values, WebdynSun companion files. Manufacturer-specific engines maintain device-level interpretation alongside the general document extractors and the SunSpec tooling.

## Data flow

```mermaid
flowchart LR
    Sources["Deduplicated sources/<Manufacturer>/"] --> Extract["Extract tables and normalize register records"]
    Local["Operator-supplied documents"] --> Extract
    Extract --> Vendors["DefFileGenerator/ (core + vendors/)"]
    Vendors --> Production["production/<Manufacturer>/<Category>/<Range>/"]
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
| Catalog rebuild, validation, and consolidation | `scripts/rebuild_production.py`, `scripts/validate_production.py`, `DefFileGenerator/production_governor.py`, and `DefFileGenerator/range_consolidator.py` |
| Content hashes and version history | `DefFileGenerator/versioning.py` for range ledgers and `DefFileGenerator/version_manager.py` for snapshots |

## Storage and provenance

The [project layout module](../DefFileGenerator/project_layout.py) resolves repository paths for the Web Studio and maintenance commands. The Web Studio serves one HTML page from `web/static/index.html`. Unit, integration, and browser tests live under `tests/`, and reusable sample inputs live in `examples/`.

The canonical catalog layout is `production/<Manufacturer>/<Category>/<Range>/`. Each manufacturer, category, and range has a `README.md`. A range contains `WebdynSunPM/` (`.csv`), `WebdynSun/` (`.ini`), and `VERSIONS.json`. Repository hygiene checks limit publication to canonical consolidated ranges.

Store each manufacturer document once under `sources/<Manufacturer>/`. SHA-256 identifies the original archived bytes in `sources/MANIFEST.json`. The source and production indexes link to that copy, including when several ranges use the same manual. The catalog reads `\\WDN-FILES.WEBDYN.COM` as source material and writes to local storage. The user's explicit prior approval is required for any change on the server. [Source archive](../sources/README.md) · [Production sources index](../production/SOURCES.md) · [Repository policy](../AGENTS.md)

`scripts/rebuild_production.py` inventories an existing local catalog and optional verified CSV updates. It stages the categorized tree beside the requested destination and publishes the completed tree to that new local directory. It rebuilds the gateway pairs and version ledgers and writes the tiered READMEs and machine-readable index. Refresh the top-level indexes and archive provenance with `python scripts/dev_actions.py refresh-catalog` after local promotion. [Catalog rebuild instructions](development.md#local-production-catalog-rebuild)

The Web Studio scans `production/` and identifies each entry by its library source and relative path. An older production URL without the category resolves when exactly one current entry has the same manufacturer, range, and filename. [Production catalog](../production/README.md)

Range `VERSIONS.json` files record per-output SHA-256 hashes and semantic version history. Optional local content-addressed snapshots can be managed with `deffilegen commit` / `history` / `diff` / `restore` (ignored `definitions_history/` by default).

Keep small, intentional sample inputs in `examples/` or `tests/fixtures/`. Tests can read the canonical archive and should generate large synthetic inputs and output files in temporary directories. The Web Studio serves the published wiring plates from `docs/images/`. Generated per-range diagrams under `docs/images/ranges/`, maintenance reports, logs, caches, virtual environments, and editor settings are local artifacts. [Repository ignore rules](../.gitignore)

## Validation and release

- The production verifier checks CSV structure, encoding, names, addressing, tags, and same-stem companion `.ini` files. Use `--check-layout` to require categorized paths, READMEs at each tier, a `VERSIONS.json` ledger per range, and no orphan INIs. [Production verifier](../scripts/validate_production.py)
- The WebdynSun encoder groups contiguous reads within a 32-unit coalescing limit. A supported individual value may use a larger request. The verifier enforces a 125-unit request-count ceiling and checks the full request span against the address space. [WebdynSun converter](../DefFileGenerator/webdynsun_ini.py)
- Review the CSV and INI against the model, register space, scaling, firmware and source evidence before publication. Structural validation addresses the serialized format; [the wiring guide](wiring-guide.md) documents physical deployment rules and field adapters.
- The [discovery specification](discovery-specification.md) documents the offline scaffold, constraints, and roadmap in `DefFileGenerator/discovery/`.
- `python scripts/dev_actions.py repo-hygiene` checks the repository's tracked files against its source deduplication, artifact, size, and test rules. The pre-commit hook uses `--staged` to check the versions selected for the commit. [Pre-commit hook](../.githooks/pre-commit)

Tests live under [`tests/`](../tests/). CI runs lint, formatting, type checks, catalog integrity, security scans, and the test suite. [CI workflows guide](ci-workflows.md) · [CI workflow](../.github/workflows/ci.yml)
