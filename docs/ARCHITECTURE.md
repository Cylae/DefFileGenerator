# DefFileGenerator Architecture

DefFileGenerator converts equipment documentation into WebdynSunPM definitions and, for supported values, WebdynSun companion files. Manufacturer-specific engines maintain device-level interpretation alongside the general document extractors and the SunSpec tooling.

## Data flow

```mermaid
flowchart LR
    Archive["Local source archive"] --> Extract["Extract tables and normalize register records"]
    Local["Operator-supplied documents"] --> Extract
    Extract --> Stage["generated_definitions/ or explicit output"]
    Stage --> Enrich["Apply supported SunPM tags"]
    Enrich --> Tagged["tagged_definitions/"]
    Tagged --> Verify["Validate definition and review source evidence"]
    Verify --> Production["production/"]
    Production --> Library["Web Studio catalog"]
    Legacy["Definitions/"] --> Library
    Production --> Bundle["Partner delivery bundles"]
    Production --> History["Version snapshots when committed"]
```

The diagram shows the maintenance workflow. CLI generators and manufacturer engines can write directly to explicitly selected destinations. Validation and promotion depend on the command or operator workflow.

| Responsibility | Entry point or implementation |
|---|---|
| CLI, desktop and web interfaces | `DefFileGenerator/main.py`, `DefFileGenerator/gui.py`, `web/app.py` and `web/static/` |
| Document extraction | `DefFileGenerator/extractor.py` and `DefFileGenerator/excel_modbus_extractor.py` |
| SunPM field normalization, CSV generation and schema checks | `DefFileGenerator/def_gen.py` |
| SunPM tag attribution and manufacturer-specific register maps | `DefFileGenerator/knowledge_miner.py` and `DefFileGenerator/*_definitions_engine.py` |
| WebdynSun companion generation and structural checks | `DefFileGenerator/webdynsun_ini.py` |
| SunSpec PICS relevance evaluation and generation | `DefFileGenerator/sunspec/` |
| Modbus discovery, retrieval and offline export | `DefFileGenerator/discovery/` and the `discover` CLI command |
| Catalog validation, consolidation and maintenance | `DefFileGenerator/production_governor.py`, `DefFileGenerator/range_consolidator.py` and `scripts/` |
| Content hashes and version history | `DefFileGenerator/versioning.py` for range ledgers and `DefFileGenerator/version_manager.py` for snapshots |

## Storage and provenance

The [project layout module](../DefFileGenerator/project_layout.py) resolves repository paths for the Web Studio and maintenance commands. The Web Studio serves one HTML page from `web/static/index.html`. Synthetic test inputs live with the tests. The manual battery scripts write their results under the ignored `build/test-batteries/` directory.

The canonical catalog layout is `<root>/<Manufacturer>/<Range>/`. Each range can contain `WebdynSunPM/`, `WebdynSun/`, `sources/` and `VERSIONS.json`. Published historical profiles keep their original filenames in paired `Legacy_*` ranges and remain distinct during source refresh and Generic consolidation. [Directory taxonomy](DIRECTORY_TAXONOMY.md)

The top-level `sources/` archive stores input documentation and includes a manifest with SHA-256 digests. The `sources/` directory inside a catalog range holds the local evidence for that range. A range README may record that the original manual was unavailable. The shared network location `\\WDN-FILES.WEBDYN.COM` is a read-only reference. Generated definitions, temporary files, and cache entries belong on local storage. [Source archive](../sources/README.md)

`production/` is the primary catalog for publication. Its catalog and provenance indexes are repository artifacts. Regenerate the machine catalog from existing paired directories with `python scripts/generate_definitions_catalog.py --production`. The Web Studio scans on-disk definitions and identifies a catalog entry by its library source and relative path. `Definitions/` serves the historical compatibility library. Generated, tagged and partner-specific outputs can differ in content or coverage from the production catalog. [Production catalog](../production/README.md)

Range `VERSIONS.json` files record per-output SHA-256 values and version history. The separate `definitions_history/` store contains content-addressed snapshots and their metadata. [Definition history](../definitions_history/README.md)

## Validation and release

- The production verifier checks CSV structure, encoding, names, addressing and tags. On a directory it also checks the placement of each discovered CSV, its same-stem INI and the range `sources/README.md`. [Production verifier](../scripts/validate_production.py)
- The WebdynSun encoder groups contiguous reads within a 32-unit coalescing limit. A supported individual value may use a larger request. The verifier enforces a 125-unit request-count ceiling and checks the full request span against the address space. [WebdynSun converter](../DefFileGenerator/webdynsun_ini.py)
- Review the CSV and INI against the model, register space, scaling, firmware and source evidence before publication. Structural validation addresses the serialized format. Equipment provenance and field verification are tracked separately. [Project organization](PROJECT_ORGANIZATION.md)
- The autonomous Modbus discovery audit records the verified scope, existing blockers and the proposed roadmap. The production library and partner bundles retain their own maintenance and acceptance workflow. [Autonomous discovery audit](audit/autonomous-modbus-discovery.md)

Tests live under `DefFileGenerator/tests/`. CI runs lint, formatting, type checks and the test suite. For verification commands and known catalog migration gaps, see the project organization guide. [CI workflow](../.github/workflows/ci.yml) · [Verification commands](PROJECT_ORGANIZATION.md#5-validation--maintenance-commands)
