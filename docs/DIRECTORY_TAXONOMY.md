# Repository Directory Taxonomy

Catalogs and delivery bundles use the same manufacturer, equipment range and target layout. Each root has a different purpose and may cover a different set of equipment. [Project organization](PROJECT_ORGANIZATION.md)

## Definition catalogs and delivery bundles

| Root | Role |
|---|---|
| `production/` | Primary publication catalog with `CATALOG.json`, `SOURCES.md` and a root inventory |
| `Definitions/` | Historical compatibility library and alternate Web Studio catalog |
| `generated_definitions/` | Staging for generated or imported definitions before full qualification |
| `tagged_definitions/` | Staging for definitions enriched with SunPM tags |
| `FoxESS_P3_H3_Pro_Definitions/` | FoxESS delivery bundle covering the P3/H3 Pro alongside the other FoxESS ranges carried in the bundle |
| `Dyness_DH_Series_Definitions/` | Dyness DH-series delivery bundle |
| `MarsRenewable_Definitions/` | Mars Renewable delivery bundle under the `MarsEnergy/` manufacturer directory |
| `X7_Definitions/` | X7 BESS delivery bundle |

A canonical range in any of these roots has the following layout.

```text
<root>/<Manufacturer>/<Range>/
├── WebdynSunPM/<PREFIX>_<Manufacturer>_<Range>_Generic.csv
├── WebdynSun/<PREFIX>_<Manufacturer>_<Range>_Generic.ini
├── VERSIONS.json
└── sources/
    ├── README.md
    └── <available manufacturer documentation and optional NOTES.md>
```

Generated Generic profiles use the range stem. A `Legacy_*` range retains the historical CSV and INI filenames. Its `sources/NOTES.md` records the originating Git commit, paths, and content hashes. Catalog maintenance preserves these ranges as standalone profiles and leaves their source material in place. The Generic generator uses its own source resolution. The source README records local provenance and may describe missing evidence. The range ledger tracks hashes and versions for the generated files. Use the actual directory and filename casing in paths. [Range versioning](../DefFileGenerator/versioning.py)

## Other repository areas

| Directory | Contents |
|---|---|
| `sources/` | Local archive of source manuals, workbooks, protocol data and parameter exports, with `MANIFEST.json` |
| `definitions_history/` | Content-addressed blobs, commit metadata and tags used by the definition history tooling |
| `DefFileGenerator/` | Python application, equipment engines, SunSpec, discovery and tests |
| `web/` | FastAPI application and the Web Studio page and assets under `static/` |
| `scripts/` | Build, validation, source import and maintenance commands |
| `docs/` | Architecture, formats, operating guides and audit records |
| `logs/audit_trail/` | JSONL audit events written by the audit logger |
| `DefFileGenerator/tests/fixtures/` | Checked-in synthetic data and edge cases, grouped under `stress/` and `torture/` |
| `scripts/test_batteries/` | Manual stress, torture and manufacturer-document runners |
| `build/test-batteries/` | Ignored output from the manual stress and torture runners |

Use `build/` for exploratory outputs. Retired scratch scripts and artifacts remain
available in Git history. Catalog mirrors, source attachments and the definition
history retain paths used by release tooling and provenance records.

## Source and compatibility rules

The staging catalogs use one top-level folder per verified manufacturer identity.
Imports with a range name or alternate spelling in the manufacturer field
are grouped under the canonical manufacturer. For example, the original
`SOLAX-X1-X3-GENERIC` import is archived under `SolaX/Legacy_X1-X3_Imported/`,
alongside the separate `SolaX/X1-X3/` profile. Historical filenames and their
definition bytes are preserved, and each moved range records its original path.

`DefFileGenerator/project_layout.py` resolves source files, staging directories, delivery bundles and catalog roots against the owning checkout. The Web Studio and repository maintenance scripts use these paths. Published catalog roots continue to define the relative paths used by download links and provenance records.

Vendor inputs used by the Dyness, FoxESS and Mars tests come from `sources/manuals/`. Synthetic fixtures are read from `DefFileGenerator/tests/fixtures/`. Manual battery commands place generated files in separate directories under `build/test-batteries/`. [Verification commands](PROJECT_ORGANIZATION.md#5-validation--maintenance-commands)

- Store source documents under `sources/`. The root archive supplies local source material. The per-range `sources/` directory records the evidence available with that range. Catalog discovery excludes range source CSVs from its definition results.
- Shared storage at `\\WDN-FILES.WEBDYN.COM` is read-only. Write generated outputs and temporary copies to local storage.
- Use the catalog root and the relative path together when selecting a definition in the Web Studio. Exact historical filenames can also resolve through the legacy filename lookup. Check the range and device identity when the catalog contains several variants.
- Compare output bytes, register coverage and source evidence before replacing a definition with a file from another catalog. Run the production verifier for format and companion-file checks. [Project organization](PROJECT_ORGANIZATION.md#5-validation--maintenance-commands)

## Released mirrors and archived variants

The ABB, Huawei, Kaco and Sungrow release suites identify profiles that carry the same published filename in all four catalogs. For each of these profiles, the production CSV and INI are the reference and both companion files must match byte for byte in the other catalogs. Independent staging profiles have distinct filenames.

When replacing a divergent mirror, preserve its original CSV and INI bytes under a dedicated `Legacy_*` range and give both filenames the same `_BeforePromotion` suffix. Its provenance notes identify the original paths and SHA-256 digests. A client that depends on a previous mapping must select the archived path explicitly after confirming the equipment and firmware. Apply the same review to promoted profiles before deploying them to hardware.
