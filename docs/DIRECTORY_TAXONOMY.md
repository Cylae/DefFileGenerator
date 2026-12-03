# Repository Directory Taxonomy

This document summarizes the canonical folder layout and governance rules of **DefFileGenerator**.
For the full technical specification (WebdynSunPM `.csv`, WebdynSun Classic `.ini`, FoxESS ranges, and `sources/` traceability), see:
-> **[`docs/PROJECT_ORGANIZATION.md`](PROJECT_ORGANIZATION.md)**

---

## Functional Domains Overview

```text
DefFileGenerator/
├── production/                      # Master certified catalog (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
│   ├── CATALOG.json                 # Machine-readable catalog index
│   ├── SOURCES.md                   # Source traceability matrix
│   └── README.md                    # Production governance guide
├── Definitions/                     # Historical compatibility mirror (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── generated_definitions/           # Parser raw staging (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── tagged_definitions/              # Semantically enriched staging (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── FoxESS_P3_H3_Pro_Definitions/    # Dedicated FoxESS delivery bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── Dyness_DH_Series_Definitions/    # Dedicated Dyness delivery bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── MarsRenewable_Definitions/       # Dedicated Mars Renewable bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── X7_Definitions/                  # Dedicated X7 BESS delivery bundle (<Manufacturer>/<Range>/{WebdynSunPM/, WebdynSun/, sources/})
├── sources/                         # Sealed raw source manuals (MANIFEST.json with SHA-256)
├── DefFileGenerator/                # Core Python package (def_gen, webdynsun_ini, extractor, governor, sunspec, discovery, tests)
├── web/                             # FastAPI Web Studio backend & frontend
├── scripts/                         # Validation, reorganization, and maintenance CLI tools
└── docs/                            # Technical documentation (`PROJECT_ORGANIZATION.md`, `ARCHITECTURE.md`, `audit/`)
```

## Governance Rules

1. **Per-Manufacturer, Per-Range & Dual-Target Structure**: Every equipment range across all definition roots resides in `<root>/<Manufacturer>/<Range>/` with separate target subdirectories `WebdynSunPM/` (`*_Generic.csv`) and `WebdynSun/` (`*_Generic.ini`), a dynamic `VERSIONS.json` SemVer ledger, and a co-located `sources/` subdirectory (`README.md` + optional `NOTES.md` wiring/protocol summary).
2. **Read-Only Network Share**: `\\WDN-FILES.WEBDYN.COM\Support\Equipementiers` is treated strictly as a read-only reference dataset unless explicit user write authorization is granted.
3. **5-Pillar + `.ini` Certification**: Every definition file under `production/` must pass `python scripts/validate_production.py` (CSV 5 Pillars + WebdynSun `.ini` structure + range `sources/`).
