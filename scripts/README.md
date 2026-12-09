# Engineering Toolbox & Automation Scripts

This directory centralizes operational scripts, validation utilities, web launchers, and repository maintenance tools for **DefFileGenerator**.

---

## Script Inventory

```text
scripts/
├── dev_actions.py                  # Unified local & CI developer action runner (quick, full, repo-hygiene, catalog, docs-audit, security, stress, scaffold-range, bump-version, release-check)
├── rebuild_production.py           # Build a new local categorized catalog from a baseline and verified changes
├── validate_production.py          # Validate CSVs, companion INIs, and the categorized layout (--check-layout)
├── verify_web_dom.py               # Static parity check: web/static/index.html vs all app.js DOM IDs
├── import_and_organize_sources.py  # Deduplicate, index & seal source manuals under sources/<Manufacturer>/ (MANIFEST.json)
├── generate_definitions_catalog.py # Regenerate production/README.md and production/CATALOG.json (--production)
├── generate_from_wdn_share.py      # Extract from a read-only equipment library into a local review directory
├── generate_wiring_atlas_plates.py # Render 6 flagship HD 2800x1640 CAD wiring plates under docs/images/
├── generate_wiring_illustrations.py # Generate local per-range topology diagrams (gitignored docs/images/ranges/)
├── run_web.py                      # Start the local FastAPI WebdynSunPM Studio server (--open supported)
├── build_exe.bat                   # Windows wrapper calling build_exe.py
├── launch_gui.bat                  # Windows launcher for pythonw -m DefFileGenerator.gui
├── bootstrap.ps1                   # PowerShell Git hooks & hygiene bootstrap script
└── bootstrap.sh                    # POSIX Bash Git hooks & hygiene bootstrap script
```

---

## Common Commands

```powershell
# List and run unified developer actions (mirrors GitHub Actions CI/CD workflows)
python scripts/dev_actions.py list
python scripts/dev_actions.py quick
python scripts/dev_actions.py catalog
python scripts/dev_actions.py docs-audit

# Audit production content, the categorized layout, and paired WebdynSun .ini files
python scripts/validate_production.py --check-layout

# Verify static HTML/JS DOM ID parity in web/static/index.html
python scripts/verify_web_dom.py

# Refresh production indexes and the source manifest from the local archive
python scripts/dev_actions.py refresh-catalog

# Generate local per-range wiring diagrams (gitignored) and launch Web Studio
python scripts/generate_wiring_illustrations.py
python scripts/run_web.py --open
```

## Production Catalog Rebuild

```powershell
python scripts/rebuild_production.py --baseline production --output production-preview --sources sources
python scripts/validate_production.py production-preview --check-layout
```

Use a new local output directory with an existing parent. Add `--overrides <local-directory>` to include verified source-derived CSVs in `<Manufacturer>/<Category>/<Range>/WebdynSunPM/`. The command generates paired definitions, version ledgers, manufacturer/category/range READMEs and `CATALOG.json`. After promoting the reviewed candidate locally, run `python scripts/dev_actions.py refresh-catalog` to refresh the production and source indexes. [Catalog workflow](../docs/development.md#local-production-catalog-rebuild)

Read `\\WDN-FILES.WEBDYN.COM` as a source library. Keep generated files and working copies on local storage and obtain explicit approval before distributing any new source-derived material to the public repository. [Storage and distribution policy](../docs/security.md#catalog-storage-and-distribution)
