# Engineering Toolbox & Automation Scripts

This directory centralizes operational scripts, validation utilities, web launchers, and repository maintenance tools for **DefFileGenerator**.

---

## Script Inventory

```text
scripts/
├── dev_actions.py                  # Unified local & CI developer action runner (quick, full, repo-hygiene, governance-audit, catalog, docs-audit, refresh-catalog, refresh-wiring, security, stress, scaffold-range, bump-version, release-check)
├── validate_production.py          # Strict Apollo 5-Pillar + CRLF + WebdynSun .ini validation on production/
├── verify_web_dom.py               # Static parity check: web/static/index.html vs all app.js DOM IDs
├── import_and_organize_sources.py  # Deduplicate, index & seal source manuals under sources/<Manufacturer>/ (MANIFEST.json)
├── generate_definitions_catalog.py # Regenerate production/CATALOG.json (--production)
├── generate_from_wdn_share.py      # Read-only batch generator from local/SMB equipment libraries to isolated output trees
├── generate_hostile_manuals.py     # Generate deterministic hostile PDF/XLSX/CSV stress inputs for QA fuzzing
├── generate_wiring_atlas_plates.py # Render 6 flagship HD 2800x1640 CAD wiring plates under docs/images/
├── generate_wiring_illustrations.py # Generate local per-range topology diagrams (gitignored docs/images/ranges/)
├── rebuild_definitions.py          # Deterministic double-pass pack rebuild (888 CSV / 881 INI / 111 split64 ZIP)
├── mutation_audit.py               # Targeted mutation testing runner for critical parser/validator/security paths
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

# Audit every production CSV (including strict CRLF) and companion WebdynSun .ini file
python scripts/validate_production.py

# Verify static HTML/JS DOM ID parity in web/static/index.html
python scripts/verify_web_dom.py

# Refresh production indexes and the source manifest from the local archive
python scripts/dev_actions.py refresh-catalog

# Generate local per-range wiring diagrams (gitignored) and launch Web Studio
python scripts/generate_wiring_illustrations.py
python scripts/run_web.py --open
```
