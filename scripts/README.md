# Engineering Toolbox & Automation Scripts

This directory centralizes operational scripts, validation utilities, vendor-specific definition generators, and repository maintenance tools for **DefFileGenerator**.

---

## Script Inventory

```text
scripts/
├── QUALITY CONTROL & VALIDATION
│   ├── dev_actions.py                  # Unified local & CI developer action runner (quick, full, catalog, docs-audit, security, stress, scaffold-range, bump-version, release-check)
│   ├── validate_production.py          # Strict Apollo 5-Pillar + CRLF + WebdynSun .ini validation on production/
│   └── verify_web_dom.py               # Static parity check: web/static/index.html vs all app.js DOM IDs
│
├── CATALOG REBUILD & MAINTENANCE
│   ├── build_production_suite.py       # Legacy flat-layout compiler (deprecated for nested production/ rebuilds)
│   ├── import_and_organize_sources.py  # Ingest vendor manuals (opt-in read-only share) and update sources/MANIFEST.json
│   ├── generate_definitions_catalog.py # Regenerate Definitions/README.md or production/CATALOG.json (--production)
│   ├── generate_manufacturers_sources_catalog.py # Build docs/MANUFACTURERS_SOURCES_CATALOG.md for all 137 manufacturers
│   ├── generate_verified_extensions.py # Generate official-source-verified ranges (Smappee, Fronius TS, Eastron V2, Shelly, KEBA, Sigenergy)
│   ├── generate_wiring_atlas_plates.py # Render 6 flagship HD 2800x1640 CAD wiring plates (Sheets 15-20) under docs/images/
│   ├── generate_wiring_illustrations.py # Generate 1,244 per-range topology diagrams under docs/images/ranges/
│   └── reorganize_repo.py              # Normalize <Manufacturer>/<Range>/{WebdynSunPM,WebdynSun,sources} hierarchy
│
├── WEB STUDIO LAUNCHER
│   └── run_web.py                      # Start the local FastAPI WebdynSunPM Studio server (--open supported)
│
├── VENDOR-SPECIFIC GENERATORS
│   ├── generate_classic_definitions.py    # Multi-vendor classic suite (ABB, Carlo Gavazzi, SMA, Huawei, etc.)
│   ├── generate_sma_definitions.py        # SMA Sunny Tripower / Core1 / Core2 suite
│   ├── generate_goodwe_definitions.py     # GoodWe GT, SMT, HT, and ET Hybrid families
│   ├── generate_x7_definitions.py         # X7 Energy containerized All-In-One BESS
│   ├── generate_foxess_definitions.py     # FoxESS inverter & battery helper (legacy layout; prefer foxess_definitions_engine)
│   ├── generate_dyness_definitions.py     # Dyness DH-Series BESS (DH100F, DH200F, DH200Y, Generic)
│   ├── generate_mars_definitions.py       # Mars Renewable Local Controller V7.0
│   ├── generate_cyberpower_definitions.py # CyberPower CPSPV grid-tied PV inverters
│   └── generate_solplanet_ailogger.py     # Solplanet Ai-Logger Modbus TCP gateway
│
├── AUDIT LOGGING & TRACEABILITY
│   └── audit_logger.py                 # Append operational events to logs/audit_trail/audit_log.jsonl
│
├── AUDIT LEDGER BOOTSTRAP
│   ├── bootstrap.ps1                   # PowerShell script initializing missing docs/audit/*.md ledger placeholders
│   └── bootstrap.sh                    # POSIX Bash script initializing missing docs/audit/*.md ledger placeholders
│
└── MANUAL TEST BATTERIES
    └── test_batteries/                 # Stress, torture, and manufacturer-document manual runners (writes to build/test-batteries/)
```

---

## Common Commands

### 1. Quality Control & Apollo 5-Pillar Certification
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

# Regenerate nested production/CATALOG.json
python scripts/generate_definitions_catalog.py --production

# Rebuild complete 137-manufacturer source catalog & wiring diagrams
python scripts/generate_manufacturers_sources_catalog.py
python scripts/generate_wiring_atlas_plates.py
python scripts/generate_wiring_illustrations.py

# Launch WebdynSunPM Studio locally and open browser
python scripts/run_web.py --open
```

### 2. Source Governance & Catalog Indexes
```powershell
# Rebuild Definitions/README.md from Definitions/
python scripts/generate_definitions_catalog.py

# Rebuild production/CATALOG.json from production/
python scripts/generate_definitions_catalog.py --production

# Sync manuals from read-only network share (explicit opt-in) and refresh sources/MANIFEST.json
$env:ENABLE_NETWORK_SHARE_TESTS = "1"
python scripts/import_and_organize_sources.py
```

### 3. Run a Vendor Generator
```powershell
python scripts/generate_dyness_definitions.py --help
python scripts/generate_mars_definitions.py --help
python scripts/generate_x7_definitions.py --help
python scripts/generate_cyberpower_definitions.py
python scripts/generate_solplanet_ailogger.py
```
