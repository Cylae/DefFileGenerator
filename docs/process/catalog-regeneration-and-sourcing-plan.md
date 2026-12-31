# Master Catalog Regeneration & Global Documentation Sourcing Plan

This operational runbook defines the end-to-end plan for:
1. **Regenerating 100% of existing gateway definition files** (`production/` and `catalog/`) deterministically across WebdynSunPM (`.csv`), WebdynSun Classic (`.ini`), lossless `classic-split64/` archives, SHA-256 version ledgers, and wiring diagrams.
2. **Executing a continuous 2-Axis Documentation Sourcing & Definition Generation campaign** covering both latest revisions for known manufacturers (**Axis A**) and brand-new manufacturers/equipment families discovered on the open web (**Axis B**).

---

## 1. Full-Catalog Deterministic Regeneration Pipeline (`regenerate-all`)

The unified developer command `python scripts/dev_actions.py regenerate-all` (and `--check` for non-mutating CI verification) executes six sequential stages across all 4 definition tiers (`scripts/regenerate_all_definitions.py`):

| Stage | Command | Scope & Guarantees |
|---|---|---|
| **0. 4-Tier Engine & Profile Regeneration** | `python scripts/regenerate_all_definitions.py` (`--check` in verify mode) | Runs all direct-to-production source-driven vendor engines (`drives_pumps_maps`, `hvac_sensors_maps`, `io_evse_ups_maps`, `meters_pq_maps`, `solar_bess_maps`, `global_expansion_maps`, `foxess`, `lufft`, `delta_maps`, `fronius_maps`, `victron`, `mars`), re-serializes all `996` `production/` + `24` `catalog/` CSV/INI pairs, rebuilds all `14` trial `candidates/` pairs (`build_candidates.py`), and double-pass verifies Stage-2 reviewed paired profiles (`profiles/*.json`). |
| **1. Companion INI & Ledger Sync** | `python -m DefFileGenerator.main catalog regenerate-ini` | Regenerates all companion WebdynSun Classic `.ini` files from authoritative SunPM `.csv` files and updates `VERSIONS.json` / `definitions.index.json` ledgers atomically. |
| **2. Catalog & Source Manifest Sync** | `python scripts/dev_actions.py refresh-catalog` | Rebuilds `production/CATALOG.json`, `sources/MANIFEST.json`, `sources/README.md`, `production/SOURCES.md`, `production/README.md`, and all per-vendor `README_DOC.md` guides. |
| **3. Per-Range Wiring Sync** | `python scripts/dev_actions.py refresh-wiring` | Regenerates per-range topology wiring PNGs (add `--plates` to render HD CAD atlas plates under `docs/images/`). |
| **4. Double-Pass Pack Rebuild & Reconciliation** | `python scripts/rebuild_definitions.py` + `python scripts/audit_rebuild.py` | Rebuilds `generated_definitions/webdyn-definitions.zip` (`1,020 CSV | 1,013 INI | 130 split64`) from scratch and reconciles every SunPM CSV against its Classic INI with zero mathematical drift. |
| **5. 5-Pillar & Source Integrity Gate** | `catalog verify --json` (`production/` + `--path catalog`) + `regenerate-ini --check` (`production/` + `--path catalog`) + `check-sources` + `scripts/validate_production.py` | Verifies 100% Apollo 5-Pillar compliance, 100% source SHA-256 integrity, and Virtual Modbus Lab closed-loop round-trips across both `production/` and `catalog/`. |

---

## 2. Two-Axis Global Documentation Research Strategy

### Axis A — Known Manufacturers (Latest Revisions & Unmaterialized Sources)
1. **Unmaterialized Archived Sources**: Materialize every official manual already verified in `sources/<Manufacturer>/` that does not yet have a corresponding `production/` range (e.g., `EE_Elektronik`, `AEberle`, `Sungrow` V8, remaining non-draft `SunSpec` JSON models).
2. **Latest Upstream Revisions**: Query manufacturer support portals and official GitHub repositories (e.g., `victronenergy/dbus_modbustcp`, `shelly-api-docs.shelly.cloud`, `Siemens` SENTRON, `PhoenixContact` CHARX, `Advantech` WISE, `Eastron`) for newer firmware register tables.
3. **Unlinked Legacy Recovery**: Periodically re-check `unlinked_legacy_vendors` in `sources/MANIFEST.json` for newly published public register maps.

### Axis B — Brand-New Manufacturers & Equipment Categories
Scout the open web across all target industrial & energy domains:
- **Solar PV Inverters & Charge Controllers** (e.g., `Morningstar`, `MidNiteSolar`)
- **Revenue & Sub-Meters / Power Quality** (e.g., `WattNode`, `Accuenergy`, `Measurlogic`, `Veris`, `RayleighInstruments`)
- **Weather, Irradiance & Environmental Sensors** (e.g., `ApogeeInstruments`, `CampbellScientific`, `Comet`, `Elsner`, `Papouch`)
- **Smart HVAC / Hydronics & Building Controls** (e.g., `Belimo`)
- **EVSE & Industrial Remote I/O** (e.g., `Brainboxes`, `Mennekes`, `CHARX`)

---

## 3. Non-Negotiable Verification & Provenance Rules

1. **Zero Fabrication**: Every register, wire address (`0`-based PDU vs `1`-based/Modicon offset), function code (`1..4`), data type, byte/word order (`ABCD`/`CDAB`/`BADC`/`DCBA`), `CoefA`/`CoefB`, unit, and `Action` must trace back to an official source archived once under `sources/<Manufacturer>/` with recorded SHA-256.
2. **No Auth/CAPTCHA Bypass**: Only retrieve publicly accessible HTTP-200 documents (`<= 25 MiB`, `timeout=20`, validated magic bytes `%PDF-`/ZIP/OLE2/UTF-8 text). Any gated, 403, or incomplete manual is recorded honestly under `.autonomy/state.json` $\rightarrow$ `vendor_watch["skipped"]`.
3. **Strict Compiler & Lab Gate**: Every newly generated profile must be emitted through `Generator().write_output_csv(..., validation_strict=True)` and `convert_sunpm_csv_to_webdynsun_ini()`, pass `verify_file_pillars(..., strict_crlf=True)`, pass independent CSV/INI oracles, and pass `verify_definition_loopback(..., max_registers=None)` against `VirtualModbusServer`.
