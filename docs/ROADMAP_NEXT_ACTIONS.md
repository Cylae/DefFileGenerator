# DefFileGenerator — Next Development Actions & Engineering Roadmap

This roadmap defines the concrete, prioritized engineering actions for evolving **DefFileGenerator** beyond **v0.5.0** (`1,244` certified production CSV/INI pairs across `137` manufacturers, `21` HD CAD wiring plates, `5,148+` automated tests, `9` GitHub Actions workflows).

Each milestone is grounded in verified codebase findings from [`docs/audit/WORKSPACE_AUDIT_2026-12-03.md`](audit/WORKSPACE_AUDIT_2026-12-03.md) and [`docs/audit/autonomous-modbus-discovery.md`](audit/autonomous-modbus-discovery.md).

---

## Priority Wave 1 — Release v0.6.0 (Web Studio UX & Core Reliability) — Completed

| ID | Status | Action | Target Area | Delivered & Verified |
|---|---|---|---|---|
| **ACT-01** | **DONE** | **Interactive Wiring Diagram Viewer inside Web Studio** | [`web/app.py`](../web/app.py), [`web/static/app.js`](../web/static/app.js), [`web/static/index.html`](../web/static/index.html), [`web/static/styles.css`](../web/static/styles.css) | Added `/api/wiring/plates`, `/api/wiring/image/{kind}/{image_name}` (strict filename + path containment), and `/api/library/{filename}/wiring`, rendered inside the Library Inspector **Wiring Diagram** sub-tab with native `<dialog closedby="any">` fullscreen zoom lightbox, matching HD CAD plates, JS contract tests, and API tests ([`test_web_wiring_and_bundle.py`](../DefFileGenerator/tests/test_web_wiring_and_bundle.py)). |
| **ACT-02** | **DONE** | **Side-by-Side WebdynSunPM (`.csv`) ↔ WebdynSun Classic (`.ini`) Diff & Preview** | [`web/app.py`](../web/app.py), [`web/static/app.js`](../web/static/app.js), [`DefFileGenerator/webdynsun_ini.py`](../DefFileGenerator/webdynsun_ini.py) | Added `/api/library/{filename}/companion-ini` (parses `Modbus_RequestsTables` / `Modbus_VariablesTables`, verifies via `verify_webdynsun_ini`, surfaces omitted `U64`/`I64`/`F64` registers) and `/api/library/{filename}/bundle` for 1-click paired deployment ZIP download (`.csv` + `.ini` + `sources/*.md` + per-range wiring PNG). |
| **ACT-03** | **DONE** | **Non-Blocking Desktop GUI Workbook Reads & Validation** | [`DefFileGenerator/gui.py`](../DefFileGenerator/gui.py), [`DefFileGenerator/tests/test_gui.py`](../DefFileGenerator/tests/test_gui.py) | Offloaded Excel worksheet inspection and strict CSV validation to daemon worker threads with monotonic generation tokens, bounded main-thread `_ui_queue` dispatch (eliminating cross-thread Tcl calls), and close-safe cancellation guards. |
| **ACT-04** | **DONE** | **Incremental `mypy --strict` Rollout** | [`pyproject.toml`](../pyproject.toml), [`DefFileGenerator/discovery/document_fetcher.py`](../DefFileGenerator/discovery/document_fetcher.py) | Enabled strict per-module Mypy overrides across 16 core module patterns (`def_gen`, `main`, `io_utils`, `webdynsun_ini`, `production_governor`, `project_layout`, `batch_parser`, `duplicate_detector`, `range_consolidator`, `versioning`, `discovery.*`, `sunspec.*`) passing cleanly across all 207 checked files. |

---

## Priority Wave 2 — Release v0.7.0 (Autonomous Discovery Phase B & New Equipment Packs) — Next Up

| ID | Action | Target Area | Acceptance Criteria |
|---|---|---|---|
| **ACT-05** | **Autonomous Modbus Discovery — Phase B Approved-Source Retrieval** | `DefFileGenerator/discovery/` | Implement the read-only approved-source provider registry and all 37 planned verification cases defined in [`docs/audit/autonomous-modbus-discovery.md`](audit/autonomous-modbus-discovery.md), strictly preserving SSRF IP-pinning, offline fallback, and `VALIDATED_OFFLINE` export gating. |
| **ACT-06** | **SunSpec DER 700 / Storage 800 Expansion** | `DefFileGenerator/sunspec/` | Add full IEEE 1547-2018 DER Models `701–714` and Storage Models `802–804` repeating-block expansion tests and production validation fixtures. |
| **ACT-07** | **Next Verified Manufacturer Packs (EVSE, BESS & Smart Meters)** | `scripts/generate_verified_extensions.py`, `production/`, `sources/` | Expand official-source-verified ranges using `python scripts/dev_actions.py scaffold-range` (candidates: Wallbox/Easee/Alfen EVSE, Enphase IQ Gateway, Victron Cerbo GX, Janitza UMG 96RM-E, Socomec DIRIS Digiware M-70, BYD Battery-Box HVS/HVM), with archived source PDFs/XLSX in `sources/` and 100% 5-Pillar + wiring coverage. |
| **ACT-08** | **Automated Optical Table / OCR Pre-Processor Hook (Optional Extra)** | `DefFileGenerator/extractor.py`, `pyproject.toml` | Provide a clean optional `[ocr]` extra / pluggable adapter interface so scanned vendor PDFs produce structured diagnostic guidance or OCR-extracted tables without bloating base installs. |

---

## Priority Wave 3 — Release v1.0.0 (Field Interoperability & Production Hardening)

| ID | Action | Target Area | Acceptance Criteria |
|---|---|---|---|
| **ACT-09** | **Modbus Simulator Hardware-in-the-Loop (HIL) Replay Harness** | `DefFileGenerator/tests/`, `scripts/` | Add an offline `pymodbus`-free or loopback TCP/RTU frame replay harness verifying that generated WebdynSunPM CSVs and WebdynSun `.ini` request blocks decode exact register payloads (ABCD vs CDAB `_W`, signed `I16`/`I32`, bit slices `BITS`, scaling `CoefA`/`CoefB`). |
| **ACT-10** | **WebdynSunPM Target Importer Compatibility Verification Matrix** | `docs/audit/`, `production/` | Record real gateway import acceptance evidence per equipment family (`INV`, `MET`, `BAT`, `SEN`, `COM`, `OTH`) alongside existing offline 5-Pillar structural checks. |
| **ACT-11** | **Cross-Catalog Sync Policy & Legacy Archive Lifecycle** | `DefFileGenerator/range_consolidator.py`, `docs/DIRECTORY_TAXONOMY.md` | Automate scheduled drift reporting between `production/`, `Definitions/`, `generated_definitions/`, `tagged_definitions/`, and delivery bundles via [`catalog-maintenance.yml`](../.github/workflows/catalog-maintenance.yml). |
| **ACT-12** | **Signed Releases & SBOM Generation** | `.github/workflows/release-prepare.yml`, `.github/workflows/build-exe.yml` | Attach CycloneDX SBOM (`pip-audit` / `cyclonedx-bom`) and build provenance attestations (`actions/attest-build-provenance`) to every `v*` GitHub Release. |

---

## How to Pick Up Any Action Today

1. Create a focused feature branch (`git checkout -b feat/act-05-discovery-phase-b`).
2. Run local checks continuously with `python scripts/dev_actions.py quick`.
3. Open a PR using [`.github/PULL_REQUEST_TEMPLATE.md`](../.github/PULL_REQUEST_TEMPLATE.md) — `CI`, `PR Impact & Governance Check`, `Catalog Integrity`, and `Security & CodeQL` will validate every invariant automatically.
