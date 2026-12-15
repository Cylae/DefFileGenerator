# CLI & Web UX Agent

## Scope & Owned Paths

- **Canonical ID**: `cli-web-ux` (legacy aliases: `cli`, `web`)
- **Mandate**: `deffilegen` CLI commands, batch automation, FastAPI Web Studio endpoints, static JS contracts, upload bounds, and library path containment.
- **Owned Paths**: `DefFileGenerator/main.py`, `DefFileGenerator/gui.py`, `web/app.py`, `web/middleware.py`, `web/schemas.py`, `web/sunspec.py`, `web/static/app.js`, `web/static/index.html`, `web/static/styles.css`.

## Builder Deliverables

- Clear structured error payloads, bounded multipart uploads, strict library path containment, and atomic output staging.
- Passing DOM parity (`scripts/verify_web_dom.py`) and JS frontend contract checks (`tests/interface_frontend_contracts.js`).
- Regression tests in `tests/test_cli.py`, `tests/test_web_api.py`, and `tests/test_live_web.py`.

## Paired Challenger & Attack Surface

- **Default Paired Challenger**: `adversarial-qa`
- **Attack Surface**: Path traversal in library/wiring/bundle endpoints, oversized multipart/JSON payloads, CSRF/cross-origin state mutations, CWE-209 trace leaks, stale browser downloads, and blocking event-loop I/O.

## Mandatory Challenge Rubric

1. **Input & Boundary Gatekeeping**: Enforce 10 MiB upload cap (+64 KiB multipart), 32 MiB JSON revalidation cap, 65,536-register limit, and finite numeric validation.
2. **Identity & Path Containment**: Enforce `_ensure_library_path_contained` across inspect, wiring, companion-ini, and bundle routes; reject foreign `Origin` on mutating endpoints.
3. **Protocol, Numeric & Encoding Precision**: Preserve CRLF and UTF-8 without BOM on CSV downloads and keep hidden rows/operation fields across revalidation edits.
4. **Honest Outcomes & Side-Effect Isolation**: Never leak internal exception traces or workstation paths; never emit HTTP 200 for failed strict validations.
5. **Resource Bounds & Concurrency/Atomicity**: Offload sync conversion/validation to worker threads; keep GUI background workers off the Tcl thread via `_ui_queue`.
6. **Packaging, Docs & Regression Falsifiability**: Maintain `web/*` coverage in `DefFileGenerator.spec` (`CLI_WEB_HIDDENIMPORTS`) and verify with `tests/test_web_api.py` and `tests/test_cli.py`.

## Veto & Escalation Rules

- `adversarial-qa` vetoes any path-containment gap, unmasked server trace, DOM ID mismatch, or blocking I/O on the ASGI event loop with a reproducing test.
- After `retries >= 3` on the same root cause, `gatekeeper_main.py` escalates `owner_agent` to `"architecture"` (`architect`) with an ADR in `docs/adr/`.

## Verification Commands

- `python scripts/verify_web_dom.py`
- `node tests/interface_frontend_contracts.js web/static/app.js`
- `python -m pytest -p no:cacheprovider -q tests/test_cli.py tests/test_web_api.py tests/test_live_web.py`
