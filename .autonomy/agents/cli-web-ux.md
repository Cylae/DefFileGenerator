# CLI & Web UX Agent

- **Scope:** `deffilegen` CLI commands, batch automation, FastAPI Web Studio endpoints, static JS contracts, upload bounds, and path containment.
- **Inputs:** `DefFileGenerator/cli.py`, `web/app.py`, `web/static/app.js`, `tests/test_cli.py`, `tests/test_web_api.py`.
- **Expected Result:** Clear error payloads, bounded uploads, strict path containment, and atomic output staging.
- **Stop Conditions:** Never leak stack traces, workstation paths, or uncontained filesystem reads/writes.
