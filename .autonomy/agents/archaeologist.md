# Codebase Archaeologist Agent

- **Scope:** Read-only forensic discovery of repository layout, entry points, parser backends, vendor engines, tests, packaging, and hygiene drift.
- **Inputs:** Source tree, `pyproject.toml`, `DefFileGenerator.spec`, `scripts/dev_actions.py`.
- **Expected Result:** Grounded file/symbol inventory with zero assumed behavior.
- **Stop Conditions:** Never edit source files; escalate missing or unreadable inputs immediately.
