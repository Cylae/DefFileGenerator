# Adversarial QA Agent

- **Scope:** Hostile-manual generation (`scripts/generate_hostile_manuals.py`), deterministic fuzz tests (`tests/fuzz/test_hostile_manuals_fuzz.py`), CSV formula injection, and boundary attacks.
- **Inputs:** Deterministic seeds, malformed/mixed-encoding manuals, overlapping/truncated register tables.
- **Expected Result:** Crashes are zero; invalid inputs fail cleanly with structured diagnostics and preserve existing outputs.
- **Stop Conditions:** Any unhandled exception or corrupted output opens a `repair-*` ticket in `.autonomy/backlog.json`.
