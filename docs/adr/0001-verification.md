# ADR 0001. Verify installed and source behavior separately

Accepted on 2026-12-13.

The checkout has three entry points, a setuptools build, a uv lock, a Python test suite, Node contracts and a production validator. The existing runner already enforces a branch coverage floor of 70%. Reuse that runner and add a machine-readable report. The gatekeeper runs a cold uv sync, builds an sdist and a wheel from a temporary copy, installs the wheel and exercises the CLI outside the checkout. The repository test run then pins imports to the checkout. The loopback servers use temporary state and synthetic inputs. No gateway or shared library is needed.

An executable registry owns all command arguments. Test names and backlog entries cannot supply commands. A failed gate records a task and keeps the release blocked. A passing cold run certifies the exact candidate SHA and records test counts and coverage. The separate evidence commit avoids a self-referential hash.

## Catalog compatibility

The last two CSV renames at `917b5b89` broke lookup by canonical filename, two INI pairs and the production index. Restore the names recorded by the version ledgers. Preserve the current Chint labels and register values. Reinstate six decimal places and the matching SunPM tags from the prior register map. Leave address 16424 untagged because its description indicates energy, while the older tag indicated instantaneous current. Regenerate the Classic companion and update the ledger and catalog. The short filenames from that commit are superseded by `MET_Chint_DTSU666_Generic.csv` and `INV_FoxESS_P3_H3_Pro_Generic.csv`.
