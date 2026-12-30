# ADR 0001. Verify installed and source behavior separately

Accepted on 2026-12-13.

> **Current status (2026-12-29):** The 70% branch coverage floor stated below is historical. The active requirement is **75%**, enforced by `--cov-fail-under=75` in `.github/workflows/ci.yml`, `.agent/skills/verification-and-e2e/scripts/verify_all.py` and `.autonomy/gatekeeper_main.py`, and by `pyproject.toml` (`branch = true`). The French paragraphs below are historical records; all new documentation is English.

The checkout has three entry points, a setuptools build, a uv lock, a Python test suite, Node contracts and a production validator. The existing runner already enforces a branch coverage floor of 70%. Reuse that runner and add a machine-readable report. The gatekeeper runs a cold uv sync, builds an sdist and a wheel from a temporary copy, installs the wheel and exercises the CLI outside the checkout. The repository test run then pins imports to the checkout. The loopback servers use temporary state and synthetic inputs. No gateway or shared library is needed.

An executable registry owns all command arguments. Test names and backlog entries cannot supply commands. A failed gate records a task and keeps the release blocked. A passing cold run certifies the exact candidate SHA and records test counts and coverage. The separate evidence commit avoids a self-referential hash.

## Catalog compatibility

The last two CSV renames at `917b5b89` broke lookup by canonical filename, two INI pairs and the production index. Restore the names recorded by the version ledgers. Preserve the current Chint labels and register values. Reinstate six decimal places and the matching SunPM tags from the prior register map. Leave address 16424 untagged because its description indicates energy, while the older tag indicated instantaneous current. Regenerate the Classic companion and update the ledger and catalog. The short filenames from that commit are superseded by `MET_Chint_DTSU666_Generic.csv` and `INV_FoxESS_P3_H3_Pro_Generic.csv`.

## Field and identity compatibility

An initial carriage return or line feed before a formula now becomes a space. The old sanitizer preserved that physical record separator behind the apostrophe. The two regression checks require both a literal apostrophe and exactly one line. The downloaded Chint file must match every catalog byte, including the model DTSU666. The Generic suffix identifies the filename variant. Explicit duplicate tags still fail strict generation. Missing identifiers receive deterministic suffixes.

## Compatibilité des champs et des identifiants

Un retour chariot ou un saut de ligne initial devant une formule devient une espace. Les contrôles exigent à la fois une apostrophe et une seule ligne physique. Le téléchargement Chint doit reproduire chaque octet du catalogue. Le modèle est DTSU666 et le suffixe Generic désigne la variante du fichier. Deux tags explicites identiques font échouer la génération stricte. Les identifiants manquants reçoivent des suffixes déterministes.

A latitude scale of 1/10000000 previously serialized as zero. The regression now checks the exact nonzero representation and recovers one unit from ten million raw counts. The compatibility renderer leaves existing catalog bytes unchanged.

Un facteur de latitude de 1/10000000 devenait nul après arrondi. Le test exige maintenant une valeur exacte et vérifie que dix millions de points bruts restituent une unité. Le catalogue existant reste inchangé.
