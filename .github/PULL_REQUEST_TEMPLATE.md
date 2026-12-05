## Summary

<!-- Describe what changed and why. Reference any related issue (e.g. Closes #123). -->

## Scope

- [ ] Core extraction / normalization / validation (`DefFileGenerator/`)
- [ ] Web Studio & REST API (`web/`)
- [ ] Desktop GUI (`DefFileGenerator/gui.py`)
- [ ] Production catalog / definitions (`production/`, `Definitions/`)
- [ ] Source archive & provenance (`sources/`, `docs/MANUFACTURERS_SOURCES_CATALOG.md`)
- [ ] Hardware wiring atlas (`docs/images/`, `scripts/generate_wiring_*.py`)
- [ ] CI / GitHub Actions / tooling (`.github/`, `scripts/`)
- [ ] Documentation (`docs/`, `README.md`, `CHANGELOG.md`)

## Verification Evidence

Run `python scripts/dev_actions.py quick` (or `full` for catalog/core changes) before marking ready for review:

- [ ] `python scripts/dev_actions.py quick` passed (Ruff, Mypy, Bandit, DOM parity, JS contracts, fast tests)
- [ ] Added or updated falsifiable regression tests covering the change
- [ ] If `production/` changed: `python scripts/validate_production.py` passed (100% 5-Pillar + CRLF + paired `.ini`)
- [ ] If ranges were added/removed: regenerated `docs/images/ranges/` (`python scripts/dev_actions.py refresh-wiring`)
- [ ] `python scripts/dev_actions.py docs-audit` passed (0 personal workstation paths, 0 broken local links)
- [ ] Confirmed read-only compliance for `\\WDN-FILES.WEBDYN.COM` (zero writes to shared storage)
