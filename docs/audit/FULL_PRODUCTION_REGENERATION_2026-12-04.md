# Full production regeneration audit

Date: 2026-12-04

## Scope

The existing `production/` tree was backed up locally, removed from the isolated project worktree, rebuilt, and validated. The shared equipment library and `Support` were not modified.

## Result

- 134 equipment manufacturers and 1,238 canonical production ranges were reconstructed.
- 1,255 CSV files and 1,238 INI companions are present.
- 1,238 `VERSIONS.json` manifests and per-range source READMEs were synchronized.
- `scripts/validate_production.py`: 1,238/1,238 CSV definitions pass the five-pillar verifier.
- ABB and Kaco cross-catalog mirror tests pass.

## Fidelity rule

The regeneration pipeline replayed available local generators and rebuilt companions, manifests, and documentation. Historical CSV register maps whose normalized text differed were restored from the byte-preserved production backup before promotion. This prevents a formatting cleanup from silently changing Modbus units, addresses, or scaling. The resulting manifests were then synchronized against the promoted CSV and INI bytes.

The flat legacy `scripts/build_production_suite.py` was not run against the nested production tree; it cannot represent the current manufacturer/range hierarchy safely.
