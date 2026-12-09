---
name: catalog-rebuild
description: Rebuild or migrate the DefFileGenerator production catalog using reviewed equipment definitions, archived sources, and the SMA category hierarchy.
---

# Rebuild the production catalog

Use the [shared storage rule](../../../AGENTS.md#shared-network-storage-wdn-fileswebdyncom) before accessing the equipment library. Keep the staging tree, logs, backups, and generated files on a local volume. A request to rebuild the local catalog does not authorize changes on the server or publication of files read from it.

1. Inventory source files in read-only mode. Use the manufacturer, category, family or protocol, and file content to identify a candidate. Match previous sources by SHA-256. Review address, table, type, scale, unit, and action changes before preparing an override. Keep site-specific files and unsupported protocols out of the production Modbus catalog.
2. Record the verified source once under `sources/<Manufacturer>/`. Prepare replacement or new `WebdynSunPM` CSVs under `<Manufacturer>/<Category>/<Range>/` in a local overrides directory. Add the source filename, size, and SHA-256 to the override's `VERSIONS.json`. Assign sources to individual files when a range has more than one definition.
3. Use a new local staging directory and the existing catalog as the continuity baseline. The rebuild compiles the INI companions, preserves version history, and writes README files at the manufacturer, category, and range levels.

   ```powershell
   python scripts/rebuild_production.py --baseline production --sources sources --output scratch/production-next --overrides scratch/verified-overrides
   python scripts/validate_production.py scratch/production-next --check-layout
   ```

4. Compare the staged inventory with the baseline. For each existing definition, verify its new path and hash or document the reviewed change. For each new range, verify the source hash and check the README for registers that WebdynSun Classic cannot represent. Keep the previous local catalog available for rollback when promoting the staged tree.
5. In a full checkout, update the Git index for moves and new source files, refresh the indexes from the local archive, and verify the promoted catalog and its documentation.

   ```powershell
   python scripts/dev_actions.py refresh-catalog
   python scripts/validate_production.py --check-layout
   python scripts/dev_actions.py docs-audit
   python scripts/dev_actions.py catalog
   ```

If the rebuild fails, retain the previous catalog and inspect the failing candidate. Resolve provenance, profile, or compatibility errors before retrying with a new staging directory.
