# Maintainer runbook

[Français](fr/maintainers.md) · [Architecture](architecture.md) · [Release checklist](releasing.md) · [Contributing](../CONTRIBUTING.md)

This runbook is for the current maintainer and for anyone who must keep the repository usable if that maintainer is unavailable. It only describes paths and commands that exist on `main`.

## Architecture

Start with [docs/architecture.md](architecture.md) (French: [docs/fr/architecture.md](fr/architecture.md)). Runtime packages:

| Area | Location |
|---|---|
| CLI, GUI, extractors, vendors, SunSpec, discovery, virtual lab | `DefFileGenerator/` |
| FastAPI Web Studio | `web/` |
| Certified CSV/INI catalog | `production/<Manufacturer>/<Range>/` |
| SHA-256 source archive | `sources/<Manufacturer>/` and `sources/MANIFEST.json` |
| Supplementary Gill/IMT pairs | `catalog/` |
| Decisions | `docs/adr/` |

Cold-resume notes for autonomous work live in [`.autonomy/RESUME.md`](../.autonomy/RESUME.md) and [`.autonomy/state.json`](../.autonomy/state.json).

## Add a new device definition

Definitions must come from official manufacturer Modbus or SunSpec documents. If the document is missing, incomplete, or protected, record the skip in `.autonomy/state.json` → `vendor_watch` and stop.

1. Search the catalog: `python -m DefFileGenerator.main catalog search --query <keyword>`.
2. Archive the source once under `sources/<Manufacturer>/`, then run `python scripts/dev_actions.py refresh-catalog`.
3. Scaffold a range when starting from an empty tree:
   ```bash
   python scripts/dev_actions.py scaffold-range --manufacturer Acme --range SmartMeter_X1 --category MET --source-url "https://vendor.example/modbus-manual.pdf"
   ```
4. Generate through DefFileGenerator (`deffilegen run` / `deffilegen compile`, or the vendor engine under `DefFileGenerator/vendors/`). Do not hand-edit certified CSV rows to invent registers.
5. Write the pair under `production/<Manufacturer>/<Range>/WebdynSunPM/` (`.csv`) and `WebdynSun/` (`.ini`).
6. Refresh indexes and wiring: `python scripts/dev_actions.py refresh-catalog` and `python scripts/dev_actions.py refresh-wiring`.
7. Validate: `python scripts/validate_production.py`, `python -m DefFileGenerator.main catalog verify --json`, `python scripts/dev_actions.py catalog`.

Playbook details: [docs/ci-workflows.md](ci-workflows.md#adding-a-new-equipment-range-end-to-end-developer-playbook). Domain rules: [`.agent/skills/deffilegen-domain-standards/SKILL.md`](../.agent/skills/deffilegen-domain-standards/SKILL.md).

Manufacturer-specific engines live in `DefFileGenerator/vendors/` and share `DefFileGenerator/vendors/_base.py`. Large tables belong in `DefFileGenerator/vendors/data/*.json`. Register new runtime modules in `DefFileGenerator.spec` so the Windows build still starts.

## Add a new export backend

Canonical IR v3 lowering backends live in `DefFileGenerator/core/backends/`. The registry is `BackendRegistry` in `DefFileGenerator/core/backends/base.py`. `BackendRegistry.default()` currently loads eight backends: `webdyn_sunpm`, `webdyn_classic`, `sunspec_json`, `commissioning_bundle`, `mbpoll`, `home_assistant`, `telegraf`, `ir_json`.

To add a backend:

1. Implement `ExportBackend` (`name`, `aliases`, `export`) in a new module under `DefFileGenerator/core/backends/`.
2. Export it from `DefFileGenerator/core/backends/__init__.py` and instantiate it in `BackendRegistry.default()`.
3. Cover it with tests under `tests/`.
4. Add the module to `DefFileGenerator.spec` / packaging lists if the Windows executable or wheel must import it.
5. Document the target in [docs/architecture.md](architecture.md) and [docs/adr/0005-canonical-modbus-ir-and-multi-target-compiler.md](adr/0005-canonical-modbus-ir-and-multi-target-compiler.md) only after the code exists.

## Regenerate and validate definition files

| Task | Command |
|---|---|
| Replay published CSV/INI pairs | `python scripts/rebuild_definitions.py` then `python scripts/audit_rebuild.py` |
| Check Classic companions | `python -m DefFileGenerator.main catalog regenerate-ini --check` |
| 5-Pillar production audit | `python scripts/validate_production.py` |
| Catalog integrity | `python scripts/dev_actions.py catalog` |
| Virtual Modbus self-test | `python -m DefFileGenerator.virtual_lab.modbus_sim --self-test` |

`production/` is the publication catalog. Tests must write outputs under temporary directories, never into live `production/` or `sources/`.

## Where data and secrets live

| Kind | Location | Notes |
|---|---|---|
| Certified definitions | `production/` | Tracked. Regenerated indexes: `production/CATALOG.json`, `production/README.md`. |
| Source manuals | `sources/` | Tracked once per document. Digests in `sources/MANIFEST.json`. |
| Shared equipment library | `\\WDN-FILES.WEBDYN.COM` | Read-only. Never write there. |
| Optional local history | `definitions_history/` | Git-ignored. |
| Package lock | `uv.lock` | Tracked. |
| CI credentials | GitHub Actions `GITHUB_TOKEN` | No repository Actions secrets are referenced by the workflows on `main`. |
| Application secrets | None in tree | Do not commit tokens, passwords, or customer site dumps. |

Local conversion does not require API keys. Live probing (`deffilegen verify-live` / `probe`) talks to equipment the operator already has access to; it is not a hosted service.

## Recover if the maintainer is unavailable

The repository currently has one GitHub owner (`Cylae`) and no configured mirror (`mirror_url` is empty). A second person needs:

1. **Source of truth**: clone `https://github.com/Cylae/DefFileGenerator.git` (or a fork). Default branch: `main`.
2. **Tagged binaries**: GitHub Releases, starting with [`v0.5.0`](https://github.com/Cylae/DefFileGenerator/releases/tag/v0.5.0) (`deffilegen.exe`, `DefFileGenerator-GUI.exe`, ZIP, `SHA256SUMS.txt`).
3. **Rebuild from source**: follow [CONTRIBUTING.md](../CONTRIBUTING.md), then [docs/releasing.md](releasing.md).
4. **Recommended backup** (owner action, not automated in this repository today):
   - Enable a scheduled `git clone --mirror` (or `git push --mirror`) to a second remote the owner controls.
   - Keep GitHub Release archives for every `v*` tag.
   - Export `uv.lock`, `sources/MANIFEST.json`, and `production/CATALOG.json` with each release.
   - Turn on GitHub private vulnerability reporting if it is not already enabled.

If GitHub access is lost, the last cloned `main`, the `v0.5.0` tag, and the release ZIP are sufficient to rebuild the CLI and regenerate companions from `production/` CSVs.

## Continuity contacts

- Code ownership: [`.github/CODEOWNERS`](../.github/CODEOWNERS)
- Security reports: [SECURITY.md](../SECURITY.md)
- Contribution entry: [CONTRIBUTING.md](../CONTRIBUTING.md)
- Draft priorities: [ROADMAP.md](../ROADMAP.md)
