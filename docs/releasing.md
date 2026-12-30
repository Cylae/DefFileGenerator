# Release checklist

[Français](fr/releasing.md) · [CI workflows](ci-workflows.md) · [Changelog](../CHANGELOG.md) · [Contributing](../CONTRIBUTING.md)

DefFileGenerator follows [Semantic Versioning](https://semver.org/) and [Keep a Changelog](https://keepachangelog.com/en/1.1.0/). The current package version is `0.5.0`. The matching Git tag and GitHub Release are [`v0.5.0`](https://github.com/Cylae/DefFileGenerator/releases/tag/v0.5.0).

Windows executables are already automated: [`.github/workflows/build-exe.yml`](../.github/workflows/build-exe.yml) builds `deffilegen.exe`, `DefFileGenerator-GUI.exe`, a ZIP, and `SHA256SUMS.txt`. A push of tag `vX.Y.Z` publishes those artifacts to the GitHub Release after the tag matches `DefFileGenerator/_version.py`.

Version bumps and packaging checks are automated by [`release-prepare.yml`](../.github/workflows/release-prepare.yml) (`workflow_dispatch`) and `python scripts/dev_actions.py bump-version` / `release-check`.

## Checklist

1. Confirm `main` is green (CI, catalog integrity, security workflow).
2. Move completed notes from `## [Unreleased]` in [`CHANGELOG.md`](../CHANGELOG.md) to `## [X.Y.Z] - YYYY-MM-DD`.
3. Bump the version in lockstep:
   ```bash
   python scripts/dev_actions.py bump-version X.Y.Z --dry-run
   python scripts/dev_actions.py bump-version X.Y.Z
   ```
   This updates `DefFileGenerator/_version.py` and `pyproject.toml`. Alternatively run **Actions → Release Candidate & Version Bump**.
4. Run packaging checks:
   ```bash
   python scripts/dev_actions.py release-check --out-dir build/release-dist
   python scripts/validate_production.py
   python .autonomy/gatekeeper --clean-room
   ```
5. Open a release pull request, wait for required checks, and merge to `main`. Do not force-push `main`.
6. Create and push an annotated tag `vX.Y.Z` on the merged commit. `build-exe.yml` then builds the Windows binaries and publishes the GitHub Release.
7. Download the release assets and verify `SHA256SUMS.txt`. Confirm `deffilegen.exe --version` reports `X.Y.Z`.
8. Keep the GitHub Release archives. They are the off-repository copy of the Windows binaries for that version.

Do not retag a published version. Ship a new patch version instead.
