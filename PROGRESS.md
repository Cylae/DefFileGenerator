# Engineering progress

- Baseline at `917b5b89` on Python 3.12.10 and Node 24.22.3. The CLI reported 0.5.0. The dependency lock resolved 61 packages. A separate empty environment installed 58 locked dependencies.
- The initial full run found undefined root variables in two vendor CLIs, a duplicate hygiene function and four formatting failures. Production validation passed 625 of 627 pairs. Two CSV renames left their unchanged INI companions under the canonical names.
- Parallel worktrees cover Modbus, document extraction and Web Studio. The integration branch owns the gatekeeper, catalog, CLI and evidence. See [the task graph](.autonomy/backlog.json) and [resume instructions](.autonomy/RESUME.md).

## 2026-12-14

- Integrated the three isolated streams into `autonomy/verified-hardening`. The catalog [audit](docs/catalog-audit.md) compares hashes, row counts and Classic output without writing into the dataset.
- A complete audit of 180,663 rows at revision 04b90f28 took 27.488 s. With per-audit caching it took 9.449 s on the same machine. Both reported zero errors, 832 warnings and 36,705 informational messages. Single runs are sensitive to machine load.
- Reproduced 23 initial integration failures. Fixed offset validation, batch collisions and worker limits, disabled placeholder handling and download parity. Independent review identified JSON bank conflicts, precision loss, unsupported Classic layouts and final ledger synchronization. The follow-up parser, API, Classic, corpus and batch selection passed 190 tests. Two compatibility failures in the first full suite led to stricter handling of duplicate supplied tags and restoration of the helper signature.
- [Bilingual manuals](docs/index.md) and [verification procedure](docs/verification.md).

- The first cold invocation stopped because a CSV change was still pending. The next cold pass revealed that the FoxESS manual uses N/A for a gain that does not apply. Explicit N/A now emits a diagnostic, while zero and non-finite divisors remain errors.
- Read-only SHA-256 verification matched all 360 manifest documents across 57 manufacturers. No source or knowledge dataset refresh was needed.

## Engineering report · Rapport de vérification

[Candidate evidence](.autonomy/DONE.json) · [Decision record](docs/adr/0001-verification.md) · [Bilingual documentation](docs/index.md)

Candidate `8381987b810000424292abbd51d6a09fe09fefac` · Windows · Python 3.12.10 · 2026-12-14

| Command | Result | Observed output |
|---|---|---|
| `.venv/Scripts/python.exe .autonomy/gatekeeper --clean-room` | EXECUTED_PASS | Exit 0, 10 outer gates, 12 verification checks, 28 verified tasks |
| `python .agent/skills/verification-and-e2e/scripts/verify_all.py --full` (cold runner with temporary JSON report) | EXECUTED_PASS | 3,749 passed, 7 skipped, 5 warnings in 408.73 s |
| `python scripts/validate_production.py` | EXECUTED_PASS | 627 / 627 passed |
| `python scripts/dev_actions.py docs-audit` | EXECUTED_PASS | PERSONAL_PATH_HITS=0, BROKEN_LOCAL_LINKS=0 |
| `python -m pytest -p no:cacheprovider -q tests/test_gatekeeper.py tests/test_manual_corpus.py tests/test_extractor.py tests/test_100_equipements_battery.py::test_live_extraction_foxess_industrial_pdf tests/test_paired_catalog_metadata.py --tb=short` | EXECUTED_PASS | 92 passed in 21.94 s |

**English.** Combined coverage reached 82.13%, including 5,168 of 6,836 branches (75.60%). The locked build installed successfully and converted and validated a meter outside the checkout. The previous cold run failed on the FoxESS gain marker, a Windows environment limit for an oversized pytest parameter ID and import formatting under the locked Ruff release. Short case names preserve the full hostile inputs. The final pass used a fresh environment. The seven optional tests requiring private manuals or shared directories were unavailable (EXTERNALLY_BLOCKED). Five warnings concerned test client deprecations and unsupported WMF drawings. Loopback simulation covers synthetic devices only. For an absent gain use JSON null or omit the field. Tabular manuals may use N/A. Zero gain is rejected.

**Français.** La couverture globale atteint 82,13 %, avec 5 168 branches couvertes sur 6 836 (75,60 %). Le paquet installé a converti et validé un compteur hors du dépôt. La passe précédente avait échoué sur la mention FoxESS, la limite Windows de longueur des identifiants de test et le formatage des imports avec la version verrouillée de Ruff. Les identifiants courts conservent les entrées de test intégrales. La dernière passe utilise un nouvel environnement. Sept tests facultatifs nécessitaient des manuels privés ou des répertoires partagés indisponibles. Les cinq avertissements concernent des interfaces de test dépréciées et des illustrations WMF non prises en charge. La simulation en boucle locale utilise uniquement des appareils synthétiques. Pour un gain absent, utilisez null en JSON ou omettez le champ. Les tableaux acceptent N/A. Un gain nul est refusé.

## 2026-12-14 (v2 — CI recovery, Web containment & vendor atomic writes)

Candidate `64c2540b7803a383b06dcdc58141f78f39aad427` on `autonomy/hardening-evolution-v2` · Windows · Python 3.12.10:

- Fixed `ruff format --check` failure in `web/app.py` (line 2130, introduced by PR #733 CodeQL autofix) that broke `CI` run `49215244012` on `origin/main` (`436a6de2`).
- Extended uniform library path-containment verification (`_ensure_library_path_contained`) across `inspect_library_file`, `_build_wiring_range_response`, `_build_companion_ini_response`, and `_build_paired_bundle_bytes` with escape-path tests in `tests/test_web_api.py`.
- Replaced in-place `open(..., "w")` writes with atomic `staged_text_output` in `DefFileGenerator/vendors/{classic,goodwe,sma,x7}.py` and added mid-write failure preservation tests in `tests/test_audit_wave2_regressions.py`.
- Cleared 3 duplicate legacy camelCase tags (`RealPower`, `CosPhi`, `GridFrequency`) in `BAT_FoxESS_G_MAX_Generic.csv` and synchronized companion `.ini`, `VERSIONS.json`, `CATALOG.json`, and `MANIFEST.json`.
- `.venv/Scripts/python.exe .autonomy/gatekeeper --clean-room`: `EXECUTED_PASS` (exit 0, 10/10 outer gates, 12/12 inner checks, 30/30 backlog tasks `VERIFIED`, 3,751 passed, 7 skipped, 82.49% combined coverage / 75.67% branch coverage, 627/627 5-pillar PASS).
