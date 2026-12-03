# Workspace engineering audit

Date: 2026-12-03, Europe/Paris. Verification runs use Windows x64 and CPython 3.15.0 unless noted.

## Subject and custody

| Input | Identity |
| --- | --- |
| Local starting commit | `cd0751a862cb5905ae3c187b0fa703fa0da04aec`, on `main` |
| Observed GitHub `main` | `8291c163e4c55049fa7539f8b5e28dddbbb69b7c`; remote release work includes changes to tests, package metadata and discovery |
| Starting Git index | SHA-256 `2fa48684c891aa7b9cb8b8b6b6952b34a683276e464dc5fcf3a9a07d5cd3943b` over raw `git ls-files -s -z` |
| Starting user modifications | 26,758 entries in `git diff --cached --shortstat`, including a catalog migration |
| Tracked files | 15,963; 240 Python files, 2,953 CSV, 2,872 INI, 2,947 JSON, 1,587 PDF, 591 XLSX, and other docs and assets |
| External equipment records | Webdyn Equipementiers is a read-only reference. Audited validators, test fixtures and outputs use local paths. |

Baseline and candidate testing use separate snapshots. Some legacy tests produce reports or outputs relative to the project root. Snapshot runs keep those effects away from the original checkout and the share. The audit treats assertions, publication readiness, and equipment interoperability as distinct checks.

## Scope and compatibility ledger

See [existing feature IDs](FEATURE_INVENTORY.md) for the extended contract inventory and the [directory taxonomy](../DIRECTORY_TAXONOMY.md) for the paired catalog layout.

| Contracts | Current verification and disposition |
| --- | --- |
| FEAT-001 to FEAT-004, FEAT-007 | PDF, spreadsheet, text and structured extraction; deterministic Webdyn conversion, tagging, validation, batch reporting. Added bounded legacy workbook parsing tests and batch JSON, case and partial-failure coverage. |
| FEAT-005 and FEAT-006 | CLI commands, root package entry points and supported arguments. Manual discovery byte limits and nonzero batch failure are tested. Wheel install and CLI smoke checks have separate gates below. |
| FEAT-008 | Tk conversion, previews, validation and template workflow covered by automated suite. Open review findings include synchronous TK workbook metadata reads and validation. Native interactive desktop smoke is a separate check. |
| FEAT-009 | Web mapping, upload, download, inspector, library, health, discovery, SunSpec, versions and duplicate detection. Added exact repository selection, stale response, full edit payload and event-loop regression tests. |
| FEAT-010 | SunSpec model/PICS parsing, evaluation and generation. Web evaluation runs on a worker; no device traffic was used. |
| FEAT-011 to FEAT-013 | Audit reporting, duplicate detection and definition history, including parallel and deterministic behaviors where covered by local fixture tests. No live consumer or remote history backend exercised. |
| FEAT-014, FEAT-015 and FEAT-017 | Equipment-specific generators, approved definitions and catalog mirrors. Paired files were inventoried. Legacy naming, mirror byte identity, and equipment coverage mismatches remain release gates. |
| FEAT-016 | Existing discovery input, fetch, normalization and SunPM export. Manual input stays offline. A review or failed validation produces no definition. Parsed addresses, function spaces, signed types, decimals and duplicate names have regression checks. Planned broader discovery is documented separately. |
| FEAT-018 | Build metadata, packaging, version and binary entry points. Base distribution declares dependencies used by discovery. CI targets a separate runtime matrix. |

The audit reviewed the changed implementation paths, their callers and representative corpus failures. Inventory is complete at the path-count level. Full source-level review of every first-party module, historical script, and test is open. Opaque binaries and manufacturer documentation are data, and no source-level review is claimed for them.

## Confirmed defects and dispositions

| Finding | Root cause | Verification or disposition |
| --- | --- | --- |
| DISC-01 | Partial normalization could return success, malformed addresses or types could be coerced, and an empty manual upload could enter lookup. | Offline regressions confirmed on the original code. Review and failure now suppress CSV production, and empty manual input returns `FAILED_EXTRACTION`. |
| DISC-02 | Unsupported Classic selection returned SunPM CSV, and discovery confused several wire and target representations. | Classic is explicitly rejected by discovery. Explicit FC, protocol addresses, declared multipliers, supported type aliases, and precision limits are checked. Register overlaps are evaluated within each function space. |
| DISC-03 | Retrieval resolved addresses before handing HTTPX the original names, allowing a second DNS resolution; unknown manufacturers produced invented URLs. | Mocked transport verifies the request connects to a validated IP while preserving original TLS hostname and HTTP Host. Tests also cover structured DNS failure and no invented fallback. No live controlled DNS or consumer verification was attempted. |
| DISC-04 | CSV and HTML signature checks and duplicate-name resolution could misroute input or emit repeated names. | Tests distinguish document markup from a CSV cell, and verify deterministic suffix allocation with an existing suffixed name. |
| CORE-01 | Legacy workbook and metadata paths bypassed dimension and size checks. | Direct export and input preprocessing checks cover large legacy and modern worksheet dimensions. Early parser work and independent discovery adapters still require a deeper resource review. |
| CORE-02 | Classic request construction could cross register gaps or address bounds and repeat the same position for adjacent bit variables. | Offline range and position regression checks. Coalescing remains capped at 32 units and standalone encoded spans at 125. Existing catalogs require verification of their actual deployed representations. |
| APP-01 | Batch directory filters dropped supported JSON, and partial failure returned zero. | Mixed-case JSON detection and sequential/parallel partial-failure regressions. Successful outputs remain available. |
| APP-02 | Library row identity was lost in retrieval, and delayed editor responses could apply to a newer selection. | Backend and DOM tests cover distinct artifacts with the same basename, stale response ordering, and editing a definition with more than 1,000 registers. |
| APP-03 | Web revalidation and SunSpec evaluation occupied the request loop, and health counts traversed provenance directories. | ASGI concurrency regressions now pass. Health comparison used identical local contents and two alternating measurements. |
| PACK-01 | Discovery imports were available only through the web extra and its transitive dependencies. | Base dependencies and lockfile agree. The installed-wheel smoke exercises CLI discovery in a separate environment. |
| CAT-01 | Legacy equipment tests request old filenames and compatibility properties that the staged migration does not consistently preserve. | Reconcile individual files against same-equipment, same-variant evidence and preserve existing acceptance assertions. See baseline failure classes below. |
| CAT-02 | Case/mirror names and catalog floors fell out of agreement with tests after migration. | Indexed production has 626 paired ranges and 314 inverter CSVs. The app corpus assertion still requires 323. Three mirror divergences reproduced, and meter floors require source reconciliation. |

## Baseline gates

| Command | State | Observed result |
| --- | --- | --- |
| `ruff check .` | EXECUTED_PASS | No problems. |
| `ruff format --check .` | EXECUTED_FAIL | 12 files required formatting. |
| `mypy DefFileGenerator web` | EXECUTED_PASS | No issues in 195 source files with configured settings. |
| `bandit -r DefFileGenerator web -ll -q` | EXECUTED_PASS | Exit 0 at the configured severity selection. |
| `python -m pip check` | EXECUTED_PASS | No broken requirements. |
| `python -m pytest -q --tb=short --basetemp <baseline>/pytest-baseline --cov=DefFileGenerator --cov=web --cov-report=term --cov-report=xml` | EXECUTED_FAIL | 3,246 passed, 51 failed, 8 skipped, 287 subtests passed. Runtime 375.07 s. Coverage XML recorded 10,064/13,600 lines (74.00%) and 3,916/5,612 branches (69.78%). |
| `uv build --project <baseline> --python <installed-python> --no-build-isolation --offline --out-dir <baseline>/dist-baseline` | EXECUTED_PASS | Wheel and sdist `0.4.0` built. |

Baseline failures by test group were 13 equipment battery, 10 SMA, 7 Classic, 6 GoodWe, 3 Huawei, 3 Mars, 3 production meter, and one each ABB sync, ABB PVS800, Carlo Gavazzi sync, Kaco sync, Sungrow sync and health concurrency.

A read-only replay of 48 named cases produced 47 failures and one pass. The lone pass was the SMA STP X lookup. The baseline run's generator can produce files in the local snapshot, so the replay had different ordering and state. Replayed failures included 34 unresolved-path assertions, three byte-mirror assertions, three population floors, two duplicate-tag assertions in a legacy fixture, two category assertions, two tag assertions and one Trackso row-count assertion.

Sample catalog reconciliation compared semantic rows separately from metadata and bytes. The paired Chint DTSU666 file retained all 41 earlier rows and now has 48. GoodWe MS/DNS retained 50/50 and SMA Sunny Boy retained 36/36. The Trackso file contained two rows both before and after the migration, leaving the five-row assertion without a matching source in the compared inputs. These samples do not establish parity for the full catalog.

## Candidate gates

Candidate gate results and tested content identity are recorded after the final run. See the [Phase B implementation specification](autonomous-modbus-discovery.md) for the future workflow, acceptance policy, and 37 planned cases.

## Release boundary

Publication targets a PR integrated into GitHub `main`. The workspace migration and remote release changes require a combined verification run, plus resolution of material corpus failures. A positive offline definition check establishes file-level compatibility evidence within its checked scope. Consumer import and hardware interoperability remain separate evidence requirements.

