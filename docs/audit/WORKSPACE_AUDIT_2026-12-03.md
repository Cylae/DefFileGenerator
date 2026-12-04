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
| SMA-01 | Address-only enrichment assigned the battery state tag to transformer temperature. The SMA idempotency test also wrote into the fixture catalog. | Both generation passes now use an isolated output root. Eleven local catalog copies preserve the measurement with a blank tag and updated range versions. The tag reference distinguishes oil and winding temperatures, and the affected register label specifies neither. |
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

The first candidate run used the content manifest SHA-256 `763d25f3334c52577c968552f30bc860e25cf106a651f99e3445866fc6988bd3`. Its working snapshot was `DefFileGenerator-audit-candidate-20261203` in the local temp directory. The manifest excludes the audit ledgers. Packaging checks below apply to this local 0.4.0 candidate.

| Command | State | Observed result |
| --- | --- | --- |
| `python -m pytest -q --tb=short --basetemp <snapshot>/pytest-final --cov=DefFileGenerator --cov=web --cov-report=term --cov-report=xml` | EXECUTED_FAIL | 3,283 passed, 51 failed, 8 skipped, 287 subtests passed in 213.75 s. Coverage recorded 10,185/13,671 lines (74.50%) and 3,951/5,606 branches (70.48%). |
| `node DefFileGenerator/tests/interface_frontend_contracts.js web/static/app.js` | EXECUTED_PASS | Reproduced a new failure on the first candidate because a zero count displayed as 1,194. Corrected the conversion of counts and reran the frontend checks. |
| `python scripts/verify_web_dom.py` | EXECUTED_PASS | All 187 referenced element IDs exist in both served HTML copies. |
| `python scripts/validate_production.py` | EXECUTED_PASS | 626/626 accepted by the current local verifier. The run logged overlap warnings for some shared addresses. |
| `python scripts/generate_definitions_catalog.py --production`, twice | EXECUTED_PASS | 626 definitions with 134 manufacturers. Both initial runs produced SHA-256 `3cd3aa9065d56d0b53eaea531a4fb627c70da5cda632944bf43524109c372555`. After the SMA tag correction the catalog was regenerated and validated at `d5d0b3c453ce1465c7053c4c7021cd2a5781d73d065b8e3678754fdc89f90cb2`. |
| `mypy DefFileGenerator web` | EXECUTED_PASS | No issues in 197 files with project configuration. |
| `mypy --strict DefFileGenerator web` | EXECUTED_FAIL | The stricter command reported 1,535 errors in 100 files. |
| `bandit -r DefFileGenerator web -ll -q`; `python -m pip check`; `uv lock --check --offline` | EXECUTED_PASS | Security check exited zero at the configured severity selection. Installed dependencies were compatible, and the lock matched the project. |
| `uv build --project <snapshot> --python <installed-python> --no-build-isolation --offline --out-dir <snapshot>/audit-dist` | EXECUTED_PASS | Wheel and sdist `0.4.0` built in the snapshot. |
| `uv venv --python <installed-python> <clean-env>`, `uv pip install --python <clean-python> <wheel>[web]`, `uv pip check --python <clean-python>` | EXECUTED_PASS | Installed 35 compatible packages. CLI version, offline document conversion, evidence report and Web module import passed from outside the source tree. |
| `python build_exe.py --target all --zip` | EXECUTED_PASS | Both Windows executables and ZIP built in a separate source copy. PyInstaller retried a PE checksum update before succeeding. Standalone CLI returned the expected version and generated the same two-register CSV as the wheel (SHA-256 `6faed20e39d3ef7b119af4a58989ebed87d5622c01fa557b7272416b156c750c`). |
| Native GUI live smoke, OS/Python CI matrix, final combined release check, consumer import and hardware interoperability | NOT_RUN | The Windows executable exists. No interactive device usage or target importer execution is established by these checks. |

## Read-only equipment evidence

The Equipementiers catalog was queried through directory listings, file hashing and a local copy of the Trackso installation guide. The shared INI for SOZ-03 has SHA-256 `c3ec002fa43d3454506bf04aa0eaa6790015ad889eaf8e0ca84405fdce1eebf3`. It lists two measurements. The vendor guide has SHA-256 `ec77a972327c881d109affa3aca59a5a912cc27fd32eb8b1b9b17063823b1e52`. Page 7 depicts two monitoring variables for the RS485 variant and lists the configuration range separately. Its printed references and screenshot differ from the current catalog addresses. Exact hardware applicability and address convention must be reconciled before changing this definition. The catalog query also located the applicable GoodWe, Growatt, SMA and Socomec source directories.

## Performance samples

Three local samples per size used synthetic non-overlapping U16 records and timed `SemanticValidator.validate` with `time.perf_counter`. Median elapsed time changed from 40.857 ms to 1.222 ms at 1,000 registers and from 543.271 ms to 4.795 ms at 4,000. The post-change algorithm sorts by function and address and tracks one covering interval per function. These small samples describe the measured host. The health path's two alternating observations are recorded separately and used matching counts.

## Phase B design

The [Phase B implementation specification](autonomous-modbus-discovery.md) defines the future workflow, acceptance policy, and 37 planned cases. The new design covers read-only approved sources and explicit resolution of vendor and transport applicability.

## Release boundary

Publication targets a PR integrated into GitHub `main`. The workspace migration and remote release changes require a combined verification run, plus resolution of material corpus failures. A positive offline definition check establishes file-level compatibility evidence within its checked scope. Consumer import and hardware interoperability remain separate evidence requirements.


The local index was snapshotted without changing its entries. A dry merge of that snapshot and GitHub `main` reported 30 conflicts. The audit changes are stored on the local `audit/engineering-local-20261203` branch, and the first integration attempt in `audit/integrate-main-20261203` encountered Windows path-length errors from legacy fixture names. A second isolated worktree uses a shorter directory path. Original reference and staged content remain available.

### Latest local verification

The second complete run used the `dfqa` snapshot and manifest SHA-256 `17baa5ba8cd84b636a1b8fceaa83f8dd9aed75c5c43b55860be9590f318b10eb`. The command was `python -m pytest -q --tb=short --basetemp <snapshot>/pytest --cov=DefFileGenerator --cov=web --cov-report=term --cov-report=xml`. Result `EXECUTED_FAIL` with 3,283 passed, 51 failed, 8 skipped, 4 warnings and 287 passing subtests in 235.44 seconds. It measured 10,180/13,675 lines (74.44%) and 3,943/5,608 branches (70.31%). The frontend count and isolated SMA generation now pass. Avoiding mutations from the SMA test exposed the missing exact STP 125-70 fixture and the production inverter floor of 323 versus 314 present. The 51 counts in the two runs refer to different test outcomes.

The follow-up diff against the second manifest identified one test-only typing and mock-binding edit. Its focused regression command `python -m pytest -q --tb=short --basetemp .pytest_cache/audit-final-smoke DefFileGenerator/tests/test_discovery_audit_regressions.py DefFileGenerator/tests/test_paired_catalog_metadata.py` passed 20 tests. `mypy --strict --follow-imports=silent DefFileGenerator/discovery DefFileGenerator/tests/test_discovery_audit_regressions.py DefFileGenerator/tests/test_paired_catalog_metadata.py` passed on 13 source files. A separate 184-test shard covered targeted CLI, Web, extraction, Classic, versioning and packaging behavior. Formatter and lint scans omit one inaccessible temporary pytest directory, `.audit-core-baseline-20261203`, which contains no tracked source.

The final production structural check ran after all eleven SMA tag corrections and passed 626/626. In fresh Windows environments the first candidate wheel's base install and two-register CLI conversion passed on Python 3.10.22, 3.11.17 and 3.12.15. The output digest matched the 3.15 wheel and standalone executable. The Windows matrix checks covered this sample only.

The offline discovery lifecycle probe processed 85 runs of the same synthetic 200-register CSV. After the initial ten runs, the Win32 handle count was 198 and stayed at 198 over the remaining 75. Traced Python retained memory changed from 7,343,574 to 7,347,102 bytes following collection. Peak traced memory was 12,729,282 bytes. These observations cover one process and document shape.

A second native Git merge from the shorter `dfm` worktree timed out after 180 seconds. This timeout affected the isolated integration attempt. Publication on `main` still requires reconciliation and the combined release gates.

### Integrated 0.5.0 candidate

The first two native merge attempts hit Windows path-length and time-limit failures. The third used a virtual Git merge tree in the isolated `dfi` worktree. All 34 conflict paths were reconciled. The integrated version retains upstream package, test and caching changes alongside the staged paired catalog and audit fixes.

| Check | State | Observed result |
| --- | --- | --- |
| `ruff check .`; `ruff format --check --output-format concise .`; `mypy DefFileGenerator web`; `bandit -r DefFileGenerator web -ll -q`; `uv lock --check --offline` | EXECUTED_PASS | Formatting covered 3,215 files. Configured mypy passed on 203 source files. Lock check resolved 61 packages. |
| `node DefFileGenerator/tests/interface_frontend_contracts.js web/static/app.js` | EXECUTED_PASS | Edit events preserve zero addresses and the complete register collection. |
| Integrated discovery, app, SunSpec, package and versioning shards | EXECUTED_PASS | 105 and 75 passing tests in the two recorded subsets. |
| `python scripts/validate_production.py` | EXECUTED_PASS | 626 paired profiles accepted by the structural verifier. |
| `uv build --project <integration> --python <installed-python> --no-build-isolation --offline --out-dir <output>`; clean wheel install; `python build_exe.py --target all --zip` | EXECUTED_PASS | 0.5.0 wheel and sdist, clean CLI smoke, and Windows GUI and CLI binaries plus a ZIP. |
| `python -m pytest -q --tb=short --basetemp <temp>/dfi-final-pytest --cov=DefFileGenerator --cov=web --cov-report=term --cov-report=xml` | EXECUTED_FAIL | 3,382 passed, 55 failed, 5 skipped, 4 warnings, 569 subtests passed in 233.23 seconds. Line coverage 76.90% and branch coverage 73.26%. Full output is retained as `dfi-final-pytest.log` in the local temp directory. |

The remaining failures concern historical paths and equipment contracts, mirror contents, and inventory thresholds. The consolidated production index has 314 inverter files where the legacy test requires 323. Three upstream cache tests require a production inventory of at least 1,000 files, and the paired inventory has 626. The preceding 0.5.0 tree contains a specific 464-register SMA STP 125-70 profile. The consolidated Core2 profile has 1,490 rows and a different model header. Reinstating an alias to the latter would obscure the missing exact-model profile.

Phase A is INCOMPLETE_REWORK. Phase B is COMPLETE as a design. The integration result is retained on local branch `audit/integrate-tree-20261203`. Publication awaits successful release gates.

### Catalog compatibility and consolidation

Recovered 612 production pairs and restored historical variants across the designated catalog roots and the Mars delivery bundle. Restored files retain their published filenames under separate ranges. Their notes pin the historical Git blobs. The SMA SC2xxx CSV preserves the transformer temperature row at register 30955 and removes its incorrect battery-state tag. The source refresh preserves provenance, and consolidation preserves `Legacy_*` ranges and leaves their contents in place.

The recovery checked register-level duplication and reserved names before restoring the wider production inventory. It excluded profiles with unresolved collisions, non-release names and path-length problems. The production library now contains 1,238 CSV and INI pairs, including 594 names classified by the inverter prefix. The compatibility inventory retains unsupported mirror conflicts for explicit source reconciliation.

| Check | State | Observed result |
| --- | --- | --- |
| `python scripts/validate_production.py` | EXECUTED_PASS | 1,238 of 1,238 paired profiles. |
| `python -m pytest -q --tb=short --basetemp <temp>/dfi-compat-validation --cov=DefFileGenerator --cov=web --cov-report=term --cov-report=xml` | EXECUTED_FAIL | 5,066 passed, 7 failed, 5 skipped, 4 warnings, and 581 passing subtests in 333.83 seconds. Line coverage 76.62%, branch coverage 71.73%. Recorded before the final legacy path and FoxESS verification updates. |
| `python -m pytest -q --tb=short -p no:cacheprovider --basetemp <temp>/dfi-latest-focused DefFileGenerator/tests/test_versioning.py DefFileGenerator/tests/test_paired_catalog_metadata.py DefFileGenerator/tests/test_webdynsun_ini.py DefFileGenerator/tests/test_foxess_p3_h3_pro.py` | EXECUTED_PASS | 27 passed, including both FoxESS assertions that failed in the prior complete run. |
| `python -m mypy --strict --follow-imports=silent DefFileGenerator/discovery DefFileGenerator/tests/test_discovery_audit_regressions.py DefFileGenerator/tests/test_paired_catalog_metadata.py` | EXECUTED_PASS | 13 checked source files. |
| `uv build --project <integration> --python <installed-python> --no-build-isolation --offline --out-dir <temp>/dfi-compat-dist` | EXECUTED_PASS | 0.5.0 wheel and sdist built before the final range path correction. |

Remaining catalog findings include ABB PVS100/120 (1,143 versus 986 rows), Carlo Gavazzi EM210 (115 versus 230 rows and different function/type entries), Huawei V4 (missing in the compatibility library, 414 versus 365 rows in the staging mirrors), Kaco NX1 (different tags and actions) and Sungrow LC3000 (1,832 versus 916 rows). Treat them as unresolved applicability and promotion decisions until row-level documentation confirms which bytes should be synchronized. No conflicting register map was overwritten.

Phase A remains INCOMPLETE_REWORK. Phase B remains complete as a design. The integration branch is available for review while the release gates for `main` remain open.

### Mirror reconciliation follow-up

The Carlo Gavazzi EM210 publication, compatibility and staging targets now match. The local manufacturer protocol (Rev. 4, page 3) establishes that functions 03 and 04 expose the same values. The previous staging halves repeated the same addresses using function 04 and U16, including 89 rows with a different value type. The mirrors now retain the production function 03 profile and its paired INI. The Huawei SmartLogger inverter compatibility mirror is stored in a standalone range so source refresh and consolidating the logger profile preserve the inverter filename and evidence.

`python -m pytest -q --tb=short -p no:cacheprovider --basetemp <temp>/dfi-em210-targeted DefFileGenerator/tests/test_carlogavazzi_definitions_suite.py DefFileGenerator/tests/test_versioning.py DefFileGenerator/tests/test_paired_catalog_metadata.py` returned EXECUTED_PASS with 18 tests.

### GitHub review checkpoint

The integrated releases are published for review in [draft PR #729](https://github.com/Cylae/DefFileGenerator/pull/729), based on `main`. Validation ran with network-share tests disabled. The catalog code and data remained local during verification, and the shared source library was treated as read-only.

| Check | State | Observed result |
| --- | --- | --- |
| `python -m pytest -q --tb=short --basetemp <temp>/dfi-release-validation --cov=DefFileGenerator --cov=web --cov-report=term --cov-report=xml` | EXECUTED_FAIL | 5,070 passed, five failed, five skipped, four warnings, and 581 passing subtests in 333.60 seconds. Line coverage 76.71% and branch coverage 70.95%. The full run began at `cebdd451`, before the EM210 follow-up. |
| Final catalog regression shard at `015c2ade` | EXECUTED_FAIL | 53 passed and four failed in 25.20 seconds. Carlo Gavazzi and both FoxESS checks passed. The remaining mirror assertions are ABB, Huawei, Kaco, and Sungrow. The exact test list and failures are recorded in `dfi-post-push.log` in the local temp directory. |
| `python scripts/validate_production.py` | EXECUTED_PASS | 1,238 of 1,238 production pairs at `015c2ade`. |
| `ruff check DefFileGenerator scripts web`; `ruff format --check --output-format concise DefFileGenerator scripts web`; `mypy DefFileGenerator web`; `bandit -r DefFileGenerator web -ll -q`; `uv lock --check --offline` | EXECUTED_PASS | 221 files checked for format, 203 source files type checked with repository settings, and 61 dependencies resolved. |
| `python -m pip check`; `uv build --project <integration> --python <installed-python> --no-build-isolation --offline --out-dir <temp>/dfi-release-dist` | EXECUTED_PASS | No broken requirements. The final implementation built the 0.5.0 wheel and sdist. |
| `python -m mypy --strict DefFileGenerator web` | EXECUTED_FAIL | 1,526 errors in 104 files across 203 checked source files. |
| Webdyn consumer import, physical-device interoperability and absent R&D reference | EXTERNALLY_BLOCKED | The verification environment does not provide an applicable consumer, device setup or R&D Huawei V4 reference. |

The reusable source matches for the remaining mirrors still require model and variant confirmation. Phase A remains INCOMPLETE_REWORK. Phase B remains complete as a design. The draft stays open while the release gates for `main` remain unresolved.

### Released mirror harmonization

The publication contract for the surveyed ABB, Huawei, Kaco and Sungrow profiles designates production as the reference for their shared filenames. Across the 144 alternate placements for 48 published profiles, 84 already matched, 13 were absent, and 47 pairs differed. The canonical placements now mirror both production files. All 47 prior pairs are available under distinct `Legacy_*` paths, with their original data and source provenance. Select an archived variant explicitly where its map matches the installed device and firmware. The promotion did not change production bytes.

The ABB PVS800-57B adapter-specific tests select the preserved 1,044-register profile by its exact historical location. The released PVS800 Generic pair has 3,977 registers and broader coverage. Both retain their original bytes and independent checks. The archived bytes matched their pre-promotion Git origin and SHA-256 for all 94 target files. The 21 catalog tests passed after pair synchronization, and strict mypy passed on the five synchronization test modules.
