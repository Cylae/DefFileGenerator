# Development and release workflow

This is the engineering contract for changing the generator. It distinguishes repository behavior observed at `eecac655` from release requirements. Check [the process index](README.md) for phase boundaries. A green parser test cannot certify a device map.

```mermaid
flowchart TD
    A[Pin baseline commit and inventory] --> B[Assign owner and distinct reviewer]
    B --> C[Failing case and control first]
    C --> D[Implement on disjoint paths]
    D --> E[Local gates: lint, types, security, tests]
    E --> F{Differential parity and adversarial review}
    F -->|defect or unexplained difference| D
    F -->|approved| G[Record evidence and sign-off]
    G --> H[Commit, push, cold-room CI]
    H --> I{All gates green and zero vetoes?}
    I -->|no| J[Quarantine candidate and reopen gates]
    J --> D
    I -->|yes| K[Release candidate]
```

| Handoff | From | To | Required evidence |
|---|---|---|---|
| Baseline and ownership | Coordinator | Owner and reviewer | Commit, hooks path, dirty status, disjoint path map |
| Failing case | Owner | Reviewer | Reproducer command, control input, expected bytes, observed failure |
| Candidate diff | Owner | Reviewer | Exact diff, parity table, adversarial probes, local gate output |
| Sign-off | Reviewer | Coordinator | 6-axis verdict, rerun command, zero open vetoes |
| Release | Coordinator | CI / cold runner | Reviewed commit digest, ledger sign-off, clean-room report |

## Establish a recovery point

1. From the directory containing `pyproject.toml`, record `git rev-parse --show-toplevel`, `git rev-parse HEAD`, `git status --short --branch`, both working and staged diffs, `git worktree list`, `git tag --list` and `git config --get core.hooksPath`. Check for concurrent edits twice. Preserve user files, including untracked work and existing worktrees. Never clean, stash or check out over a live editor.
2. Pin a new local baseline tag to the chosen commit. Branch from it under an English topic name. When the checkout is changing, use an isolated full checkout of the commit and keep the original branch unchanged. Keep a separate byte snapshot of any working edits needed for integration. A commit tag alone cannot recover them. Compare snapshots again before handoff. Never assume a partially edited file is the release baseline.
3. Inventory the corpus from Git, then hash **physical** bytes from a full checkout. Git stores normalized text for gateway files. Honor [attributes](../../.gitattributes) when checking out. Preserve source bytes, fixture identities and both members of every pair. A catalog manifest is evidence to verify independently, never permission to refresh changed values.
4. Reserve a temporary output root per test, run and worker. Put transient experiments under ignored `scratch/` or system temporary storage. Reject targets aliasing inputs, manifests, diagnostics, history or another output. The shared vendor library is read-only. Keep live-device probes disabled.
5. Assign an owner and distinct reviewer before implementation. Follow [the challenge protocol](../../.autonomy/CHALLENGE_PROTOCOL.md). Split concurrent writes by path. Keep a root-cause test, change and its measurement together. Record work and next step in the control plane before committing. Never claim someone else's sign-off or publish a local checkpoint as a reviewed release.

## Ownership and dependencies

| Boundary | Code to inspect | Permitted handoff |
|---|---|---|
| Acquisition and revision inventory | `discovery/`, `catalog_service.py`, `sources/MANIFEST.json` | Immutable bounded bytes and a verified document record |
| Extraction | `extractor.py`, `extractors/`, vendor and SunSpec adapters | Candidates with coordinates, source literals and uncertainty. No gateway writes |
| Normalization | `core/ir.py`, `core/protocol_intel.py`, `core/types_and_addresses.py`, `semantics/` | Typed register facts plus explicit dispositions and evidence |
| Checking and lowering | `core/validator.py`, `core/compiler.py`, `core/backends/`, `webdynsun_ini.py` | Approved, immutable views, target bytes, diagnostics and counts |
| Persistence | `io_utils.py`, versioning and catalog services | Verified artifact sets, SHA-256 manifest and explicit publication outcome |
| Interfaces | `main.py`, `cli/`, `gui_parts/`, `web/`, `virtual_lab/` | Validated options, cancellation and result rendering. No separate address math |

Paths without a prefix above are relative to `DefFileGenerator/` for Python modules. The web service and data trees live at repository root. Inspect callers in scripts and compatibility facades too. At entry, `DefinitionCompiler.compile_rows` goes through a temporary CSV before rebuilding IR. Discovery and vendor writers also have separate paths. Treat these as migration hazards. A round trip through CSV cannot recover evidence, signedness intent or review decisions.

## Small change or replacement

- Write a failing case first. Freeze expected bytes from a manual calculation, explicit manufacturer example or independently checked historical result. Run against the baseline. Include one valid control and one nearby invalid input. Record path, assertion, command, status and output.
- State the compatibility surface including API calls, CLI flags, exit statuses, metadata, generated binaries, templates and optional extras. If replacing a subsystem, introduce an adapter and a schema version. Run both engines on immutable inputs into disjoint trees. Disable publication from the shadow execution.
- Compare exact paths, lengths, SHA-256, parsed rows, dispositions, semantic spans, endianness and reconstruction metadata. Classify **every** difference as proven defect correction, an explicitly specified profile change, or regression. A missing file, dropped duplicate or unexplained normalization blocks cutover. Keep adversarial oracles independent of production helpers.
- Only switch dispatch after parity or reviewed corrections, then remove superseded branches and configuration and repeat the suite. Roll back by selecting the last verified release and matching input manifest. Never write rollback data over raw evidence.
- Review with a second person or independent agent. Challenge malformed fields, path aliases, mathematical endpoints, cancellation after each side effect, resource limits and packaging in the installed environment. Require a reproducer for rejection and an independent rerun for acceptance. At three unsuccessful repairs escalate to an architectural decision record.

## Implementation standards

Use English for all new user-facing text, identifiers, tests and documentation. Use Python 3.11-compatible syntax for the established API. Type public and private functions. Confine unknown objects to adapters, narrow explicitly, and reject Python booleans as integers. Preserve decimal text until bounded finite conversion. Preserve zero. Never use truthiness for a missing register, coefficient or action. Reject duplicate mapping keys. Keep unit changes explicit with dimensional checks and matching gain adjustment.

Use immutable data across worker boundaries. Keep parser work off event loops. Limit document bytes, expansion, nested records, worker count and elapsed time. Apply one monotonic deadline across retries, redirects and reads. Pass executable and arguments separately with a controlled environment and bounded output. Stop new work on cancellation, close streams, reap processes and clean staging files. Use typed failures for input, evidence, protocol, representation, verification, persistence and cancellation as defined in [diagnostics](debugging-workflow.md). Never turn exceptions into a successful empty conversion.

Prefer pure deterministic transforms. Pass settings explicitly. Apply reviewed defaults, then the pinned device profile, then allowed invocation overrides. A conflict with source evidence requires review. Record effective non-secret settings and profile digest. Disable ambient network, OCR and writes by default in validation. Keep credentials in the host secret store or scoped CI environment. Exclude secrets, query strings, local usernames, cookies and document payloads from logs, manifests and test snapshots.

## Local and CI gates

Use a full checkout. Resolve Python from the selected environment and verify its module path. For linked worktrees pin `PYTHONPATH` to their root and use the owning checkout's environment. Clear this override when testing installed artifacts. Isolate caches, coverage data and working directories. Record tool versions alongside the lock digest.

```sh
git config core.hooksPath .githooks
uv sync --locked --extra web --extra dev --extra build --extra pdf --extra imaging
uv run --no-sync python .autonomy/gatekeeper --quick
uv run --no-sync python scripts/dev_actions.py governance-audit
uv run --no-sync python scripts/dev_actions.py docs-audit
uv run --no-sync python scripts/validate_production.py
uv run --no-sync python -m DefFileGenerator.main catalog verify --json
uv run --no-sync python -m pytest -q --tb=short -p no:cacheprovider
uv run --no-sync python .autonomy/gatekeeper --full
```

Check the exit code of each command before relying on its output. Run strict mypy on product modules, Ruff lint and format checks, Bandit, dependency integrity and advisory checks, JS bundle and DOM parity, independent catalog oracles and fuzz cases. Save coverage totals including covered and total branches. Require at least 75% with branch measurement and report branch-only coverage separately. Verify clean installation from sdist through wheel outside the checkout. Compare required assets with the PyInstaller spec, exercise entry points, and record untested OS and optional features. A passing package integrity check cannot replace a vulnerability scan.

Use the [CI workflow map](../ci-workflows.md) for job versions and triggers. Full verification requires PDF extraction and PNG rendering. The core dependency audit uses `.[dev,web]` and does not cover those extras. Check optional dependencies separately before distributing builds that bundle them.

Keep changes local until the milestone passes validation. Batch approved commits and their review ledger into a single push. Preserve the existing Git repository format when using worktrees. Never enable worktree-specific configuration or sparse checkout in linked worktrees.

The executable LF-only POSIX hooks run `--staged` before commit and `--quick` before push. Run `python scripts/dev_actions.py repo-hygiene --staged` on the intended index. No hook bypasses. CI must use the same lock, interpreter matrix and assertions, with read-only permissions by default, minimal job-specific write grants, explicit timeouts and concurrency groups. Parse YAML, JSON and TOML, inspect expression interpolation in shell steps, pin actions to reviewed immutable revisions, and keep untrusted input in quoted environment variables. Never execute PR code in a privileged context. Match approval and merge to the reviewed commit. Record remote checks separately from local replay. **Baseline gap for Stage 2/3:** several workflows still use floating major action tags (`actions/checkout@v7`, `softprops/action-gh-release@v3`) and unpinned `pip-audit uv`; reconcile them against the immutable-revision requirement or record an explicit exception in the delivery report.

## Candidate and release

1. Use a reviewed lock change for each dependency change. Check license and supported platforms. Build from the same commit, locked tools and fixed build epoch. Keep locale, timezone and file ordering stable. Compare repeated package inventories and hashes. Report any packaging variation independently of definition determinism.
2. Keep version metadata, CLI, wheel and changelog consistent. Version incompatible public changes as breaking, backward-compatible additions as minor and fixes as patch. Identify the input corpus and target profile separately from the package version.
3. On a committed candidate use `python .autonomy/gatekeeper --review-digest`. Require independent evidence for every active ledger entry tied to that digest. Commit the ledger alone. Historical approvals do not transfer. Recheck `--check signoff` then `--clean-room` from a clean disposable checkout. The cold runner updates tracked state after checking the candidate. Keep its reports attached to the original commit.
4. Require the [generation checks](definition-generation-workflow.md), fresh CI, no open vetoes, no unresolved high or critical findings, and reviewed diffs before release. If a capability is unavailable, state that explicitly and keep the gate open. Do not tag a release, send artifacts externally or operate hardware on the strength of a local test.

## OPEN-S2 study items

- Compare isolation, replacement and supported version pins for dependencies without an upstream fix.
- Whether `docs/fr/*` remains mirrored or English-only per mandate (translation lag risk).
- Worktree automation vs Antigravity `go-git` constraints in CI agents.
