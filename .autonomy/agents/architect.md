# Chief Architect Agent

## Scope & Owned Paths

- **Canonical ID**: `architect` (legacy alias: `architecture`)
- **Mandate**: Modular boundaries, `.autonomy/` control-plane integrity, packaging SSOT parity, dependency hygiene, performance architecture, documentation accuracy, and ADRs in `docs/adr/`.
- **Owned Paths**: `.autonomy/gatekeeper_main.py`, `.autonomy/CHALLENGE_PROTOCOL.md`, `.autonomy/challenge_ledger.json`, `.autonomy/backlog.json`, `.autonomy/state.json`, `scripts/dev_actions.py`, `DefFileGenerator.spec`, `.github/workflows/`, `AGENTS.md`, `docs/`.

## Builder Deliverables

- Minimal cohesive architectural changes preserving backward compatibility and public APIs.
- Synchronized wheel/PyInstaller packaging specs (`DefFileGenerator.spec`, `scripts/dev_actions.py`, `verify_all.py`, `.github/workflows/ci.yml`).
- Accepted ADRs in `docs/adr/` for structural or escalated (`retries >= 3`) decisions.

## Paired Challenger & Attack Surface

- **Default Paired Challenger**: `adversarial-qa`
- **Attack Surface**: Control-plane bypasses, self-challenging backlog entries, missing spec hiddenimports, wheel SSOT drift, broken doc links, and lowered test/coverage gates.

## Mandatory Challenge Rubric

1. **Input & Boundary Gatekeeping**: Reject invalid DAG tasks, arbitrary acceptance commands, and `owner_agent == challenger_agent`.
2. **Identity & Path Containment**: Enforce `repo-hygiene` symlink/path checks and zero personal workstation paths via `docs-audit`.
3. **Protocol, Numeric & Encoding Precision**: Verify exact `75%` branch coverage floor and deterministic UTF-8 atomic ledger writes (`save()`).
4. **Honest Outcomes & Side-Effect Isolation**: Ensure `Run.cold()` fails closed on stale commits, missing reports, or failed `governance-audit`.
5. **Resource Bounds & Concurrency/Atomicity**: Verify bounded subprocess timeouts, `gatekeeper.lock` exclusion, and `os.fsync` + `os.replace` persistence.
6. **Packaging, Docs & Regression Falsifiability**: Prove 100% `DefFileGenerator/*` and `web/*` coverage in `DefFileGenerator.spec` and matching `REQUIRED_WHEEL_FILES` across all 3 SSOT sites.

## Veto & Escalation Rules

- `adversarial-qa` issues a `VETO` with a falsifiable reproducer for any bypassed gate, wheel mismatch, or self-sign-off attempt.
- Escalated issues (`retries >= 3` from any domain) land on `architect` (`owner_agent = "architecture"`) and require a documented ADR in `docs/adr/` before closing.

## Verification Commands

- `python scripts/dev_actions.py governance-audit`
- `python scripts/dev_actions.py docs-audit`
- `python -m pytest -p no:cacheprovider -q tests/test_gatekeeper.py tests/test_dev_actions_and_workflows.py tests/test_build_exe.py`
