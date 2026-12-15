# Autonomy Control Plane (`.autonomy/`)

Persistent orchestration, adversarial Builder <-> Challenger governance, and verification evidence for `DefFileGenerator`.

## Contract Files

- [`CHALLENGE_PROTOCOL.md`](CHALLENGE_PROTOCOL.md): Permanent 3-round Builder <-> Challenger protocol, 6-axis Challenge Rubric, `owner_agent != challenger_agent` veto power, and 3-retry escalation rules.
- [`challenge_ledger.json`](challenge_ledger.json): Machine-readable ledger tracking active and completed Builder <-> Challenger pairings, rounds, verdicts, and independent sign-offs.
- [`backlog.json`](backlog.json): Machine-readable DAG of all tracked work items and `repair-*` tickets. Every task declares `owner_agent`, `challenger_agent != owner_agent`, and `acceptance_cmd: "python .autonomy/gatekeeper --clean-room"`, and every non-`release` task is listed in `release.depends_on`.
- [`state.json`](state.json): Latest verified branch, commit SHA, phase (`EXECUTED_PASS` / `EXECUTED_FAIL`), catalog/manifest facts, ADRs, and retry counters.
- [`RESUME.md`](RESUME.md): Session recovery steps for cold restarts.
- `gatekeeper` / [`gatekeeper_main.py`](gatekeeper_main.py): Single verification entry point supporting `--staged`, `--quick`, `--full`, `--clean-room` (default), and `--check {audit-artifacts,sandbox,security-fuzz,governance,signoff}`.
- `last_report.json` / `logs/`: Git-ignored runtime reports and execution logs.
- `DONE.json`: Final clean-room verification evidence written only when `--clean-room` exits `0` with all backlog tasks `VERIFIED` and branch coverage `>= 75%`.
- [`agents/roles.md`](agents/roles.md) & `agents/*.md`: Canonical 8-role Builder <-> Challenger Pairing Matrix, 6 mandatory H2 contract sections, and escalation rules (`archaeologist`, `architect`, `parser-pipeline`, `modbus-validator`, `cli-web-ux`, `virtual-lab`, `adversarial-qa`, `remediation-debugger`).

## Dispatch a review

Start a project session with the eight profiles in [.codex/agents](../.codex/agents). The coordinator dispatches them on demand. No background service runs. Reading only is an instruction to reviewers, so use an isolated checkout for untrusted work.

1. Ask the archaeologist to trace callers, fixtures and documentation. Choose the owner and independent reviewer from the [pairing matrix](agents/roles.md). Give each a task ID, scope, permitted paths, expected outputs and time budget. Queue pairs when slots are full.
2. Start the Builder and Challenger separately. Have the Challenger derive an expected result from source material before seeing the implementation. For a register conversion, have parser-pipeline trace the field, modbus-validator derive the CSV and INI addresses, and virtual-lab check decoded values independently. Include a negative control such as a bit offset crossing address 65535. Ask cli-web-ux to compare diagnostics and architect to run the documented example.
3. Exchange the Builder evidence and the independent counterexample. Route a veto back to the Builder with the failing input. Have the same reviewer rerun the regression and a valid control after the fix. Follow the [three rounds](CHALLENGE_PROTOCOL.md) and escalate repeated failures.
4. Commit the candidate before final review. Run `python .autonomy/gatekeeper --review-digest` on that commit. For each active ledger entry record the reviewer's explicit verdict, the digest in `candidate`, exact commands and observed results in `evidence`, and unresolved items in `findings`. Keep resolved reproductions in evidence. Only the coordinator edits the ledger. Commit the ledger alone. A change to any other tracked file requires fresh review.
5. Run `python scripts/dev_actions.py governance-audit` while working. Pending reviews are allowed here. A veto or escalation fails the audit. On a clean checkout run `python .autonomy/gatekeeper --check signoff` before `--clean-room`. Both require every entry to have distinct registered roles, at least three rounds, SIGNED_OFF and PASS, nonempty evidence, no outstanding findings and a matching digest. The tag publication job repeats the signoff check. The digest covers Git tree entries except the ledger and does not authenticate the reviewer. Protect ledger edits through human review. Historical DONE reports apply only to their recorded commit.
