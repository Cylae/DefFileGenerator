# Autonomy Control Plane (`.autonomy/`)

Persistent orchestration, verification, and handoff state for `DefFileGenerator`.

## Contract Files

- `backlog.json`: Machine-readable DAG of all tracked work items and `repair-*` tickets. Every non-`release` task must be listed in `release.depends_on`, and every task declares `acceptance_cmd: "python .autonomy/gatekeeper --clean-room"`.
- `state.json`: Latest verified branch, commit SHA, phase (`EXECUTED_PASS` / `EXECUTED_FAIL`), architectural decision records, and retry counters.
- `RESUME.md`: Session recovery steps for cold restarts.
- `gatekeeper` / `gatekeeper_main.py`: Single verification entry point supporting `--staged`, `--quick`, `--full`, `--clean-room` (default), and `--check {audit-artifacts,sandbox,security-fuzz}`.
- `last_report.json` / `logs/`: Git-ignored runtime reports and execution logs.
- `DONE.json`: Final clean-room verification evidence written only when `--clean-room` exits `0` with all backlog tasks `VERIFIED`.
- `agents/`: Role definitions for isolated discovery, architecture, protocol, parser, UX, virtual-lab, QA, and remediation passes.
