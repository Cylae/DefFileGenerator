# Autonomous Execution Resume

This file is the recovery procedure for a fresh agent session. It is intentionally
command-oriented: every claim must be checked against the current worktree.

1. Verify the worktree with `git status --short --branch` and confirm the branch in `.autonomy/state.json`.
2. Read `.autonomy/state.json` and `.autonomy/PROGRESS.md`.
3. Inspect ready work with `python -c "import json; d=json.load(open('.autonomy/backlog.json', encoding='utf-8')); print([t for t in d['tasks'] if t['status'] != 'VERIFIED'])"`.
4. Run `python .autonomy/gatekeeper --check audit-artifacts` and then `python .autonomy/gatekeeper --quick`.
5. Select the first pending task whose dependencies are all `VERIFIED`; do not bypass a failed dependency.
6. Dispatch only disjoint work scopes, record active agents in `state.json`, and preserve all pre-existing changes.
7. Run the task acceptance command, capture its real output under `.autonomy/logs/`, then update the task evidence and status.
8. Commit each verified milestone atomically, update the commit hash and progress log, and repeat until the clean-room gate and `DONE.json` are genuinely verified.
