# CLAUDE.md

**Cold relaunch:** read [`docs/PROGRESS.md`](docs/PROGRESS.md) first, then [`AGENTS.md`](AGENTS.md). Mandate copies: [`docs/mandate/`](docs/mandate/README.md).

The single source of truth for agent rules is [`AGENTS.md`](AGENTS.md) (see Section 8 for micro-commit, Modbus sourcing, Webdyn conformity, and token discipline). Cold-resume state also lives in [`.autonomy/state.json`](.autonomy/state.json) (`next_micro_task`, `work_log`, `vendor_watch`) and [`.autonomy/RESUME.md`](.autonomy/RESUME.md).

**Zero approximations:** every claim/count/address/scale/status needs verified evidence (`AGENTS.md` §1); label unverified items explicitly.

**Language:** English-only under [`MANDATE.md`](MANDATE.md) (supersedes prior French handoff preference).

**Write scope:** Writes only in this repository. External shares/repos/datasets are read-only; flag any needed external write in the report instead of doing it. `\\WDN-FILES.WEBDYN.COM\` is strictly read-only without explicit owner approval (`AGENTS.md` §1).

## Agent skills

### Issue tracker

Keep specs and tickets in local Markdown files under `.scratch/`. See [issue tracking](docs/agents/issue-tracker.md).

### Domain docs

Use a single context for Modbus definitions, with a root `GLOSSARY.md` when present and decisions in `docs/adr/`. See [domain docs](docs/agents/domain.md).

<!-- antigravity-worktreeconfig-guard -->
## Git & Worktree Constraints (Antigravity IDE Compatibility)
- NEVER enable extensions.worktreeConfig or set core.repositoryformatversion to 1.
- NEVER use git config --worktree or git sparse-checkout inside worktrees (both re-enable extensions.worktreeConfig, which breaks Antigravity's go-git backend).
- Always remove temporary worktrees via git worktree remove <path> and run git worktree prune before finishing a task.
