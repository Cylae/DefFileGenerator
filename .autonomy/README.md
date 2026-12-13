# DefFileGenerator autonomy control plane

`.autonomy/` is the persistent execution ledger for repository hardening. It is
not a substitute for tests: application behavior remains authoritative only when
the versioned verification commands execute successfully.

## Files

- `backlog.json`: phase/DAG task ledger with acceptance commands and evidence.
- `state.json`: current phase, branch, discovered baseline, active agents, and last gate result.
- `RESUME.md`: eight-step recovery procedure for a fresh session.
- `PROGRESS.md`: factual milestone log.
- `gatekeeper`: cross-platform Python entry point for quick, full, focused, and clean-room gates.
- `agents/`: bounded role descriptions used when delegating disjoint work.
- `logs/`: ignored command output; never treat an absent log as a pass.
- `last_report.json`: ignored machine-readable report from the most recent gatekeeper run.
- `DONE.json`: written only after every backlog task and the clean-room gate are verified.

## Usage

From the repository root:

```powershell
python .autonomy/gatekeeper --check audit-artifacts
python .autonomy/gatekeeper --quick
python .autonomy/gatekeeper --full
```

`--clean-room` removes only explicitly named repository-local caches/build
directories and then runs the full suite. It never probes or writes the shared
`\\WDN-FILES.WEBDYN.COM` equipment library.
