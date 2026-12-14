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
