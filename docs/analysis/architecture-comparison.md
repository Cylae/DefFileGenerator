# Selecting the register pipeline

## What we measured

The design question is where parsing stops and authoritative decisions start. We compared three ownership and persistence models on the same host and lock. They share the existing Python adapters, so the spike varies the boundary instead of conflating language, framework and hardware changes. No Rust or Go compiler resolved through `Get-Command` in this session. No compiled-language latency or memory claim follows from this comparison.

- **A. In-process compiler.** Parse into a list, project to immutable typed facts, validate the small benchmark schema, then render the evidence projection in memory.
- **B. Worker and parent.** A separate interpreter parses a batch and returns a JSON envelope. The parent reconstructs and checks the same facts. Either process can fail independently. The parent owns all output authority.
- **C. Relational staging.** Store extracted records in a transaction with a unique document and physical line key. Select in explicit order and build the same typed facts. SQLite is in-memory for this experiment, so these timings exclude disk durability.

Run in the repository root with the locked Python 3.12 environment. The [harness](../../benchmarks/compare.py) samples 24 evenly spaced paths from the sorted 969 production CSVs. It feeds identical UTF-8 bytes with original line endings through all modes. The parent rotates launch order across five repetitions and fails on any unequal output digest. The [raw observations](../../benchmarks/comparison.json) include every sample. Reproduce with `python benchmarks/compare.py --count 24 --repeats 5`.

The input envelope was 312,868 bytes, SHA-256 `b21cdaf4de80b4ddec32712726cc15aeee9bdd508b88cb60b8136f66f17f22d0`. All 15 runs produced the same 824,991-byte representation of 4,781 records, SHA-256 `9b109b00ab918f938c1f809127895e76c630055cbf440a80c8292d64165d8b90`. This checks source digest, physical line, FC, address, type and every original field. The spike does not validate firmware or establish that a historical row is safe.

Windows 11 Pro 10.0.26300, Intel Core i5-13420H, 12 logical processors, about 15.6 GiB visible RAM, CPython 3.12.10 x64, Git 2.56.1.windows.2, uv 0.13.1 and Node 24.24.0. Other processes were active. The first cold A observation was 2,879.7 ms. Keep outliers and use medians. These figures are descriptive, with no timing assertion in CI.

| Design | Median batch ms | Cold batch ms | Documents/s | Rows/s | Peak parent KiB | Worker KiB | Extra transfer or DB bytes |
|---|---:|---:|---:|---:|---:|---:|---:|
| A | 43.643 | 396.660 | 549.9 | 109,548.7 | 50,656 | N/A | 0 |
| B | 361.077 | 640.685 | 66.5 | 13,240.9 | 59,968 | 27,644 | 759,445 |
| C | 142.865 | 436.736 | 168.0 | 33,465.2 | 41,584 | N/A | 1,232,896 |

Batch time includes parsing through hashing. Cold time includes launching a new Python process, imports, reading the envelope and reporting the result. Counts per second use median batch time. Peak working set comes from Windows GetProcessMemoryInfo. The worker samples its peak before encoding the outgoing envelope, a lower bound. Parent and worker peaks need not coincide. Database bytes are page count times page size. Process startup and disk activity vary with host load.

All three spikes run from the same script and standard library, so deployment of the spike requires the same Python installation and no compilation step. For the actual application, `uv sync --locked --extra web --extra dev --extra build --no-install-project --python 3.12` and `uv pip check` produced a compatible 56-package environment. With `SOURCE_DATE_EPOCH` set to the baseline commit time, `uv build --no-build-isolation --python .venv/Scripts/python.exe --out-dir scratch/validation/baseline` built a 1,317,957-byte sdist and a 969,801-byte wheel in 28.10 s. This is the common application baseline. Neither worker packaging nor SQLite persistence has a separately built application here. Do not equate wheel size with installed native dependencies. The [dependency study](dependencies.md) covers deployment and advisory exposure.

## Decision criteria, in priority order

| Criterion | A | B | C |
|---|---|---|---|
| Correctness and type safety | Immutable data and strict static checks after runtime admission | Same core plus explicit cross-process schema check | Same core plus uniqueness constraint. SQL affinity alone cannot validate protocol types |
| Integrity | Requires explicit evidence through transforms | Explicit wire contract and parent reconciliation, at a serialization cost | Transactions and foreign keys can help version joins. Input order needs a key |
| Security | Parser shares all process capabilities | Killable process. Needs separate OS privileges for hostile native parsers | Database adds no parser isolation. Bind values and never load external DB files |
| Reliability | Smallest failure surface, cannot preempt native code reliably | Deadline and crash containment if parent rejects partial replies | Transactions help recovery, add connection and lock failure paths |
| Testability | Pure transforms easy to exercise and fuzz | Replay exact inputs, plus IPC truncation and cancellation tests | Test migrations, rollback, schema and concurrency as well as facts |
| Maintenance | One stack and one profile schema | Same stack, second entry point and explicit envelope lifecycle | Additional database schema, deployment and backup rules |
| Performance | Lowest observed median | Highest observed median and extra process | Additional copying, smallest measured parent peak |
| Operations and onboarding | Reviewed files, diff by Git, no service | Same profile, add worker launch and resource limits to Windows and Linux packaging | Better ad hoc joins, extra migrations for new claims |
| Developer experience and UI | Existing CLI and Python API | Same CLI with job-level error translation | Requires inspection tools to see intermediate state |

Correctness takes precedence over any speed gain. Select a single architecture in [the ADR](../adr/0001-chosen-architecture.md). A fresh process limits crash propagation. It is not a security sandbox. No benchmark here authorizes arbitrary executable content.

## Differential reference

Run `python benchmarks/golden.py` from the checkout. The registry was created once with `--freeze` on `paired-baseline-eecac655` after a clean tracked-input check. It refuses to overwrite an existing registry. It covers 993 PM files, 986 Classic files and four examples or fixtures, including the supplementary catalog. The initial rerun reported `changes=0` in 10.219 seconds. CSV records store physical SHA-256, byte length, data count, legacy Classic render SHA-256, skip count and skip-list SHA-256. INI and fixture records store physical SHA-256 and length. The two Classic references serve different purposes. A newly rendered file is compared to the same baseline function call, not assumed equal to an archived INI with different packing options. Review any differential by path. The [CHINT CLI benchmark](../../benchmarks/compile_meter.py) additionally checks cold compilation into independent directories. These checks complement the [case studies](case-studies.md).
