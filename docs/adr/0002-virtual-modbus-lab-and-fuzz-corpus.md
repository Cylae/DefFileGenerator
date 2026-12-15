# ADR-0002: Virtual Modbus TCP Lab and Deterministic Hostile-Manual Fuzz Corpus

- **Status:** Accepted
- **Date:** 2026-12-15

## Context

Static fixture checks and mocked unit tests cannot catch end-to-end wire encoding, `N` vs `N+1` register offset drift, multi-chunk FC03/FC04 transfers above 125 words, 64-bit Classic `.ini` `_HI`/`_LO` reconstruction, or parser crash/DDE-injection regressions under malformed inputs. In addition, the project verification pipeline scans `DefFileGenerator/`, `web/`, and `scripts/` with `bandit -ll` and enforces zero-test hygiene under `tests/` and deterministic wheel packaging via `DefFileGenerator.spec`.

## Decision

1. **In-Package Loopback Virtual Modbus TCP Simulator (`DefFileGenerator/virtual_lab/`):**
   - Implemented `DefFileGenerator/virtual_lab/modbus_sim.py` using pure standard-library sockets bound strictly to `127.0.0.1` on an ephemeral port (`0`), with lazy re-exports in `DefFileGenerator/virtual_lab/__init__.py` to keep `python -m DefFileGenerator.virtual_lab.modbus_sim` free of `runpy` warnings.
   - Models three reference equipment units: Unit 1 Solar Inverter (`STATUS`, `F32 P_AC`, `U64 E_TOT` plus Classic `.ini` `split_64bit=True`), Unit 2 Smart Meter (`I16` scale factor, `F32` voltage, scaled `U16`, and `address_offset=-1` PDU realignment), and Unit 3 Flagship BESS Container (`260` FC04 cell voltages requiring multi-chunk reads and `80` temperature channels with `-40` offset).
   - Registered `DefFileGenerator.virtual_lab` and `DefFileGenerator.virtual_lab.modbus_sim` in `DefFileGenerator.spec` and `pyproject.toml` so they ship inside wheels and pass strict mypy.

2. **Deterministic Hostile-Manual Generator & Fuzz Suite:**
   - Added `scripts/generate_hostile_manuals.py` using seeded SHA-256 arithmetic (no `random` module, zero Bandit B311 findings) and deterministic ZIP/timestamp normalization for generated `.xlsx` files.
   - Added `tests/fuzz/test_hostile_manuals_fuzz.py` and `tests/virtual_lab/test_closed_loop.py` without nested `__init__.py` files to satisfy `scripts/dev_actions.py repo-hygiene`.

3. **Gatekeeper Integration:**
   - Extended `.autonomy/gatekeeper_main.py` with `--full`, `--check {audit-artifacts,sandbox,security-fuzz}`, a cold-venv `Virtual Modbus lab` step inside `Run.cold()`, and `virtual-lab` / `fuzz-corpus` tasks in `.autonomy/backlog.json`.

## Consequences

- Every `.autonomy/gatekeeper --clean-room` run installs the built wheel into a fresh virtual environment, executes live closed-loop Modbus TCP polling via `--self-test`, and runs both `tests/virtual_lab/test_closed_loop.py` and `tests/fuzz/test_hostile_manuals_fuzz.py` under full branch coverage tracking.
