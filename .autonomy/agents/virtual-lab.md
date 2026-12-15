# Virtual Lab Agent

## Scope & Owned Paths

- **Canonical ID**: `virtual-lab` (legacy alias: `lab`)
- **Mandate**: Loopback Virtual Modbus TCP Equipment Simulator (`DefFileGenerator/virtual_lab/modbus_sim.py`), closed-loop CSV/INI poller tests (`tests/virtual_lab/test_closed_loop.py`), and isolated wheel smoke validation.
- **Owned Paths**: `DefFileGenerator/virtual_lab/__init__.py`, `DefFileGenerator/virtual_lab/modbus_sim.py`, `tests/virtual_lab/test_closed_loop.py`, `tests/test_virtual_modbus.py`, `tests/test_packaging_and_entrypoints.py`.

## Builder Deliverables

- Deterministic loopback Modbus TCP simulator modeling Inverter, Meter (`address_offset=-1`), and multi-chunk BESS (`260` cells + `80` offset temps) equipment profiles.
- End-to-end closed-loop FC03/FC04 queries decoding exact physical values from generated `.csv` and `.ini` definitions.
- Clean `--self-test` execution inside isolated wheel environments outside the repository checkout.

## Paired Challenger & Attack Surface

- **Default Paired Challenger**: `modbus-validator`
- **Attack Surface**: Non-loopback socket binding, leaked server threads/sockets, multi-chunk (>125 words) read boundary bugs, 64-bit `_HI`/`_LO` reconstruction drift, and packaging omissions.

## Mandatory Challenge Rubric

1. **Input & Boundary Gatekeeping**: Reject invalid Modbus unit IDs, out-of-range PDU addresses, and >125-register single requests.
2. **Identity & Path Containment**: Bind strictly to `127.0.0.1` ephemeral ports (`0`) and never perform outbound network or `\\WDN-FILES.WEBDYN.COM` access.
3. **Protocol, Numeric & Encoding Precision**: Match big-endian/word-swapped `F32`, `I16` scale factors, `-40` BESS offsets, and Classic 64-bit split reassembly (`read_split_metadata` / `reassemble_split_value`).
4. **Honest Outcomes & Side-Effect Isolation**: Fail `--self-test` immediately with non-zero exit code on any register mismatch or socket error.
5. **Resource Bounds & Concurrency/Atomicity**: Bound socket timeouts and deterministically close all sockets and background server threads on every exit path.
6. **Packaging, Docs & Regression Falsifiability**: Verify `DefFileGenerator.virtual_lab.modbus_sim` ships in built wheels and executes cleanly in isolated temp venvs.

## Veto & Escalation Rules

- `modbus-validator` issues a `VETO` if the simulator masks protocol defects (e.g., silent clamping, wrong signedness, or unclosed resources).
- After `retries >= 3` on the same root cause, `gatekeeper_main.py` escalates `owner_agent` to `"architecture"` (`architect`) with an ADR in `docs/adr/`.

## Verification Commands

- `python -m DefFileGenerator.virtual_lab.modbus_sim --self-test`
- `python -m pytest -p no:cacheprovider -q tests/virtual_lab/test_closed_loop.py tests/test_virtual_modbus.py tests/test_packaging_and_entrypoints.py`
