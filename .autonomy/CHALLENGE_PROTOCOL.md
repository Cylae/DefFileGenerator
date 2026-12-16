# Permanent Builder <-> Challenger Adversarial Protocol

Every non-trivial change in `DefFileGenerator` executes under an adversarial **Builder <-> Challenger** contract enforced by [`.autonomy/gatekeeper_main.py`](gatekeeper_main.py), [`.autonomy/challenge_ledger.json`](challenge_ledger.json), and [`scripts/dev_actions.py`](../scripts/dev_actions.py) (`governance-audit`).

## 1. Core Separation Invariant

- **Mandatory Disjoint Pairing (`owner_agent != challenger_agent`)**: No Builder agent may challenge or sign off on its own backlog task or stream.
- **Registry Enforcement**: Every `owner_agent` and `challenger_agent` must resolve to a canonical agent ID in `AGENT_REGISTRY` (`archaeologist`, `architect`, `parser-pipeline`, `modbus-validator`, `cli-web-ux`, `virtual-lab`, `adversarial-qa`, `remediation-debugger`). Legacy aliases (`architecture`, `archaeology`, `parser`, `modbus`, `domain`, `cli`, `web`, `lab`, `qa`, `remediation`) resolve strictly to their canonical counterparts when checking `owner_agent != challenger_agent`.
- **Canonical Pairing Matrix**: Defined in [`.autonomy/agents/roles.md`](agents/roles.md) and codified as `DEFAULT_CHALLENGER` in [`.autonomy/gatekeeper_main.py`](gatekeeper_main.py).

## 2. The 3-Round Adversarial Loop

### Round 1 — Builder Evidence Packet
Before requesting sign-off, the Builder agent produces a concrete Evidence Packet containing:
1. Exact list of modified files within its disjoint ownership boundary.
2. Modified symbol names and implemented behavior grounded in read files.
3. Exact verification commands run after the final edit (`ruff`, `mypy`, `bandit`, targeted `pytest`) with verbatim pass counts.
4. Proof of regression coverage (test that fails without the fix and passes with it).

### Round 2 — Hostile Attack on the 6-Axis Challenge Rubric
The paired Challenger attacks the Builder Evidence Packet across all **6 Challenge Rubric Axes**:
1. **Input & Boundary Gatekeeping**: `None`, empty payloads, `NaN`/`Infinity`, negative/oversized values, malformed Unicode/BOM, bool-vs-int coercion.
2. **Identity & Path Containment**: Symlink/hardlink aliases, `..` traversal, library containment, target pinning across requests/tabs.
3. **Protocol, Numeric & Encoding Precision**: Modbus `N` vs `N+1` offset math, word/byte order, signedness, 64-bit splitting, UTF-8 without BOM, CRLF, sub-micro scaling.
4. **Honest Outcomes & Side-Effect Isolation**: Zero false-success exit codes, zero silent fallthroughs after side effects, explicit failure diagnostics.
5. **Resource Bounds & Concurrency/Atomicity**: Explicit page/cell/worker/timeout bounds, `staged_text_output` / `os.fsync` + `os.replace`, non-blocking UI/event loops.
6. **Packaging, Docs & Regression Falsifiability**: `DefFileGenerator.spec` hiddenimports, wheel SSOT parity, accurate docs, and falsifiable regression tests.

Any Challenger rejection **must** include a concrete **Falsifiable Reproducer** (exact input, test case, or command showing the failure) and sets the ledger entry verdict to `VETO`.

### Round 3 — Verified Fix & Independent Sign-Off
1. The Builder resolves every `VETO` finding with a minimal root-cause fix and adds the Challenger's reproducer as a permanent regression test in the owning `tests/` domain suite.
2. The Challenger independently re-runs the reproducer and verification gates on the unedited final state.
3. Only after every finding passes independently does the Challenger send an independent verdict to the coordinator. The coordinator alone records `status: "SIGNED_OFF"` and `verdict: "PASS"` in [`.autonomy/challenge_ledger.json`](challenge_ledger.json).

## 3. Veto Power & 3-Retry Escalation

- **Challenger Veto**: Any open `VETO` in [`.autonomy/challenge_ledger.json`](challenge_ledger.json) blocks the task from transitioning to `VERIFIED` and blocks the `release` gate.
- **3-Retry Escalation (`retries >= 3`)**: When a repair ticket reaches `retries >= 3`, `.autonomy/gatekeeper_main.py` automatically escalates `owner_agent` to canonical `"architect"` (legacy alias `"architecture"` remains supported via `LEGACY_AGENT_ALIASES`) while keeping `challenger_agent != "architect"` (paired with `adversarial-qa`).
- **Mandatory ADR**: Any escalated root cause (`retries >= 3`) or structural boundary change requires an Architectural Decision Record under `docs/adr/` (following [`docs/adr/0001-verification.md`](../docs/adr/0001-verification.md) and [`docs/adr/0002-virtual-modbus-lab-and-fuzz-corpus.md`](../docs/adr/0002-virtual-modbus-lab-and-fuzz-corpus.md)).
