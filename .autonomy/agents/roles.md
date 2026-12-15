# Builder <-> Challenger Pairing Matrix & Escalation Index

Every task in [`.autonomy/backlog.json`](../backlog.json) and every engineering stream in [`.autonomy/challenge_ledger.json`](../challenge_ledger.json) is governed by the [Challenge Protocol](../CHALLENGE_PROTOCOL.md) with strict separation (`owner_agent != challenger_agent`).

## Pairing Matrix

| Canonical Agent ID | Legacy Alias(es) | Spec File | Primary Domain | Default Paired Challenger |
|---|---|---|---|---|
| `archaeologist` | `archaeology` | [`archaeologist.md`](archaeologist.md) | Read-only forensic discovery & layout inventory | `architect` |
| `architect` | `architecture` | [`architect.md`](architect.md) | Control plane, packaging SSOT, CI, docs & ADRs | `adversarial-qa` |
| `parser-pipeline` | `parser` | [`parser-pipeline.md`](parser-pipeline.md) | Multi-format document extraction & register normalization | `adversarial-qa` |
| `modbus-validator` | `modbus`, `domain` | [`modbus-validator.md`](modbus-validator.md) | WebdynSunPM CSV, Classic INI, SunSpec & SunPM tags | `virtual-lab` |
| `cli-web-ux` | `cli`, `web` | [`cli-web-ux.md`](cli-web-ux.md) | CLI (`DefFileGenerator/main.py`), GUI & FastAPI Web Studio | `adversarial-qa` |
| `virtual-lab` | `lab` | [`virtual-lab.md`](virtual-lab.md) | Loopback Modbus TCP simulator & isolated wheel smoke | `modbus-validator` |
| `adversarial-qa` | `qa` | [`adversarial-qa.md`](adversarial-qa.md) | Hostile-manual fuzzing, DDE defense & cold verification | `architect` |
| `remediation-debugger` | `remediation` | [`remediation-debugger.md`](remediation-debugger.md) | Root-cause diagnosis & `repair-*` ticket fixes | `adversarial-qa` |

## Escalation Index

1. **Round 1 -> Round 2 -> Round 3**: Builders submit Evidence Packets; paired Challengers attack on the 6-Axis Challenge Rubric and supply falsifiable reproducers for any `VETO`.
2. **Self-Sign-Off Ban**: `gatekeeper_main.py` (`ordered()`) and `scripts/dev_actions.py` (`governance-audit`) reject any task or ledger entry where `owner_agent == challenger_agent` (resolved across legacy aliases).
3. **3-Retry Escalation (`retries >= 3`)**: When a `repair-*` ticket fails three times (`retries >= 3`), `gatekeeper_main.py` (`enqueue()`) sets `owner_agent = "architecture"` (canonical `architect`) while keeping `challenger_agent != "architect"` (`adversarial-qa`), and requires an ADR under [`docs/adr/`](../../docs/adr/0002-virtual-modbus-lab-and-fuzz-corpus.md).
4. **Independent Cold Certification**: Only `.autonomy/gatekeeper --clean-room` passing all gates (including `Governance audit` and `>= 75%` branch coverage) with zero open vetoes may write `.autonomy/DONE.json`.
