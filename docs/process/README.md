# Process Engineering Index (Stage 1)

**Mandate:** [`MANDATE.md`](../../MANDATE.md) Stage 1 — process before production-code changes.  
**Language:** English only.  
**Write scope:** repository only; `\\WDN-FILES.WEBDYN.COM\` and external datasets are read-only.

This index unifies the four Stage 1 mechanics. Stage 2 studies open questions marked **OPEN-S2**.

## Documents

| Mechanic | Document |
|----------|----------|
| Development, branching, CI/hooks, versioning | [development-workflow.md](development-workflow.md) |
| Diagnostics, triage, fail-closed quarantine | [debugging-workflow.md](debugging-workflow.md) |
| Vendor doc research, archive, provenance | [documentation-research-workflow.md](documentation-research-workflow.md) |
| Extraction → IR → validation → serialization | [definition-generation-workflow.md](definition-generation-workflow.md) |
| Read-only repo baseline survey (Stage 2 input) | [baseline-survey.md](baseline-survey.md) |
| Supply-chain EXTERNALLY_BLOCKED (Pillow CVE) | [`../externally-blocked.md`](../externally-blocked.md) |

Related baselines (pre-existing, not Stage 1 drafts): [architecture.md](../architecture.md), [development.md](../development.md), [ci-workflows.md](../ci-workflows.md), [verification.md](../verification.md), ADRs [`0001`](../adr/0001-verification.md)–[`0005`](../adr/0005-canonical-modbus-ir-and-multi-target-compiler.md), domain skill [`.agent/skills/deffilegen-domain-standards/SKILL.md`](../../.agent/skills/deffilegen-domain-standards/SKILL.md).

## End-to-end flow

```mermaid
flowchart TB
  subgraph research [Documentation research]
    Disc[Discover official manuals]
    Arch[Archive once under sources/ + SHA-256]
    Prov[Provenance record]
  end
  subgraph pipeline [Definition generation]
    Ext[Untrusted extraction]
    Cand[Provenance-tagged candidates]
    IR[Canonical IR v3]
    Val[Domain validation / conflicts]
    Ser[Deterministic serializers]
    Aud[Output verification + audit manifest]
  end
  subgraph eng [Engineering loop]
    Dev[Change on feature branch]
    Gate[Local gates = CI gates]
    Tri[Reproduce → isolate → fix → regress]
  end
  Disc --> Arch --> Prov --> Ext
  Ext --> Cand --> IR --> Val --> Ser --> Aud
  Aud --> Dev
  Dev --> Gate
  Gate -->|fail| Tri
  Tri --> Dev
```

## Handoff contracts (no ambiguous boundaries)

| From → To | Artifact | Invariant |
|-----------|----------|-----------|
| Research → Extraction | `sources/<Mfg>/` file + `MANIFEST.json` entry | Single archived blob; SHA-256 identity |
| Extraction → IR | Candidate rows + `SourceFact` | Every register cites doc hash + locator |
| IR → Validation | `IRModel` / `IRRegister` | Bounds, FC, type, endianness, finite scale |
| Validation → Serialize | Approved IR only | Fail-closed on conflict/quarantine |
| Serialize → Catalog | `production/<Mfg>/<Range>/` CSV+INI+`VERSIONS.json` | UTF-8 no BOM, CRLF, `Modbus` header, pillars |
| Engineering → CI | Commit on PR branch | `dev_actions` parity; no `--no-verify` |

## Glossary alignment

| Term | Meaning in this repo |
|------|----------------------|
| SunPM CSV | 11-column `;` WebdynSunPM definition; protocol cell **`Modbus`** |
| Classic INI | WebdynSun `Modbus_RequestsTables` / `Modbus_VariablesTables` |
| IR v3 | `DefFileGenerator/core/ir.py` + `ir_schema_v3.json` |
| 5 Pillars | Encoding, EOL, structure, indexing, semantics (`production_governor`) |
| Share library | Read-only reference dataset — never write |

## Stage 1 gate checklist

- [x] Four mechanic documents exist and are cross-linked
- [x] Index diagrams + handoff table present
- [x] Dual path handoff: `Generator` vs `DefinitionCompiler` vs discovery/vendors documented
- [x] Domain contracts cite code/ADR paths (not invented APIs)
- [x] Baseline survey archived; Stage 2 study gaps listed in survey §7
- [x] Open questions labelled **OPEN-S2** (not silently resolved)
- [x] Pillow CVE documented with remove/optional/replace verdict (no audit suppress)
- [x] English-only; no share writes proposed
- [ ] PR CI green + merge after trunk (#735) — blocked on owner Pillow exception + remaining non-Pillow CI
