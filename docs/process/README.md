# DefFileGenerator engineering process

The four workflows describe the approval standard. Existing files are evidence of past behavior. Only a verified release can certify that a specific implementation meets this standard.

```text
device + firmware + gateway version
    |
    v
source selection --> bounded acquisition --> immutable originals + digests
    |                                               |
    |                                      isolated parsing
    |                                               v
    +------------------------------> candidate rows + evidence
                                                    |
                                      typed normalization
                                                    v
                                      conflict and review gate
                                        |                  |
                                    approved          unresolved
                                        |                  v
                           +------------+-----------+  quarantine
                           v                        v      |
                    WebdynSun INI           WebdynSunPM CSV |
                           +------------+-----------+      |
                                        v                  |
                          independent byte and row checks  |
                                        |                  |
                        publish complete set + manifest    |
                                        |                  v
                              success record         failure record
```

Failures at **any** step go to diagnostics. Quarantine never enables partial publication. Repair evidence at its origin, invalidate dependent approvals and rerun. No automatic hardware or remote actions follow generation.

| Read | Receives | Produces |
|---|---|---|
| [Development and release](development-workflow.md) | Pinned code and input inventory, owner and reviewer | Isolated candidate, regression proofs, comparison and release gates |
| [Research and acquisition](documentation-research-workflow.md) | Exact device scope and applicable authority | Digest-keyed source records and candidates with one-based evidence coordinates |
| [Generation and verification](definition-generation-workflow.md) | Reviewed evidence and explicit address and representation contracts | Validated parents, paired artifacts, deterministic audit manifest and dispositions |
| [Debugging and quarantine](debugging-workflow.md) | Stage events and identities from every handoff | Correlated failure report, minimal regression, independently verified repair |
| [Master regeneration & sourcing plan](catalog-regeneration-and-sourcing-plan.md) | Archived sources + open-web official manufacturer manuals | 100% regenerated CSV/INI/ZIP catalog + Axis A/B equipment expansion |

A **candidate** is a claimed point. A **parent** is its canonical physical interpretation. Every candidate has one terminal disposition, approved, excluded with evidence, or quarantined. Every split child has one parent. Coordinates identify the original source, PDU addresses start at zero, output indices start at one. Acquisition and diagnostic events are separate from reproducible manifests. A **golden** file freezes an observed reference. It cannot resolve disputed vendor semantics.

## Integration checkpoints

Use the [mandate](../../MANDATE.md) for phase order and the [progress board](../PROGRESS.md) for the current branch and checks. The [archived survey](baseline-survey.md) describes the earlier repository layout. Its open questions and the OPEN-S2 lists in the workflows define the next study.

- Review all four handoffs together. The [generation paths](definition-generation-workflow.md#implementation-paths) distinguish current conversions from the strict paired target.
- Check command examples, the [optional dependency boundary](../externally-blocked.md), and the [CI gates](../ci-workflows.md) against the candidate.
- Require fresh checks and independent review before merging. An earlier branch's results apply to that branch alone.

## Starting evidence and unresolved work

The reference commit is `eecac655bd4f2ff13843b39e59e6bf7f6610aa42`. The branch also contained concurrent changes, including changes to compiler, discovery and workflow files. Keep those separate from the reproducible baseline. Recent history includes range consolidation, new vendor profiles, tag attribution and adversarial tests. Read [the IR decision](../adr/0005-canonical-modbus-ir-and-multi-target-compiler.md) alongside the code.

### Baseline authority and implementation status

Historical counts in ADRs and skills describe earlier snapshots (648 CSVs at `486e8ac2`, 864 pairs at `edf288f1`) and are not current inventory claims. The reproducible process baseline at `eecac655` is **969 paired production files with 222,852 rows**, and **624 archived source documents across 129 manufacturers** in [`sources/MANIFEST.json`](../../sources/MANIFEST.json). Re-run `python scripts/validate_production.py` and `python -m DefFileGenerator.main catalog check-sources --sources sources --path production` to establish the count of the exact checkout under review.

| Contract in these workflows | Status at the baseline | Governing behavior |
|---|---|---|
| Gate hierarchy, SHA-256 archive, fail-closed quarantine, atomic publication | Implemented and tested | `catalog_service.py`, `io_utils.py`, `core/csv_writer.py`, `webdynsun_ini.py` |
| `--diagnostics PATH` JSON | Partially implemented | `DefFileGenerator/cli/parser.py` emits `success` and `events`; the versioned field schema in [debugging](debugging-workflow.md) is an acceptance target |
| Provenance handoff schema v1 | Proposed | `core/ir.py` `SourceFact` still permits missing digest or physical location; see [research](documentation-research-workflow.md) |
| Strict paired profile | Proposed | Current compatibility exports use `sanitize_csv_field` neutralization, native PM 64-bit types and a split fallback; see [generation](definition-generation-workflow.md) |
| Canonical Modbus IR v3 and multi-target backends | Implemented | `DefFileGenerator/core/ir.py`, `core/backends/`, [ADR-0005](../adr/0005-canonical-modbus-ir-and-multi-target-compiler.md) |

Official gateway specifications rank above repository conventions for gateway grammar. In particular, the [WebdynSunPM User Manual v5.05](https://www.webdyn.com/wp-content/uploads/2025/10/WebdynSunPM-User-Manual_EN.pdf) (SHA-256 `de7f28252956608011d835f705d9142143b5afccbe8272580e24e83a6405a298`, pp. 60–65, 176–177) governs PM `Action` codes and `Info2` syntax. Shorter action labels used in ADR-0005, skills and input-format documentation are internal shorthand and must not override the manual.

- A physical inventory of the tracked production CSVs found 222,852 rows in 969 files with matching INI filenames. 146 CSVs contained 2,333 native 64-bit rows. None of the companion INIs contained a split record. Treat this as a completeness risk even if structural validation passes. The standalone CHINT JSON fixture and the supplementary Gill and IMT catalogs exercise other ingestion and comparison paths.
- The parser can lose row identity before IR reconstruction. The Classic compatibility backend can retry a failed split in a mode that omits values. A scorecard or successful syntax check cannot prove semantic preservation.
- The starting Git hooks use executable POSIX shell. The original CI mixes locked cold verification and floating jobs. Review hashes in the starting ledger refer to other candidates. Re-establish evidence on the actual candidate, including independent reruns.

## Phase gates

1. **Process**. Review all four contracts together for consistent coordinates (one-based physical evidence, zero-based PDU, one-based output index), authority (official manufacturer and specification ranks above golden files and heuristics), terminal approval states (approved, excluded with evidence, quarantined; zero quarantine for a paired release), split reconstruction (`N + K` paired rows and exact parent-to-child mapping), output boundaries (UTF-8 no BOM, CRLF, 11-column PM CSV, 10/12-field Classic INI) and failure handling (typed diagnostics, honest exit codes, atomic preservation of prior approved data). Mark which clauses are implemented and which are acceptance targets. Keep design choices below explicitly open for the comparative study.
2. **Foundation**. Establish a clean branch and baseline, inventory every dependency, construct representative and hostile cases, measure competing designs under identical conditions and record the selected architecture. Resolve publication versus legacy defaults, evidence extension versus sidecar, offline versus opt-in retrieval, adapter isolation, decimal precision, unsupported layouts, and limits on platform-specific guarantees. Cross-check the study items in each workflow. A failed trial stays in the record.
3. **Implementation**. Require passing unit, property, fault, differential, integration, packaging, security and governance checks on current code. Regenerate twice, verify bytes and semantics against independent expectations, record review and disclose remaining risks. Any unresolved critical or high defect, unverified output or missing required check keeps this gate open.
4. **Final documentation**. Only after the preceding gate, reconcile the complete documentation set and produce the delivery report with implementation, test and evidence links. Verify links, command examples and installed behavior again. A post-validation code change reopens validation.
