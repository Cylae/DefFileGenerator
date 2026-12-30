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

A **candidate** is a claimed point. A **parent** is its canonical physical interpretation. Every candidate has one terminal disposition, approved, excluded with evidence, or quarantined. Every split child has one parent. Coordinates identify the original source, PDU addresses start at zero, output indices start at one. Acquisition and diagnostic events are separate from reproducible manifests. A **golden** file freezes an observed reference. It cannot resolve disputed vendor semantics.

## Starting evidence and unresolved work

The reference commit is `eecac655bd4f2ff13843b39e59e6bf7f6610aa42`. The branch also contained concurrent changes, including changes to compiler, discovery and workflow files. Keep those separate from the reproducible baseline. Recent history includes range consolidation, new vendor profiles, tag attribution and adversarial tests. Read [the IR decision](../adr/0005-canonical-modbus-ir-and-multi-target-compiler.md) alongside the code.

- A physical inventory of the tracked production CSVs found 222,852 rows in 969 files with matching INI filenames. 146 CSVs contained 2,333 native 64-bit rows. None of the companion INIs contained a split record. Treat this as a completeness risk even if structural validation passes. The standalone CHINT JSON fixture and the supplementary Gill and IMT catalogs exercise other ingestion and comparison paths.
- The parser can lose row identity before IR reconstruction. The Classic compatibility backend can retry a failed split in a mode that omits values. A scorecard or successful syntax check cannot prove semantic preservation.
- The starting Git hooks use executable POSIX shell. The original CI mixes locked cold verification and floating jobs. Review hashes in the starting ledger refer to other candidates. Re-establish evidence on the actual candidate, including independent reruns.

## Phase gates

1. **Process**. Review all four contracts together for consistent coordinates, authority, approval states, split reconstruction, output boundaries and failure handling. Keep design choices below explicitly open for the comparative study.
2. **Foundation**. Establish a clean branch and baseline, inventory every dependency, construct representative and hostile cases, measure competing designs under identical conditions and record the selected architecture. Resolve publication versus legacy defaults, evidence extension versus sidecar, offline versus opt-in retrieval, adapter isolation, decimal precision, unsupported layouts, and limits on platform-specific guarantees. Cross-check the study items in each workflow. A failed trial stays in the record.
3. **Implementation**. Require passing unit, property, fault, differential, integration, packaging, security and governance checks on current code. Regenerate twice, verify bytes and semantics against independent expectations, record review and disclose remaining risks. Any unresolved critical or high defect, unverified output or missing required check keeps this gate open.
4. **Final documentation**. Only after the preceding gate, reconcile the complete documentation set and produce the delivery report with implementation, test and evidence links. Verify links, command examples and installed behavior again. A post-validation code change reopens validation.
