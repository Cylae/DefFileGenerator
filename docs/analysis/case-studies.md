# Case studies and independent expected results

These are Stage 2 observations and test oracles. Status of Stage 3 implementation against them is **NOT TESTED** at this gate. A positive case describes only the selected source slice. No case authorizes live equipment access. A refusal requires a nonzero result, the failing stage and source coordinates, no new approved set and unchanged prior bytes. Apply the [generation contract](../process/definition-generation-workflow.md) and [evidence coordinates](../process/documentation-research-workflow.md) throughout.

## Evidence inspected

Each identifier below resolves through the [source manifest](../../sources/MANIFEST.json). Physical SHA-256 values were independently recalculated and compared with that manifest. Page numbers start at the PDF cover. Tables and rows start at one and count headers. Printed page numbers and signal numbers stay in the locator. Map revisions describe source documents, never the firmware observed on a physical device.

| Source and revision | Bytes | SHA-256 |
|---|---:|---|
| [SRC-ABB-001, 2CMC485003M0201 C, 2022-06-16](../../sources/ABB/2CMC485003M0201_Ctemp_en_B23_B24_User_Manual.pdf) | 1896807 | `02d9207cf9a154e5243d7a94333799881ce75964536483fb9ae553b71476e255` |
| [SRC-HUA-030, SUN2000MA Issue 08, 2024-07-04](../../sources/Huawei/SUN2000MA_V100R001C00_ModbusInterfaceDefinitions_issue08_2024.pdf) | 1382385 | `27493fbbeb0eec03cc195c5ae20df77ad3db907d782e2289c1541e0f48c5da98` |
| [SRC-AXU-002, model 103, content revision](../../sources/Axun/SunSpec_Model_103_Inverter_ThreePhase.json) | 14165 | `5b5dd26a9cb8058e32c1f70f5c3a9681d326cbb37068d1f3b9765b5188fe7455` |
| [SRC-ADV-002, aeModels v1, content revision](../../sources/AdvancedEnergy/sunspec_map.xml) | 22338 | `97fd75b4ec3acc5544fa4799b2f3338cbbca632df0735f308a888982734cf3e2` |
| [SRC-VIC-003, CCGX 2.80, Rev 41](../../sources/Victron/CCGX-Modbus-TCP-register-list-2.80.xlsx) | 48463 | `3ab649efbe1866debaee70214a9d122e8db9b9f2f70104efd8dea283754ad490` |
| [SRC-VIC-004, CCGX 3.81, Rev 54](../../sources/Victron/CCGX-Modbus-TCP-register-list-3.81.xlsx) | 75950 | `5a81fbf8226bd1f35cfa681a438322766633f958d5a55a65a60ee2eff888110d` |
| [SRC-DYN-PROTOCOL-CSV, DH series V2.2, 2026-04-11](../../sources/Dyness/Dyness_DH_Series_Modbus_Protocol_V2.2.csv) | 144387 | `5c477cfbe800333c89a47b4df6ce272960bef8b4afc43467fbea53ec515babac` |

### ABB meter, three 64-bit total energy registers

Select B23/B24 with Modbus RTU as described in revision C. The cover revision appears on physical page 3. On page 76 (printed 80), table 2 row 2 shows FC03 and rows 3–4 show the wire address bytes 50 and 00 in hex. Page 80 (printed 84), section 9.2, rows 2–3 of the rule table establish most significant byte first and missing values. Page 81 (printed 85), table 1 row 3 and its footnote establish literal hexadecimal PDU addresses. No decrement or subtraction of 40000 applies.

The second table on page 81 establishes read-only access. Read columns 1 and 3–7. Interpret the comma decimal resolution as a multiplier of 0.01 kWh and use offset zero. For this test request instantaneous telemetry without tags.

| Physical row | Name | Literal | Parent | Expected PM index and PDU address | Classic request start and quantity |
|---:|---|---|---|---|---|
| 2 | Active import | 5000 | U64 | 1 at 20480, 2 at 20482 | 20480, 4 |
| 3 | Active export | 5004 | U64 | 3 at 20484, 4 at 20486 | 20484, 4 |
| 4 | Active net | 5008 | I64 | 5 at 20488, 6 at 20490 | 20488, 4 |

Require six unsigned raw double words, six Classic variables and three independent FC03 reads. Names end in `_HI` then `_LO`. Half coefficients are 1 and 0, unit and tag empty, action 4. Each Classic request has write FC 0, flags 1 and 2, types 5, signs 2 and positions 1 and 3. All six children retain source references through their parent. With signed net energy wire bytes `FF FF FF FF FF FF FF 85`, high and low are 4294967295 and 4294967173. The parent is -123 counts or -1.23 kWh. ABB marks an unused unsigned value with all ones and an unused signed value with the maximum positive integer. Reject both as measurements before scaling. Never substitute SunSpec's signed sentinel here.

The [historical Classic file](../../production/ABB/B21_B23_B24/WebdynSun/MET_ABB_B21_B23_B24_Generic.ini) reports skips at all three starts. The [historical PM file](../../production/ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv) uses native 64-bit values. The former loses coverage. The latter is a valid legacy representation and changes intentionally in the strict profile. Compare the selected slice only. Preserve the full legacy files for differential testing.

### Huawei inverter, decimal addresses that resemble PLC numbers

Select SUN2000-10KTL-M1 model ID 429, SUN2000MA V100R001C00 per page 8 table 1 row 5. The manual lists this as the earliest version. Page 13 table 2-1 defines U16. Page 14 continues the access legend. Page 120 (printed 115), first table row 9 and rows 10–11 show FC03 and PDU 32306 as `7E 32`. The table addresses are decimal PDU numbers, even where they begin with 3. A Modbus TCP example does not license network access.

Page 15 (printed 10), first table, caption 3-1, columns 1–8 give this read-only slice. Treat the identity field's inapplicable gain as raw identity. The two counts specify gain one. The example uses instantaneous reads and no tags.

| Physical row | Signal | Name | Expected PM row and address | Classic type, sign, position |
|---:|---:|---|---|---|
| 5 | 4 | Model ID | 1, 30070 | 3, 2, 1 |
| 6 | 5 | Number of PV strings | 2, 30071 | 3, 2, 2 |
| 7 | 6 | Number of MPP trackers | 3, 30072 | 3, 2, 3 |

Expected PM fields for the first row are `1;3;30070;U16;;Model ID;;1;0;;4` allowing the profile's equivalent decimal spelling. Expect a single Classic request `1;Req1;3;0;30070;3;1;2;;`. Reject any alternative giving FC04 or PDU 69. The count at 30071 constrains expansion of the merged PV group on page 19. Its formulas locate PV1 at 32016 and 32017. Do not materialize 24 strings solely because the table describes that upper bound.

### SunSpec, three equivalent encodings and one contradictory map

Use the [SunSpec v1.2 specification, sections 5–6 and Appendix A](https://sunspec.org/wp-content/uploads/2009/03/SunSpec-Device-Information-Model-Specificiation-V1-2-1.pdf) for JSON and CSV semantics. The [official SMDX model 103](https://github.com/sunspec/models/blob/master/smdx/smdx_00103.xml) uses payload-relative offsets. These examples test model parsing. A template needs independent device evidence before it can generate a deployable profile.

Assume a synthetic FC03 map at 40000, marker then model 1 with L=66, then 103 with L=50. Model 103 begins at 40070. First payload point A is U16 at 40072 and A_SF is signed sunssf at 40076. Next model starts at 40122. Changing L of model 1 to 65 shifts all three results down by one.

| Input | Evidence and trap | Expected outcome |
|---|---|---|
| Archived JSON SRC-AXU-002 | 45 point entries include ID and L. `/group/points/2` and `/group/points/6` are one-based points 3 and 7. Sum of sizes excluding ID and L is 50. | A uses A_SF. Offsets 2 and 6 are relative to the model start. No second header addition. |
| Official SMDX | `/sunSpecModels/model[@id='103']/block/point[1]` and `point[5]` have offsets 0 and 4. | Add two header words once. Same addresses, types, unit and SF binding as JSON. |
| Model CSV using the specification's column grammar | Model-relative Address Offset values 0, 1, 2 and 6 for ID, L, A and A_SF in a complete model 103 test. Appendix A model 550 is a separate example with different fields. | Same normalized points. Reject a CSV claiming A at offset 0 in a model-relative column. |
| Vendor XML SRC-ADV-002 | `/aeModels/model[2]/block` already contains ID and L with A at offset 2. The following model 120 declares block length and point count 2 while listing 27 points and L=26. Model 64107 at 40208 has L=54 and a point at offset 61. | Model 103's candidate addresses agree. Reject the complete document for review. The declared 64107 length predicts the next ID at 40264 while the end marker appears at 40270. Never silently shorten or relocate it. |

For a proven fixed A_SF of -2 and raw 1234, expect 12.34 A. A valid unresolved-at-compile-time device reference needs the exact PM name in Info4. Classic cannot directly express this reference. Block the paired engineering-value profile until the exponent is proven fixed. Quarantine a missing, duplicated, cyclic, wrong-type or unimplemented reference. Test -10 and 10, reject -11, 11, 0x8000, 1.5 and booleans. A pad reserves its original address. An unknown length cannot be replaced with zero.

### Victron workbooks, revision drift

The worksheet version history lists Rev 41 at `Document versions!A97` and Rev 54 at `Document versions!A183`. Compare the two workbooks read-only with external links disabled. The [GX manual, sections 2, 3 and 5](https://www.victronenergy.com/live/ccgx:modbustcp_faq) documents the system service, FC03/04 equivalence and scale divisor. Pin this additional source before publishing any workbook slice. Use system service unit ID 100. Do not extend that choice to connected subdevices.

For a reproducible revision comparison, take sheet `Field list`, rows 3 onward, columns A–J. Keep rows with A and G populated. Group by the exact pair (A service, G object path). Retain only keys occurring exactly once within each version for direct comparison. Report every nonunique group separately. Compare the physical address, type, scale, access and unit or legend columns C, D, E, H, I as stored.

| Observed count | 2.80 | 3.81 |
|---|---:|---:|
| Rows with key fields | 565 | 981 |
| Rows with an unambiguous key | 543 | 862 |
| Rows requiring separate identity resolution | 22 | 119 |
| Unambiguous keys only on this side | 50 | 369 |

Of 493 common unambiguous keys, 35 differ in the compared columns. A key appearing on one side alone may be ambiguous on the other. The counts do not prove product additions or removals. Check these specific controls.

- `Field list!A25:J28` moved to `A28:J31`. The same system battery points remain at 840 U16 / 10 V DC, 841 I16 / 10 A DC, 842 I16 W, 843 U16 %. With raw 526, -17, -89 and 65 expect 52.6 V, -1.7 A, -89 W and 65%. The expected one-word spans remain contiguous. This is a provenance move only.
- Service `com.victronenergy.acload`, path `/Serial`, row 442 became row 689. Address 3902 became 3903 for the same string type. A stale map reads the wrong first word.
- `com.victronenergy.vebus`, `/Ac/ActiveIn/L1/P`, row 47 became row 87. The unit field changes from an ambiguous choice of VA or watts to W. Preserve the ambiguity in the old revision. A rating in VA cannot be converted to W by changing the label.
- For a synthetic firmware v1/v2 regression, move a signed 16-bit point from 120 to 121 and change divisor 10 to 100. Raw -250 gives -25 in v1 and -2.5 in v2. Require changed address, coefficient and source digest, a new review, and two isolated profiles. Unknown firmware quarantines both alternatives.

### Untrusted extraction and conflict cases

These are synthetic stress cases unless an archive ID is given. Source text stays in provenance. Normalize all descriptions and diagnostics to English.

| Case | Input or mutation | Required decision and check |
|---|---|---|
| Split PDF table | Page 4 establishes FC04 and zero-based addressing. Page 5 continues the same table with rotated U16 at 200. Its linked footnote changes scale from 0.1 to 0.01 for firmware v2. | With verified page linkage, firmware v2 and reviewed rotation, emit FC04 PDU 200, A=0.01. Raw 1250 means 12.50. Keep both page references and the footnote. Missing caption linkage, uncertain OCR or mixed firmware blocks the table. |
| Merged cells | XLSX column headers in a second language, FC03 heading merged over rows 5–7, next section FC04 at row 8. | Require a reviewed translation map and record anchor plus cell coordinates. Inherit FC03 only through row 7. A blank heading outside the range is unknown. A formula, external reference or stale cached result cannot supply an address. |
| Units | CSV header claims MW, row claims mW. Another row converts 1200 Wh using a stated kWh target. | Quarantine the first discrepancy. For a raw Wh value with identity scaling, the second has gain 0.001 and yields 1.2 kWh. An offset must undergo the same conversion. |
| Address convention | Same text 40001 with explicit PDU, one-based and five-digit Modicon declarations. | FC03 PDU 40001, 40000 and 0 respectively. Absence of convention blocks the row. Preserve 00001 as FC01 address 0 under Modicon. |
| Mixed codes | FC01 coil and FC02 discrete bit both at 42, FC03 and FC04 U16 both at 42. Add one command to FC04. | Four separate read spaces are legal unless the device aliases them. A read-only FC04 command blocks the pair. Neither FC06 nor FC16 is a read code. |
| Source contradictions | SRC-DYN-PROTOCOL-CSV lines 34, 37, 53–55. One heading calls FC04 a holding read. | Preserve the conflict and cross-group prohibition. FC04 is an input-register read under Modbus. Reject automatic remapping to FC03 or any read spanning groups. Confirm applicable device section before approval. |
| Duplicate and overlap | FC03 U32 at 100 plus U16 at 101, two identical rows at 110 or an overlap created only after one-based conversion. | Reject all three variants with both row identities. U16 at 102 is adjacent to the first point and legal by itself. |
| Gaps and masks | Reserved word 102 between FC03 reads of 101 and 103. Two slices at 104, bits 0–3 and 4–7. | Two separate requests, no variable for 102. Slices have disjoint masks 0x000F and 0x00F0. Only approve on a target preserving both. Reject bit 3 width 2 intersecting either, bit 15 width 2, empty slices and an alias to the full word. |
| Enum values | U16 enum values 0 and 1, then repeated 1 for another symbol, or value 65536. | Initial enum yields one scalar and two symbol mappings. Reject conflicting or out-of-width values. Never synthesize extra physical variables. |
| Scale expression | `(raw - 40) / 10` at 100, followed by `raw / 10 - 40`. | First emits A=0.1 and B=-4, giving 6. Second emits A=0.1 and B=-40, giving -30. Reject division by zero, ambiguous grouping, infinity, NaN and underflow. |

### Independent 64-bit wire oracle

[Seven decimal and hexadecimal vectors](../../benchmarks/cases/wire64.json) cover zero, both sides of 2^32, both sides of 2^63, the all-ones value and the asymmetric [PM manual example, page 63](https://www.webdyn.com/wp-content/uploads/2025/10/WebdynSunPM-User-Manual_EN.pdf#page=63). Decimal strings avoid loss in readers with only binary64 numbers. The hexadecimal fields give complete physical bytes in ascending register order. For each permutation take the first eight hex digits at a and the last eight at a+2. Verify signed and unsigned interpretation independently of the generator. Each case must round-trip with both 32-bit halves preserving all bits. Name order is HI/LO for ABCD and BADC, LO/HI for CDAB and DCBA.

The fixture was checked using independent binary unpacking. Big-endian ABCD and little-endian DCBA decode to the same unsigned integer. The signed big-endian value matches the signed decimal field. Reading CDAB as four big-endian words gives the same tuple as DCBA read as four little-endian words. Reading BADC as four little-endian words gives the ABCD big-endian tuple.

Require valid starts 0 and 65532, failed starts -1 and 65533, collisions at a, a+1, a+2 and a+3, and valid adjacency at a+4 where in range. Reject an unsplit parent, an unmatched half, a changed permutation, a reused physical name, a write on either child or a changed source digest. Verify the four permutations on generic Modbus layouts. Standard SunSpec itself requires big-endian order. Apply its unavailable and accumulator rules only after reassembly. Sentinel patterns remain valid codec test vectors.

### File, resource and publication faults

| Input | Expected boundary |
|---|---|
| Empty document, truncated PDF, missing ZIP directory, HTML in a PDF, invalid UTF-8 bytes C3 28, embedded NUL or mismatched length | Stop before any derived artifact can be approved. A valid earlier row cannot rescue a malformed tail. |
| Duplicate JSON keys, excessive nesting, XML DTD or external entity, archive link or member leaving the root | Reject in extraction. No entity fetch, file expansion to disk or external handler. |
| Declared or streamed size exceeding the [intake limits](../process/documentation-research-workflow.md), more than 4096 ZIP members, 64 MiB + 1 in one member, combined expansion above 128 MiB | Reject on the first exceeded limit. Use a lowered injected budget or synthetic metadata for the limit test and a small valid control. Avoid materializing a decompression bomb. |
| Semicolon, double quote, CR/LF, Unicode line separator, braces or a section opener in a label | No new column, line or table. Block unsafe fields. For losslessly supported quotes require doubled inner quotes and an exact round trip. |
| Formula prefixes, including a zero-width character before an equals sign, a fullwidth plus or a tab before an at sign | Reject for approval even when CSV-quoted. A preview must be neutralized. A validated coefficient of -40 and an approved unit of % remain unchanged. |
| Parent traversal, drive or alternate-stream path, reserved filename, source alias, symlink, junction or hardlink to input | Refuse before staging. Check source, destination and neighboring files are unchanged. |
| Interrupted or read-only write, full disk, failed rename, two competing publishers, cancellation after staging | Keep the prior complete generation readable. Never mix new CSV with old INI or manifest. Distinguish cancellation from failure and committed from unpublished work. |
| Replay in two fresh directories with different locale, clock and source enumeration order | Equal definition and manifest bytes, counts, identities and SHA-256 values. A diagnostic correlation ID may differ. |

Acceptance requires fresh evidence for each tested scenario. Keep unexecuted cases **NOT TESTED**, unavailable capabilities **NOT AVAILABLE** and unresolved failures **FAIL**. Neither source inspection nor a successful baseline schema check constitutes a paired generation pass.
