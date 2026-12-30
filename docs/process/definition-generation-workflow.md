# Compiling and checking a definition pair

This Stage 1 specification defines the **strict paired profile** for WebdynSunPM and WebdynSun. It is an acceptance contract, not a claim that the current compatibility pipeline already satisfies every clause. The legacy API, historical definitions and individual gateway firmware profiles can differ. Keep compatibility exports and approved pairs distinguishable in every report.

**Implementation status at `eecac655`:** [ADR-0005](../adr/0005-canonical-modbus-ir-and-multi-target-compiler.md) and `DefFileGenerator/core/ir.py` implement Canonical Modbus IR v3 with eight lowering backends. The compatibility writer (`core/csv_writer.py`, `def_gen.py`, `webdynsun_ini.py`) still neutralizes spreadsheet formulas with a leading apostrophe, permits native 64-bit PM rows, and can retry Classic split conversion with `split_64bit=False`. Those paths are outside the strict paired profile until Stage 2/3 closes the differences.

```text
Raw bytes + document record
    -> bounded, untrusted parser -> candidate rows + evidence
    -> typed logical registers -> conflict and capability checks
    -> approved plan -> physical rows -> PM CSV and Classic INI
    -> independent byte and semantic checks -> manifest -> publication
Any unknown, conflict or incomplete target -> quarantine -> source review -> new run
```

```mermaid
flowchart TD
    A[Candidate rows with one-based evidence] --> B[Typed logical registers]
    B --> C{Identity, span, scaling and capability checks}
    C -->|conflict or incomplete| Q[Quarantine complete requested set]
    Q --> R[Source review and new run]
    R --> A
    C -->|approved plan| D[Deterministic PM CSV and Classic INI]
    D --> E[Independent reparse, split and boundary vectors]
    E --> F{Double-run bytes, hashes and manifest equal?}
    F -->|no| Q
    F -->|yes| G[Atomic publication of complete set]
```

| Handoff | From | To | Required evidence |
|---|---|---|---|
| Reviewed candidates | [Research workflow](documentation-research-workflow.md) | Normalization | Digest-keyed evidence array, pinned scope, terminal dispositions |
| Typed logical plan | Normalization | Lowering | Immutable register facts, spans, scaling, access, split parents |
| Paired target bytes | Lowering | Verification | Deterministic PM CSV and Classic INI from the same plan, `# SPLIT64` metadata |
| Verified set | Verification | Publication | Independent reparse, `N + K` count and identity check, double-run manifest |
| Failure | Any stage | [Debugging workflow](debugging-workflow.md) | Correlated diagnostic, preserved prior approved generation, zero partial release |

## Implementation paths

| Entry point | Handoff and limits |
|---|---|
| `def_gen.Generator` | Legacy generation can reach CSV and Classic rendering without constructing IR v3. |
| `DefinitionCompiler.compile_file` and `compile_rows` | The compiler converts extracted rows and reconstructs IR from CSV. Validate the original evidence before this boundary. |
| Discovery | `ir_from_canonical_model` adapts a canonical model. Check which exporter runs before assuming the adapter was used. |
| Vendor engines | A curated map can bypass generic extraction. Require the same catalog and protocol checks on its outputs. |

The public `core.ir` facade exposes the model, schema, ingestion and conversion APIs. For debugging, start in `ir_ingest.py` for row quarantine, `ir_models.py` for typed fields and `ir_adapters.py` for discovery conversions. Use [the domain guide](../../.agent/skills/deffilegen-domain-standards/SKILL.md) and [the survey](baseline-survey.md) to trace compatibility behavior.

## Handoffs and decisions

1. **Acquire.** Follow the [research workflow](documentation-research-workflow.md). Bind the exact source SHA-256, revision and firmware scope to each document. Open only bounded, verified bytes. A filename, manufacturer match or marketing mention cannot establish the map.
2. **Extract.** Preserve original literals and physical coordinates before any conversion. Give every candidate a stable identity within its document, table and device variant. Its ordered, nonempty `evidence` array contains records with `sha256, revision, page, sheet, table, row, locator, fields` as defined in the research workflow. Coordinates are one-based where numeric. Include header, footnote, continuation and erratum references when they supply facts. Never copy a scale or FC across a page break without a verified table relationship.
3. **Review uncertainty.** Treat AI, OCR and vision results as proposals. Validate schema and finite per-field confidence in [0,1], retain method and version, and flag missing confidence as unknown. Compare glyphs, merged headers, repeated groups, type lengths and sample arithmetic to the original. Require recorded human approval of every probabilistic contribution, even at confidence 1. No score overrides a conflict. Quarantine incomplete, conflicting or unapproved data with [diagnostics](debugging-workflow.md). Keep source quotations separate from English descriptions.
4. **Normalize.** Construct a typed logical record before deriving either gateway. Preserve source literal, normalization rule and resulting value. Reject duplicate keys, implicit truth values, unrecognized types, lossy coercions and mismatches between fields. Never infer a holding register, unsigned integer or unit gain to rescue an unreadable row.
5. **Account.** Classify each candidate exactly once as approved, explicitly excluded with evidence (reserved, pad, unavailable or outside the selected variant), or quarantined. Preserve row identities through expansion. Reject empty maps and any unresolved quarantine in the selected scope. Unsupported output semantics block that pair. No retry with weaker options.
6. **Lower and verify.** Freeze the validated logical plan. Both outputs derive from that plan. Never reconstruct missing source facts from the other gateway's file. Distinguish logical points, physical variables, address units and requests in counts.

### Logical record contract

| Field group | Required representation and checks |
|---|---|
| Identity | Manufacturer, exact model, firmware scope, profile, device or unit identity, source point ID and parent group or model instance. Preserve original identifiers. |
| Protocol | RTU or TCP, explicit address convention, raw address, read FC, normalized PDU address, length in address units, optional byte or bit selection, access and allowed write FC. |
| Value | Original type including accumulator semantics, canonical type, signedness, word and byte order, enum values or bit assignments, sentinel rules and representable range. |
| Transformation | Finite decimal gain, divisor, offset, fixed exponent or resolved scale point, original unit, normalized unit and any unit conversion. |
| Presentation | Unique safe name, optional canonical tag, action, stable sort key and target-specific layout. |
| Traceability | Evidence, review outcome, any explicit exclusions or corrections. Physical children retain parent identity and all parent evidence. |

## Address arithmetic and permissions

Use the [Modbus application protocol V1.1b3, sections 4.2–4.4 and 6](https://www.modbus.org/file/secure/modbusprotocolspecification.pdf). RTU and TCP share the PDU. Framing, unit routing, serial settings and checksums are outside the definition rows. Never add a transport-specific register offset.

| Source convention | Conversion to PDU | Boundary examples |
|---|---|---|
| Zero-based PDU | Keep `n` in 0..65535 | 0 → 0, 40001 → 40001 |
| One-based data model | Require 1..65536, take `n - 1` | 1 → 0, 40001 → 40000 |
| Five-digit PLC reference | Separate first digit, require suffix 0001..9999, subtract one from suffix | 00001 → FC01/0, 10001 → FC02/0, 30001 → FC04/0, 40001 → FC03/0 |
| Explicit six-digit extension | Same prefixes, suffix 00001..65536 | 400001 → FC03/0, 465536 → FC03/65535 |

PLC notation is a documentation convention. Preserve leading zeros and require the declared width. Reject suffix zero, conflicting FC, ambiguous radix and undeclared conventions. Accept hex only when identified by the source. Parse any compound suffix separately. Apply a documented device displacement once, after convention conversion. Check source and final ranges independently. A generated gateway address is already normalized.

| Read FC | Address space and maximum Modbus read | Possible writes when explicitly authorized |
|---|---|---|
| 01 | Coils, 2000 bits | 05 one coil, 15 up to 1968 coils |
| 02 | Discrete inputs, 2000 bits | None |
| 03 | Holding registers, 125 words | 06 one word, 16 up to 123 words |
| 04 | Input registers, 125 words | None |

Function numbers in this table are decimal. Never serialize a write FC in the read field. A type, action, script tag or writable address space alone grants no permission. Require device evidence for the operation and full width. Disable writes on read-only sources. Reject unsupported read-modify-write semantics, writes through aliases and partial writes. Strict pairs use only operations represented by both targets, excluding multi-coil commands. Definitions do not dispatch commands.

## Spans, layouts and conflict detection

A bit in FC01/02 is one address unit. A word in FC03/04 is 16 bits. Compute `end = start + length` in a wide integer. Require positive length, `0 <= start < end <= 65536` and the tighter of device, protocol and target limits. Enumerate at most the legal span. Never wrap or clip. Strings and other variable lengths require explicit size and unit.

| Logical value | FC03/04 words | Interpretation |
|---|---:|---|
| I8, U8 | 1 | Selected wire byte 0 or 1. Preserve the selection. |
| I16, U16, enum16, sunssf, 16-bit mask | 1 | Signed two's complement or unsigned as declared. |
| I32, U32, acc32, F32, enum32, 32-bit mask, IPv4 | 2 | Keep IEEE 754 floats distinct from integers. |
| MAC | 3 | Six bytes. |
| acc64, uint64, int64, F64 | 4 | Preserve original type through splitting. |
| IPv6 | 8 | Sixteen bytes. |
| STRING, RAW | ceiling(bytes / 2) | Positive byte count. RAW requires an even count. Convert SunSpec string size in words to bytes once. |

A word slice uses zero-based least-significant bit numbering in the decoded word. Require `0 <= first < 16`, `width >= 1`, `first + width <= 16`. Convert byte and bit masks to the same physical coordinates before checking. Validate enum uniqueness and signed range. Validate bit symbols against mask width. Keep symbol tables in provenance when the target emits the underlying scalar.

Check occupancy by device map, address space and address, with a mask per word. Whole words claim every bit. Reject intersecting masks, duplicate rows even with identical content, partial overlap anywhere in a multiword span and overlap with a reserved interval. Disjoint slices may share a word only if both targets preserve the selection and access policy. Equal numbers in different FC spaces are distinct unless a device declares an alias. Report both source coordinates. Recheck after expansion, including generated name and tag uniqueness. Preserve gaps and forbid packing across undocumented or reserved addresses.

## Scaling and SunSpec

Use bounded exact decimal or rational arithmetic until serialization. For a documented linear transform `y = (x × gain / divisor) × 10^s + offset`, combine only explicitly independent terms. For `(x - 40) / 10`, A is 0.1 and B is -4. Reject unknown parentheses, zero divisor, zero measurement gain, non-finite numbers, overflow, underflow and silent loss of precision. Require an approved precision rule for nonterminating decimals. Keep decimal points locale independent. A zero offset is valid. Normalize unambiguous aliases such as volts → V. Preserve case-sensitive prefixes such as mW and MW. Converting Wh to kWh divides **both** A and B by 1000. Reject unresolved dimensional or tag conflicts.

Apply the [SunSpec Device Information Model Specification v1.2, sections 4–6](https://sunspec.org/wp-content/uploads/2009/03/SunSpec-Device-Information-Model-Specificiation-V1-2-1.pdf) and the [pinned model definitions](https://github.com/sunspec/models) to the supported device instance.

- A model template alone proves no installed addresses. Require a verified model sequence, PICS or equivalent device evidence. Standard instances use FC03, big-endian registers and a `SunS` marker of `0x5375 0x6E53` at PDU 0, 40000 or 50000. A one-based 40001 may mean 40000. Treat other mappings as explicit vendor variants.
- First model ID is at base + 2. At model start `m`, read ID at `m` and length L at `m + 1`. Payload starts at `m + 2`. Next ID is at `m + 2 + L`. Distinguish payload-relative offsets from model-relative offsets including ID and L. Common length 65 at 40002 gives next ID 40069, while a documented pad making L=66 gives 40070. Preserve every pad, excluded point and repeat in layout arithmetic. Resolve repeat counts from evidence. Require the complete map to terminate with ID 65535 and length zero. Never compact a selected slice or infer an unknown model length.
- Keep the repository's Legacy and DER 700 generation profiles separate, including models 103 and 701. Slice controls, storage and phase variants without moving any address. This is a project packaging rule.
- Resolve a constant SF once. A referenced or “dynamic” SF is a device-provided signed 16-bit `sunssf` whose value must remain static for that SunSpec instance. Require an unambiguous in-scope reference, no cycle and an integral exponent in -10..10. Treat `0x8000` as unavailable. For raw 1234 and SF -2 expect 12.34. PM supports the exact SF variable **name** in Info4. Classic has no matching numeric reference field. Without proven fixed SF, quarantine direct paired engineering-value conversion. Never label unscaled raw data as scaled.
- Detect unavailable values before arithmetic. For signed SunSpec integer types this is the sign bit alone, for unsigned integers all bits set. Accumulators have separate rules. Section 6.4.3 assigns zero to “not accumulated” for deprecated acc64 and lists its range through 2^63 - 1. Keep raw codec coverage distinct from point validity. Do not silently reinterpret sentinels as valid engineering measurements or apply SunSpec sentinels to arbitrary vendor fields.

## Byte order and paired 64-bit values

Use [WebdynSunPM manual v5.05, pp. 60–65](https://www.webdyn.com/wp-content/uploads/2025/10/WebdynSunPM-User-Manual_EN.pdf#page=60). A through H name logical bytes from most to least significant. The 32-bit suffix describes a permutation. For 64 bits, word exchange reverses **all four** words. Never interpret a four-letter mnemonic as a vendor-specific 64-bit layout without confirming the permutation.

| Order | PM suffix for native 32 bits | 64-bit wire bytes | Raw U32 at a | Raw U32 at a+2 |
|---|---|---|---|---|
| ABCD | empty | AB CD EF GH | HI = AABBCCDD | LO = EEFF1122 |
| CDAB | `_W` | GH EF CD AB | LO = 1122EEFF | HI = CCDDAABB |
| BADC | `_B` | BA DC FE HG | HI = BBAADDCC | LO = FFEE2211 |
| DCBA | `_WB` | HG FE DC BA | LO = 2211FFEE | HI = DDCCBBAA |

The last columns are hexadecimal examples for logical value `0xAABBCCDDEEFF1122`. For 16-bit integers PM allows only native order or `_B`. No swap suffix applies to 8-bit fields, strings, bit selections or network addresses in this profile. A legacy Info4 order marker is an input convention only. Reject conflicts between field, suffix and profile. Preserve a genuine SF reference separately.

1. Reserve FC03/04 addresses `[a, a+4)` for the whole parent. Last legal start is 65532. Reject 65533, collisions at a+1 through a+3, or unsupported access. The next contiguous point starts at a+4.
2. Emit **two raw unsigned U32 variables on both gateways** for each acc64, uint64 or int64. Use unmodified wire bytes, no per-half swaps, no parent measurement tag, empty unit, A=1 and B=0. Only disabled (0) or instantaneous read (4) applies. Require read-only operation. Never convert a command, alarm or averaging rule silently into telemetry. Classic uses one four-word read with variables at positions 1 and 3. PM rows are adjacent in address order. PM adjacency alone cannot guarantee an atomic device sample. Require coherent acquisition or device latching before consuming a changing counter.
3. Reserve all physical names first. Use unique `_HI` and `_LO` names in the order above. Reject collisions or deterministically disambiguate before publication with a recorded mapping. The manifest binds both children to their parent, addresses, FC, source type, signedness, permutation, original tag, unit, scale, action and evidence. Verify any Classic `# SPLIT64` JSON metadata against the actual request and variables. Metadata is never a substitute for the two variables.
4. To reconstruct, require a coherent pair of integers each in 0..4294967295. Reject booleans. Concatenate the two four-byte big-endian wire values in ascending address order. Invert the permutation exactly once. Interpret the resulting unsigned integer as U. For int64 and U ≥ 2^63 use `U - 2^64`. Apply sentinel checks, then scale and offset **once**. A supported F64 split must reinterpret the recovered bits as IEEE 754 binary64, rejecting nonfinite measurements. Never cast the combined integer through a floating-point intermediate.

Independent boundary vectors after undoing the wire permutation follow. Hex columns are logical unsigned halves.

| Decimal input | High | Low | Signed interpretation |
|---|---|---|---|
| 0 | 00000000 | 00000000 | 0 |
| 4294967295 | 00000000 | FFFFFFFF | 4294967295 |
| 4294967296 | 00000001 | 00000000 | 4294967296 |
| 9223372036854775807 | 7FFFFFFF | FFFFFFFF | 9223372036854775807 |
| 9223372036854775808 | 80000000 | 00000000 | -9223372036854775808 |
| 18446744073709551615 | FFFFFFFF | FFFFFFFF | -1 |

PM also documents native 64-bit types. Preserve native PM compatibility where explicitly selected outside the strict paired profile. A legacy Classic export with skipped rows is insufficient for paired approval.

## Deterministic target bytes

Both files use UTF-8 without BOM and exactly CRLF after every physical line including the last. Reject bare line breaks, forbidden controls, NUL and invalid Unicode. Sort the validated plan by numeric FC, PDU address, physical sub-offset and stable point identity, then expand in wire order and number variables consecutively from one. Use fixed protocol keywords, ASCII decimal integers and exact decimal coefficients, never locale formatting. Use a single deterministic decimal spelling per profile, strip negative zero and preserve significant digits below one millionth. Exclude timestamps, local paths, random IDs and acquisition order from definition bytes.

### WebdynSunPM CSV

The first line contains device metadata with six trailing empty cells. Each subsequent line is one variable. The second line of this illustration describes field order and is **never** a literal column heading in the file.

```text
Modbus;<Category>;<Manufacturer>;<Model>;<ForcedWrite>;;;;;;
Index;Info1;Info2;Info3;Info4;Name;Tag;CoefA;CoefB;Unit;Action
```

- Require exactly 11 fields. Use `Modbus` for RTU and TCP. ForcedWrite blank or 0 selects normal mode, 1 forces FC16 for holding-register writes even at width one. Require matching device evidence and Classic write mapping before pairing.
- Info1 is decimal read FC (1 coil, 2 discrete input, 3 holding register, 4 input register). Info2 follows the [WebdynSunPM User Manual v5.05, pp. 64–65](https://www.webdyn.com/wp-content/uploads/2025/10/WebdynSunPM-User-Manual_EN.pdf#page=64): decimal `Address` for ordinary points; `Address_Size` (size in bytes) for strings, supported RAW and `U8`/`I8` byte selection (`<addr>_0` or `<addr>_1`); `Address_1stbit_bitlength` for BITS, with a one-bit field allowing the abbreviated `Address_bit` form. FC01/02 single-bit rows use `Address_0_1`. Info3 is the canonical target type with any supported suffix (`""`, `_W`, `_B`, `_WB`). Info4 holds the exact dynamic SunSpec scale-factor variable name and is empty for ordinary fixed-scaled registers. The [PM v1.1 manual, pp. 37–40](https://www.webdyn.com/wp-content/uploads/2024/10/WebdynSunPM-User-Manual.EN_-4.pdf#page=37) also documents RAW and constants. Keep firmware-specific extensions out of the paired profile unless independently supported.
- Require unique names and unique nonempty script tags after normalization. Use canonical SunPM tags appropriate for unit and role. A disabled command tag uses 0 and an enabled command parameter uses 1. Do not assign a total energy tag to a power point. Per the [WebdynSunPM User Manual v5.05, p. 62 and pp. 176–177](https://www.webdyn.com/wp-content/uploads/2025/10/WebdynSunPM-User-Manual_EN.pdf#page=62), PM actions are `0` disabled, `1` parameter, `2` min/max/mean, `4` instantaneous, `6` instantaneous plus `getData`, `7` min/max/mean plus instantaneous `getData`, `8` immediate alarm on change, and `9` deferred alarm uploaded at the next connection. Action `10` appears in repository compatibility data but is not defined in v5.05; treat it as unsupported in the strict paired profile until verified against the target firmware. Internal shorthand in ADR-0005, skills and `docs/input-format.md` is not gateway Action semantics. Only common, semantically supported actions can be paired. PM data files can carry raw values even when scripts apply A and B.
- Use semicolon separation, minimal double quoting and doubled embedded double quotes, with no backslash escapes. Quoting does not neutralize spreadsheet formulas. For strict approval reject structural delimiters or line breaks inside source fields and any text the selected firmware cannot parse losslessly. Examine the first effective character after Unicode compatibility normalization and removal of invisible prefixes. Block formulas beginning with `=`, `+`, `-`, `@`, `|` or `%`, including fullwidth forms. A fully validated signed numeric cell and an approved engineering unit such as `%` remain valid. **Status distinction:** compatibility generation uses `core/sanitization.py:sanitize_csv_field` to neutralize dangerous display text with a leading apostrophe while preserving finite numeric literals; that neutralization is permitted for previews and compatibility exports, never for strict paired approval, and a preview must never become an approved artifact.

### WebdynSun Classic INI

Use the [Classic manual v1.0, section 10.3](https://www.webdyn.com/wp-content/uploads/2022/02/WebdynSun-user-manual-1.pdf#page=46). Its p. 91 size label refers to bytes, but the four-counter example on pp. 93–95 and [Webdyn's AC1401-01 example, pp. 14–15](https://www.webdyn.com/wp-content/uploads/2021/05/Technical-datasheet_SensPyranometer-AC1401-01_EN.pdf#page=14) use register counts. In the latter, request 2 takes two registers for a double word and request 3 takes one for a word. Use register counts for FC03/04 and bit counts for FC01/02. Keep the 250-byte register-read response data ceiling.

Use these literal keys and braces exactly once, in this order. The sample reads one unsigned 16-bit value at PDU 0.

```text
Modbus_RequestsTables={
1;Req1;3;0;0;1;1;2;;
}

Modbus_VariablesTables={
1;1;Voltage;3;2;1;;;0.1;0;V;4
}
```

- Each request has ten fields in order — index, name, read FC, write FC, start, count, read enable, write enable, option 1, option 2. Use polling read flag 1. Read-only uses write FC 0 and write flag 2. A supported dedicated writable request uses its exact FC and write flag 1. Leave reserved options empty. Pack contiguous compatible reads up to 32 address units by default and cap requests at 125. Use dedicated requests for strings, split pairs and writes. Keep every variable inside its request.
- Each variable has twelve fields — index, request index, name, type, signedness, position, two empty options, A, B, unit, action. Position is `address - request_start + 1`. Sign code is 1 for signed and 2 for unsigned. The manual's types are 1 bit, 2 byte, 3 word, 4 reversed word, 5 double word, 6 reversed double word, 7 float, 8 reversed float, 9 string, 10 special display. Do not assume a reversed word pair can represent every byte permutation. Require a verified exact mapping or quarantine. In particular, never map both BADC and DCBA to a word swap. Likewise reject any unrepresentable byte selection, bit slice or dynamic scaling.
- Classic accepts actions 0, 1, 2, 4, 8. No general CSV quote mechanism applies. Allow only generator-owned `#` comment lines and reject injection of section markers, delimiters, braces, controls or extra lines. Verify closing braces, table order, index uniqueness, references, positions, widths, coefficients and every request's access flags.

## Verification and release

- Reparse bytes independently, compare every target variable with the planned source interval and role, including permutations, scale references and split metadata. Require `physical_count = approved_count + split_parent_count` for a plan with only one-to-one mappings and pairs. Reconcile all deliberate gaps. Run the boundary vectors for every supported order and signed type. Reject swapped addresses, a missing half, unauthorized writes, an extra variable, metadata drift or unexplained count differences.
- Bind profile and source digests, document records, row evidence and dispositions, parent-to-child mappings, logical and target counts, filenames, byte lengths and SHA-256 digests to a deterministic manifest. Sort object keys and preserve ordered lists. Keep volatile runtime diagnostics outside the manifest. Run twice in independent directories and compare all hashes and bytes.
- Validate a safe private output root and disjoint canonical paths. Reject aliases, traversal, links and reparse points. Stage beside the destination, flush, fsync, verify and atomically rename each file. A sequence of renames cannot itself commit a pair. Use an immutable complete set with a single publication point, or require consumers to validate a manifest committed last and retain the prior valid set. Serialize competing publishers. On failure report actual side effects, preserve prior approved data and clean only owned temporary files.
- Perform historical comparisons in an isolated tree per the [development workflow](development-workflow.md). Missing equipment, untested firmware and simulator-only validation stay explicit. A schema check cannot establish safe field deployment.

## Baseline and Stage 2 checks

At the starting checkout, enumerating tracked `production/**/*.csv` and `production/**/*.ini` with `git ls-files`, reading PM via a semicolon CSV reader, then counting Info3 base types U64, I64 and F64 gave 2,333 of 222,852 rows across 146 of 969 PM files. Of 969 Classic files, 146 had a skip comment identifying one of these types and none had a `# SPLIT64` comment. Compare the [ABB PM map](../../production/ABB/B21_B23_B24/WebdynSunPM/MET_ABB_B21_B23_B24_Generic.csv) and [ABB Classic map](../../production/ABB/B21_B23_B24/WebdynSun/MET_ABB_B21_B23_B24_Generic.ini) at 20480. Freeze these legacy bytes and classify changes separately.

Stage 2 must compare the cost and fidelity of preserving typed evidence through lowering, pin supported subsets for Classic swaps, PM-only actions, variable-length types and SF references, and select atomic publication and deterministic coefficient formatting. It must also reconcile the official v5.05 `Action` table above with the repository's compatibility shorthand and `ALLOWED_ACTIONS` set, and decide whether strict paired approval rejects or neutralizes spreadsheet-formula triggers. Treat unproven combinations as unsupported. Existing split, dynamic-SF rejection and address-boundary cases in [the Classic tests](../../tests/test_webdynsun_ini.py) provide compatibility checks alongside independent specification vectors.

## OPEN-S2 study items

- Unify call sites so IR v3 is mandatory on all greenfield paths (survey §7).
- Published addressing matrix (0/1/Modicon) per major vendor family.
- Define how callers select compatibility output or strict splitting. Strict pairs must preserve every approved counter.
- Quarantine manifest sidecar schema.
- Benchmark harness inputs for Stage 2 architecture spikes.
- Register-level provenance backfill for `legacy_unlinked` production CSVs.
