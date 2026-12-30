# Researching a device and preserving register evidence

This Stage 1 procedure governs new source approvals. Its output is a set of
candidate rows with independently resolvable evidence. It does not certify the
legacy catalog. The compiler still has to [validate each row and both
targets](definition-generation-workflow.md).

```mermaid
flowchart TD
    A[Pin exact device, firmware and gateway scope] --> B[Search official sources and rank authority]
    B --> C{Conflict within best applicable rank?}
    C -->|yes| Q[Quarantine profile and record both locators]
    C -->|no| D[Bounded, inert byte acquisition]
    D --> E[SHA-256 over original bytes and archive once]
    E --> F[Strict decode and one-based physical coordinates]
    F --> G[Provenance handoff schema v1]
    G --> H[Compiler review and paired generation]
    H -->|unresolved| Q
```

| Handoff | From | To | Required evidence |
|---|---|---|---|
| Scope and authority | Device owner | Researcher | Exact identifiers, firmware, regional variant, ranked source decision log |
| Immutable bytes | Acquisition boundary | Extraction worker | SHA-256, `size_bytes`, origin, role, permissions, cancellable deadline |
| Candidate provenance | Extraction worker | Reviewer | One-based coordinates, raw literals, confidence map, raw quote in restricted store |
| Reviewed approval | Reviewer | [Generation workflow](definition-generation-workflow.md) | Digest-keyed evidence array, explicit dispositions, stable review reference |
| Revision change | Source publisher | Researcher | Scope- and position-based diff, cache invalidation, regression rerun |

**Implementation status:** the provenance handoff schema v1 below is an acceptance
contract. At the `eecac655` baseline, document-level roles and digests exist in
`sources/MANIFEST.json`, while `core/ir.py` `SourceFact` still permits missing
digest or physical location and most extractors emit page-level or semantic-only
coordinates. Track closure in Stage 2/3.

## Establish the baseline

From a full checkout, use the project environment and run these read-only checks.

```console
python -m DefFileGenerator.main catalog check-sources --sources sources --path production
python -m pytest -p no:cacheprovider -q --tb=short tests/test_source_provenance_docs.py tests/test_discovery_audit_regressions.py tests/test_discovery_pipeline_integration.py tests/test_discovery_fetcher_and_identity.py
```

In the starting working tree at `eecac655`, the first check verified 624 of 624
documents with no missing, changed, unindexed or dangling definition entries.
The second ran 33 tests successfully. An independent pass over
[`sources/MANIFEST.json`](../../sources/MANIFEST.json) found 624 distinct
SHA-256 values across 129 manufacturers. All byte counts and digests matched.
The manifest also lists 37 unlinked legacy vendors. Its document entries have
no dedicated revision, language or URL fields. An indexing date cannot establish
a publication date. A catalog link alone cannot establish an address.

[Gill's index](../../catalog/Gill/definitions.index.json) illustrates a more
specific link. The GMX200 entry specifies firmware 2.26.04, manual
1957-PS-021 Issue 14, page 125 and hashes of both target files. The index
also limits serial numbers. It still needs per-row locations for a fresh
approval. The [supplementary catalog](../../catalog/README.md) holds the
non-GPS GMX240 for review over competing address pairs on page 126.
Do not silently substitute the GPS variant or select the first pair.

## Identify the equipment and find the sources

1. Record the publisher, exact device and suffix, option set, hardware and
   firmware, region, installed protocol module, transport, unit or service
   context and target gateway firmware. Distinguish an inverter from a logger
   proxying for it. Split profiles whenever the applicable maps differ.
2. Check the local manifest, the manufacturer's `README_DOC.md` and the
   [supplementary indexes](../../catalog/README.md) for a candidate. Treat model
   aliases, catalog classification, search ranks and text matches as leads.
   Record missing identity information and stop approval if multiple models fit.
3. Check the manufacturer's product, support and download pages for the exact
   code plus “Modbus register map”, “communication protocol”, “SunSpec PICS”,
   “firmware release notes”, “errata” and “application note”. Search the product
   family and previous revisions too. Follow official links to delegated
   publishers and preserve that chain. Verify the cover, revision history,
   scope, table headings, footnotes and exclusions against the device.
4. Consult the [Modbus application, serial and TCP guides](https://www.modbus.org/modbus-specifications)
   for protocol semantics. Pin a commit and file path from the
   [SunSpec model definitions](https://github.com/sunspec/models) and check the
   device's PICS or explicit implemented model list against that revision.
   A model definition alone cannot establish that the device implements it.
5. Match the gateway version to the [WebdynSun](https://www.webdyn.com/product/webdynsun/)
   or [WebdynSunPM](https://www.webdyn.com/product/webdynsunpm/) manual and
   release notes. For example, the [SunPM device definition section](https://www.webdyn.com/wp-content/uploads/2025/10/WebdynSunPM-User-Manual_EN.pdf#page=60)
   distinguishes protocol and forced-write behavior. Keep the gateway's own
   TCP slave mapping separate from the external device map. Save the exact
   document revision behind each changing landing page.
6. Log the query, public origin, retrieved revision, decision and reason for
   every candidate, including failures. Do not invent URLs, bypass access
   restrictions or probe a shared drive. Work offline by default. A missing,
   blocked, corrupt or empty explicitly supplied source cannot trigger an
   automatic network retry.

### Decide which evidence governs

Apply the following hierarchy to each claim, within its scope.

| Rank | Source | Permitted use |
|---|---|---|
| 1 | Official manufacturer register map, data sheet, manual or applicable erratum | Device addresses, supported features, firmware, access and transformations |
| 2 | Official SunSpec, Modbus or Webdyn specification | Model, transport, function or gateway format rules within its stated scope |
| 3 | Verified gateway golden file tied to a known configuration | Regression oracle and compatibility evidence |
| 4 | Third-party mirror, community post | Locate the original or corroborate a known digest |
| 5 | Heuristic, guessed header, recognition model or unverified source | Queue a question for review |

An official erratum supersedes a named earlier rule only for the identified
revisions. Keep both references. A device vendor cannot redefine the gateway
grammar. For conflicting scopes, incompatible rules, or disagreements within
the best applicable rank, quarantine the complete affected profile. Record both
locators, the competing interpretations and the clarification required. Resolve
from an applicable correction or a documented authoritative decision. A
newer upload date, majority vote or high extraction confidence cannot resolve it.
No rank below 2 can establish new device semantics by itself.

## Acquire a bounded, inert byte sequence

Use the following intake policy for approval, including manual uploads.
Limits are ceilings. Apply any smaller adapter limit first. Reject an incomplete
read or truncated parse as a whole. The security rationale follows the OWASP
[file intake](https://cheatsheetseries.owasp.org/cheatsheets/File_Upload_Cheat_Sheet.html)
and [outbound request](https://cheatsheetseries.owasp.org/cheatsheets/Server_Side_Request_Forgery_Prevention_Cheat_Sheet.html)
guidance. The numerical limits below are project policy.

| Boundary | Check before accepting the next stage |
|---|---|
| Remote | Require explicit online opt-in, an approved HTTPS origin, certificate and hostname verification. Reject credentials, unsafe ports and internal or mixed public/private DNS results. Validate every address at every hop, pin the connection to a validated IP and retain the original TLS name. Disable ambient proxies, automatic redirects and decompression. Drop cross-origin credentials. Allow at most five validated redirects, ten seconds per connection and thirty seconds total including DNS. Accept only a complete HTTP 200 response. |
| Local | Use a read-only regular file inside a declared input root. Reject traversal, network paths, device names, alternate streams, symlinks, reparse points and aliases to outputs. Verify opened file identity and length before and after reading. Keep shared equipment storage read-only. Never use a supplied filename as an output path. |
| Bytes | Stream at most 25 MiB, count bytes independently of headers and reject zero bytes. Use 10 MiB for discovery CSV, HTML and XML. Verify declared length when present. Compare extension, MIME, magic and parsed structure. A login page named as a PDF, non-workbook ZIP or ambiguous format fails. A missing or generic MIME requires independent positive identification. |
| Archives and XML | Inspect without extracting to disk. Reject absolute or escaping member names, aliases, links, encryption, DTDs, external entities and external resources. Bound both declared and actual expansion to 4,096 members, 64 MiB per member and 128 MiB total. Count merged cells before expansion and cap effective cells at 2,000,000 per document. |
| Other formats | Limit PDFs to 10,000 pages. For discovery workbooks reject input exceeding 50,000 rows or 100 columns per sheet. For HTML bound each cell to 64 columns and 256 rows and apply the same aggregate cell limit. Never execute scripts, macros, formulas, embedded binaries, PDF actions or instructions contained in source text. Unsupported adapters must report the missing capability. |

Apply a cancellable supervisor deadline to parsing and OCR as well as fetching.
Terminate the worker, close handles and discard partial buffers on any limit,
timeout or cancellation. Keep untrusted parsing away from network credentials
and output directories. Never send proprietary bytes to external OCR or AI
services without authorization. Require human verification of every
probabilistic extraction against the original. Confidence only prioritizes review.

## Archive and classify

Compute SHA-256 over the original bytes before decoding, normalization or
newline conversion. Compare any independently published digest, then rehash
the staged file. Reject mismatches and preserve the last accepted snapshot.
A matching hash pins bytes. It cannot authenticate an unknown publisher.

- Check access terms and redistribution rights before retaining, quoting or
  publishing material. Archive permitted originals once under
  `sources/<Manufacturer>/` with a safe unique filename. Preserve
  [raw-byte Git attributes](../../.gitattributes). For restricted documents
  keep only permitted metadata, an authorized retrieval pointer and digest.
  If a reviewer cannot inspect the matching original, leave the profile pending.
- Reuse identical content by digest, retaining distinct origin and applicability
  records. A changed digest at the same URL is a new revision candidate. Keep
  the old mapping available. Do not merge translations or near-duplicates by
  title, filename, normalized text or timestamps.
- Distinguish `primary_spec`, `sunspec_pics`, `datasheet_reference` and
  `telemetry` in the archive. Classify errata and application notes by what
  they actually establish. Telemetry can corroborate plausible values but
  cannot authorize a command or establish a missing scale.
- Check language metadata against the title, headers and notes on each relevant
  page or sheet. Mark conflicting detection as uncertain until reviewed.
  Decode strictly using the documented charset and preserve the original bytes.
  Reject malformed UTF-8 declared as UTF-8, NUL in decoded text and lossy
  replacement. Translate descriptions and annotations to English. Preserve
  exact vendor, model, register and gateway identifiers. Store any necessary
  original-language excerpt only in a bounded raw provenance quote.
- Stage approved archive changes separately. After a change under `sources/`,
  run `python scripts/dev_actions.py refresh-catalog` in that staging checkout.
  This command rewrites indexes and verifies production. Inspect the complete
  diff, repeat the read-only checks above and reject unintended definition or
  historical changes. Never use a refresh to conceal a failed digest check.

## Provenance contract for new approvals

The following is a Stage 1 handoff schema, version 1. It supplements the
existing archive. All keys are required, including nullable keys. Reject
unknown keys, duplicate JSON object keys, non-finite numbers, boolean integers
and empty required strings. Keep acquisition events and raw quotes in the
restricted evidence store. Only stable source metadata, row references and
review identifiers enter the deterministic audit manifest. Strip URL queries,
secrets, personal paths and raw document text before publication.

| Record | Typed fields and constraints |
|---|---|
| Acquisition event | `sha256` (64 lowercase hexadecimal characters once bytes exist, otherwise null), `retrieved_at` (UTC timestamp), `query` (sanitized search terms or null for direct ingestion), `origin`, `outcome`, `reason` (English strings), `redirects` (ordered public URL strings). Strip secrets and query tokens. |
| Source, keyed by SHA-256 | `size_bytes` (positive integer), `origin` (stable public URL or controlled archive identifier), `relative_path` (repository-relative string or null for metadata-only access), `publisher`, `title`, `revision`, `role`, `media_type`, `language`, `rights` (strings), `published` (ISO date or null if absent), `authority` (integer 1 through 5), `applicability` (nonempty array of scope records). Use the digest as an explicit content revision if the vendor issues no revision. Never label that as a vendor version. |
| Scope | `manufacturer`, `model`, `hardware`, `firmware`, `options`, `transport` (strings preserving exact applicable identifiers or documented ranges). Use an explicit all-variants scope only when supported by the source. Unresolved scope blocks approval. |
| Candidate provenance | `evidence` (nonempty array of references below), `extractor`, `extractor_version`, `method` (strings), `confidence` (map of extracted field names to finite numbers from 0 to 1, null for unknown scores before review), `needs_review` (boolean), `raw_quote` (string up to 512 characters or null), `review_ref` (stable decision identifier or null before review). Keep raw values alongside normalized fields in the candidate. |
| Evidence reference | `sha256` (source key), `revision` (exact match to source), `page` (positive integer or null), `sheet` (exact identifier or null), `table`, `row` (positive integers), `locator` (string identifying cells, lines or structured path), `fields` (nonempty sorted array of distinct candidate field names explained by this reference). |

Use one-based physical coordinates before header removal, filtering or sorting.
For PDFs count physical pages from the cover, then tables on that page and
rows including headers. Include the printed section, table caption and column
in the locator. Cite each page of a split row and any controlling footnote.
For workbooks retain the sheet, physical row and A1 range, including the anchor
of a merged cell. For text retain the starting physical line, record number
and column range, including the end line for a multiline record. For JSON
or XML use an exact JSON Pointer or namespace-aware indexed element path and
the one-based point ordinal in its group. JSON Pointer array offsets stay
zero-based. Use table 1 for a single flat table and the one-based group
ordinal for a structured model. Use null for an inapplicable page or sheet.
A guessed page 1 or a row counted after sorting is invalid. If an adapter
cannot recover the coordinates, emit a diagnostic with the missing values
set to null and quarantine the candidate before constructing approved evidence.

Sort references by digest, revision, page, sheet, table, row, locator and fields
with null first. Require coverage of identity, raw address and convention,
function, access, width, type, signedness, permutation, unit and scaling,
including any controlling notes or model references. Reject missing or
contradictory claims. A single point can cite several independent sources.
Reject duplicate register candidates even when they agree. Both halves of
a split value retain the same parent evidence,
the half's significance and the transformation applied. Trace each output
index back to that parent. Keep excluded ranges and rejected rows in the
disposition report with their evidence and reason.

## Revalidate revisions and transfer the result

For each update compare normalized records by exact scope, logical point ID
and function space. Also compare by physical span to catch repurposed addresses.
Report additions, removals, moves, renamed points, overlap, altered access,
bit allocations, sentinels, units, byte order, scale references and endpoints.
Compare source locations separately so repagination alone never changes a
coefficient. If firmware v2 moves a v1 point and changes its divisor, retain
two profiles and verify both. Invalidate cached extraction and approval on
any input, identity, extractor, policy, model or gateway revision change.
Re-run the profile-specific regression and compare both outputs and manifests.

Pass reviewed candidates and pinned sources to the compiler. Quarantine an
unresolved profile with a [diagnostic](debugging-workflow.md) and retain the
previous release. A “validated offline” result describes a software check.
It cannot establish manual review, hardware behavior or deployment permission.

### Baseline gaps for Stage 2

- [Discovery](../../DefFileGenerator/discovery/source_discovery.py) provides
  curated leads. Its search API method returns no candidates. Study whether
  signed-off local sources and explicit URLs cover the intended workflow.
- The [fetcher](../../DefFileGenerator/discovery/document_fetcher.py) also
  permits HTTP and carries a test-double exception to its offline default.
  Study enforcing explicit opt-in independently of the transport and checking
  content signatures before caching or parsing.
- [Extraction](../../DefFileGenerator/discovery/document_extractor.py) can skip
  large sheets or retain only a prefix. [Normalization](../../DefFileGenerator/discovery/register_normalizer.py)
  records a table and snippet without a physical row. The [core source
  fact](../../DefFileGenerator/core/ir.py) accepts missing digest and location.
  Compare a versioned evidence companion with extending the IR directly,
  measure completeness through splitting and test that truncation blocks approval.

## OPEN-S2 study items

- Automated MANIFEST completeness vs `production/*/VERSIONS.json` source lists (e.g. Polier MTROGMOD empty sources).
- Fetch batch protocol for owner uploads (size budget &lt;100 MB, path list from index).
- OCR pipeline policy when `.[ocr]` extra present (confidence thresholds).
