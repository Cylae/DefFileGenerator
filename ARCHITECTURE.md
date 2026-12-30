# DefFileGenerator Architecture

> See [`docs/architecture.md`](docs/architecture.md) for the complete reference and [`docs/adr/0001-architecture-strategy.md`](docs/adr/0001-architecture-strategy.md) for the overhaul decision record.

## End-to-End 4-Stage Compiler Pipeline

```mermaid
flowchart LR
    S1["Stage 1: Untrusted Ingestion<br/>extractors/ & discovery/"] --> S2["Stage 2: Canonical IR v3<br/>core/ir.py & ir_schema_v3.json"]
    S2 --> S3["Stage 3: Validation Engine<br/>core/validator.py & production_governor.py"]
    S3 --> S4["Stage 4: Deterministic Backends<br/>core/backends/ & webdynsun_ini.py"]
    S4 --> O1["WebdynSunPM .csv (CRLF, UTF-8 no BOM)"]
    S4 --> O2["WebdynSun Classic .ini (SPLIT64)"]
    S4 --> O3["IR JSON / SunSpec JSON / HTML / mbpoll / HA / Telegraf"]
```

## Module Boundaries & Trust Zones

- **Untrusted Boundary (`DefFileGenerator/extractors/`, `DefFileGenerator/discovery/document_fetcher.py`, `web/middleware.py`)**:
  - Bounds input size (`128 MiB` local docs, `10 MiB` Web uploads, `20` files / `60` fields on `/api/convert/batch`), PDF pages (`10,000`), OOXML archive expansion (`128 MiB` / `64 MiB` per member / `ZipSlip` / `defusedxml` DTD block), YAML alias/node expansion (`256` aliases / `100,000` nodes), SunSpec nested group expansion (`50,000` points), and HTML `colspan`/`rowspan` (`64`/`256`).
  - `DocumentFetcher` is offline-by-default and enforces SSRF IP/DNS pinning, redirect downgrade blocks, and streaming SHA-256 verification.
- **Canonical IR v3 (`DefFileGenerator/core/ir.py`, `core/ir_schema_v3.json`)**:
  - Separates `SourceFact` provenance from normalized `IRRegister` protocol semantics (`0..65535` bounds, `read_fc` 1..4, 4-way endianness `ABCD`/`CDAB`/`BADC`/`DCBA`, finite non-zero `factor`).
  - Fails closed by quarantining unrecognized `Type` or `RegisterType` values to `unresolved_rows` rather than fabricating defaults.
  - Serializes deterministically (`sort_keys=True`, `allow_nan=False`).
- **Validation & 64-Bit Splitting (`DefFileGenerator/core/validator.py`, `DefFileGenerator/webdynsun_ini.py`, `DefFileGenerator/production_governor.py`)**:
  - Enforces the 5 Apollo Pillars (UTF-8 without BOM, strict CRLF, 11-column `;` schema, sequential `1..N` indexing, valid FCs/types/actions/unique tags).
  - Splits 64-bit registers (`U64`, `I64`, `F64`) into paired 32-bit Classic `.ini` variables (`_HI`/`_LO`) with `# SPLIT64` metadata preserving signedness, word/byte order, and scaling, while rejecting unrepresentable swaps (`UNREPRESENTABLE_CLASSIC_SWAPS` in `core/models.py`).
- **Atomic Persistence (`DefFileGenerator/io_utils.py`)**:
  - All production `.csv`, `.ini`, and export artifacts are written via same-filesystem temporary staging, `fsync()`, and atomic `os.replace()`.

## Extending Vendors or Backends

- **Add a New Vendor**: Add a declarative profile under `DefFileGenerator/vendors/data/<vendor>.json` or subclass `BaseProductionVendorEngine` in `DefFileGenerator/vendors/_base.py`, then run `python scripts/validate_production.py`.
- **Add a New Target Backend**: Implement `ExportBackend` (`DefFileGenerator/core/backends/base.py`), register it in `BackendRegistry`, and register its module in `pyproject.toml` and `DefFileGenerator.spec`.
