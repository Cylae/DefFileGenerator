# Security & Integrity Model

<p align="center">
  <a href="../README.md"><b>README</b></a> •
  <a href="architecture.md"><b>Architecture</b></a> •
  <a href="development.md"><b>Development</b></a> •
  <a href="ci-workflows.md"><b>CI Workflows</b></a>
</p>

---

DefFileGenerator treats all manufacturer documentation files, uploaded spreadsheets/PDFs, user-provided metadata, and external PR artifacts as **untrusted input**. Rigorous security controls and sanitization policies are enforced at every architectural boundary.

---

## 📑 Table of Contents

- [🛡️ Security Controls Matrix](#️-security-controls-matrix)
- [💉 CSV Formula Injection Mitigation (DDE Defense)](#-csv-formula-injection-mitigation-dde-defense)
- [📦 XML Entity & XXE Attack Protection](#-xml-entity--xxe-attack-protection)
- [💾 Atomic Output Writes & Filesystem Resilience](#-atomic-output-writes--filesystem-resilience)
- [🧩 Bitfield Slice Integrity (`BITS`)](#-bitfield-slice-integrity-bits)
- [🌐 Web API Ingestion Boundaries (FastAPI)](#-web-api-ingestion-boundaries-fastapi)
- [🤖 Hardened GitHub Actions Automation](#-hardened-github-actions-automation)
- [Externally blocked supply-chain findings](#externally-blocked-supply-chain-findings)

---

## Externally blocked supply-chain findings

See [the dependency and CodeQL availability notes](externally-blocked.md) for the scope of the security audit and the optional imaging dependencies.

---

## 🛡️ Security Controls Matrix

| Attack Vector / Risk | Defensive Mechanism | Enforcing Component |
|---|---|---|
| **CSV Formula Injection** | Apostrophe `'` prefix on trigger characters + Unicode normalization | `Generator.sanitize_csv_field` |
| **XML External Entity (XXE)** | DTD and external entity parsing disabled via `defusedxml` | `Extractor.extract_from_xml` |
| **Partial Output Corruption** | Staged sibling tempfile + validation + `os.fsync` + atomic `os.replace` | `Generator.write_output_csv`, `staged_text_output` |
| **Memory Exhaustion Denial of Service** | 128 MiB local / 10,000-page PDF / 10 MiB upload / 32 MiB JSON caps and Excel expansion limits | `web/app.py`, `web/middleware.py`, `DefFileGenerator/extractor.py` |
| **HTTP Framing, Sniffing & Cross-Origin Defense** | Security response headers (`X-Frame-Options`, `X-Content-Type-Options`), library containment, and foreign-`Origin` rejection on history mutations | `web/app.py`, `web/middleware.py` |
| **Information Disclosure (CWE-209)** | Sanitized client error messages masking internal exception traces | `web/app.py` |
| **CI expression injection** | Pass event data to scripts through environment variables and quote arguments | `scripts/dev_actions.py security` |

---

## 💉 CSV Formula Injection Mitigation (DDE Defense)

When a CSV file is opened in spreadsheet software (Microsoft Excel, LibreOffice Calc), any cell starting with an active formula trigger can execute dynamic spreadsheet macros or trigger system commands via Dynamic Data Exchange (DDE).

The `Generator.sanitize_csv_field` method inspects every cell string before writing:

| Category | Neutralized Trigger Characters |
|---|---|
| **Standard ASCII Triggers** | `=` `+` `-` `@` `\|` `%` |
| **Leading Whitespace & Hidden Characters** | Tab (`\t`), Carriage Return (`\r`), Line Feed (`\n`), Non-breaking space (`\u00A0`), UTF-8 BOM |
| **Fullwidth Unicode Variants** | `＝` (`\uFF1D`), `＋` (`\uFF0B`), `－` (`\uFF0D`), `＠` (`\uFF20`) |

> [!NOTE]
> **Preservation of Numeric Literals:**  
> Genuine signed numeric literals (e.g. `-10`, `+5.4`) are recognized and preserved as raw numeric values without an unnecessary leading apostrophe.

---

## 📦 XML Entity & XXE Attack Protection

XML files are parsed exclusively using `defusedxml.ElementTree`:
- External DTD declarations and entity expansions are systematically rejected.
- Recursive entity expansion attacks ("Billion Laughs") trigger an immediate defensive exception without consuming CPU or memory resources.

---

## 💾 Atomic Output Writes & Filesystem Resilience

When generating an output file on disk:
1. Data is written to a unique hidden temporary file in the destination directory: `.{name}.{uuid}.tmp`.
2. All buffers are flushed and physically synced to persistent storage using `os.fsync(fd)`.
3. When generation validation is configured, the complete temporary definition is validated before replacing the target.
4. The temporary file atomically replaces the destination path via `os.replace()`.

> [!IMPORTANT]
> The CLI, desktop GUI, and programmatic conversion API enable validation before replacement. Handled extraction, validation, and write failures preserve the previous destination and remove staging files. Abrupt termination can leave a staging file, but never replaces a target with an incomplete write.

`run_generator` and `write_output_csv` return a boolean result. A failed write must not be treated as successful merely because a previous destination exists. Direct library callers can select strict or lenient validation with `GeneratorConfig.strict_validation`; its default `None` preserves the existing lower-level generation behavior. Configured conversions with no usable registers fail. Source and destination identity checks include symbolic links and hard links.

---

## 🧩 Bitfield Slice Integrity (`BITS`)

A `BITS` slice (`address_startbit_length`) must strictly fit within a single 16-bit Modbus word:
- `startbit` $\ge 0$
- `length` $\ge 1$
- `startbit + length` $\le 16$

The interval checks verify that multiple bitfield slices on the same base register address occupy disjoint bit ranges. A 32-bit register at address `100` also occupies address `101` in the same Modbus space. Bisect lookup is logarithmic; insertion into the sorted Python list can be linear.

---

## 🌐 Web API Ingestion Boundaries (FastAPI)

The FastAPI web backend enforces defensive boundaries:
- **Local Binding & Shared Deployment**: Launch `deffilegen web --host 127.0.0.1 --port 8000` for local use. Any shared deployment must sit behind upstream authentication and encrypted transport (TLS).
- **Input Size & Bounds Summary**:

| Input Surface | Enforced Ceiling |
|---|---|
| Local document in general extractor | 128 MiB max size, 10,000 PDF pages max |
| Compressed Excel workbook | 128 MiB total uncompressed, 64 MiB per ZIP member |
| Excel worksheet expansion | 2,000,000 evaluated cells (`max_r * max_c`), with merged-cell pre-checks |
| Studio file upload | 10 MiB per file, streamed in 1 MiB chunks |
| Studio multipart form | 1 file (20 max on `/api/convert/batch`), 40 metadata fields (60 on batch), 64 KiB envelope overhead |
| Studio web conversion | 65,536 registers maximum |
| Studio JSON revalidation | 32 MiB request body ceiling |
| Virtual Modbus Lab (`POST /api/lab/simulate`) | 4 concurrent simulations (`CapacityLimiter`), 15s timeout, `repeat <= 20` |

- **Incomplete Documents**: Malformed BOM-declared Unicode, CSV parser failures, and PDF failures after successful table extraction propagate as extraction errors; a partially parsed document is never published as a complete conversion.
- **Responsive Requests & Containment**: Synchronous conversion and validation run in a worker thread. Generated register counts and previews describe the serialized definition, and strict validation errors prevent a successful conversion response. Library filenames and relative paths are strictly contained within the selected library root, HTTP security headers block framing and content-type sniffing, and cross-origin mutating (`POST`/`PUT`/`DELETE`/`PATCH`) requests to `/api/*` endpoints are rejected with HTTP 403.
- **Intermediate CSV Sanitization & Logs**: Intermediate CSVs written by `deffilegen extract` also escape formula-triggering values while leaving genuine signed numeric literals unchanged; downstream CSV readers see the protective apostrophe for escaped text. Internal stack traces and server file paths are stored only in protected server logs and never returned to clients.

---

## 🤖 Hardened GitHub Actions Automation

Workflows grant read access to repository contents by default. Maintenance and release jobs request write access for their specific actions. Only runs on `main` can open a maintenance or version preparation PR. Tagged releases require independent review of the tagged tree.

Jobs check `uv.lock` with `uv lock --check --offline` before editable installs. Run `python scripts/dev_actions.py security` to check workflow permissions, shell expressions, installed dependencies and repository hygiene. The [CI guide](ci-workflows.md) lists triggers and optional dependencies.

---

<p align="center">
  <a href="../README.md"><b>⬅ Back to README</b></a> •
  <a href="development.md"><b>Development Guidelines ➡</b></a>
</p>
