# Dependency audit for the three Python candidates

## Stage 2 decision

Keep the same pinned Python graph for the in-process, subprocess and SQLite
experiments. That makes the handoff the independent variable. Do not add a
second schema engine, database server or cloud OCR SDK. The lock is internally
consistent, but **the security gate fails**. Both the OSV audit and the
independent PyPI check report one Pillow advisory. A lock check alone cannot
clear that finding.

### Reproduce the snapshot

The [inventory](../../benchmarks/dependencies.json) records the observed
Windows x64 development environment on 2026-12-29. This 52-distribution
environment is separate from the 56-distribution clean build with additional
extras in the [architecture comparison](architecture-comparison.md).
Use a matching project environment
with the `dev` and `web` extras, including the build backend. Keep the
existing snapshot intact while comparing a new result. Run from the checkout
root. The two advisory checks require HTTPS and return a nonzero status on
findings. Run each independently and capture stdout, stderr and status.

```console
uv lock --check --offline
uv pip check --python python
python -m ruff check --no-cache benchmarks/dependency_inventory.py
python -m ruff format --check --no-cache benchmarks/dependency_inventory.py
python -m mypy --strict --no-incremental benchmarks/dependency_inventory.py
uv audit --frozen --no-cache --system-certs
python benchmarks/dependency_inventory.py --online
```

In the recorded run `--python` was the explicit path to the project's CPython
3.12.10 interpreter. Select that interpreter explicitly if an unqualified
`python` resolves elsewhere. The machine also has a different system Python.
The inventory uses only standard-library modules, a fixed PyPI host, a
reviewed package-name list, up to four workers, a 12-second socket timeout and
a 4 MiB response limit. It does not post repository data or execute downloaded
code. Limit the whole command with the job timeout too.

| Check on the starting lock | Status | Observed result |
|---|---|---|
| `uv lock --check --offline` | PASS | 65 packages including the editable project |
| `uv pip check` against the project environment | PASS | 52 installed distributions including the project |
| Ruff lint, format check and strict mypy on the inventory script | PASS | One file, no issues |
| [uv audit](https://docs.astral.sh/uv/reference/cli/#uv-audit) with uv 0.13.1 | FAIL | Exit 1, 64 audited, one vulnerability, no adverse project statuses |
| [Release-specific PyPI metadata](https://docs.pypi.org/api/json/#get-a-release) via the [inventory script](../../benchmarks/dependency_inventory.py) | FAIL | Exit 1 after verifying 1,213 listed artifact digests and reporting the same advisory |
| Full optional toolchain and Linux installation | NOT TESTED | Only the host environment and universal lock were inspected here |

uv 0.13.1 flags its audit command as experimental and reported a third-party
version specifier with a trailing comma. The independent metadata check
reads the exact resolved versions. Neither check discards advisories. PyPI
can share underlying OSV data with uv, so agreement is a cross-check of
coverage rather than two independent vulnerability databases.

## Inventory and scope

The SHA-256 of [uv.lock](../../uv.lock) was
`979d8c5b32f827f246995e52679d6ee207ddc829113317e0e402e35906f6befd`.
The [project declaration](../../pyproject.toml) sets Python 3.11 or newer,
the MIT project license, the setuptools backend and version ranges. The lock
selects one version per dependency. Its 64 public nodes comprise ten direct
requirements, fourteen additional direct requirements in seven extras and
forty others. The build backend is also present through the build extra.

Use the JSON object's `direct` and `extras` arrays to enter the graph.
Follow each name through `packages[name].dependencies` and activated
`optional` edges. Preserve the marker expressions and extra selections.
For example, pytest-cov requests coverage's TOML extra, and that extra has a
conditional edge to tomli. PyInstaller reaches macholib on macOS and pefile
and pywin32-ctypes on Windows. The graph contains 90 edges including the
project's 24, before evaluating platform markers. The independent build
requirement appears under `build_requires`.

| Scope | Locked direct packages |
|---|---|
| Required | anyio 4.15.1, defusedxml 0.7.1, httpx 0.28.1, lxml 6.1.3, openpyxl 3.1.5, pdfplumber 0.11.10, Pillow 13.0.0, pydantic 2.13.5, PyYAML 6.0.3, xlrd 2.0.2 |
| GUI | customtkinter 6.0.0, darkdetect 0.8.0 |
| Web | fastapi 0.141.1, python-multipart 0.0.32, uvicorn 0.52.4 |
| OCR and RTU, separate extras | pytesseract 0.3.13, pyserial 3.5 |
| Development | bandit 1.9.4, mypy 2.3.1, pytest 9.1.1, pytest-cov 7.1.0, ruff 0.16.7 |
| Build and end-to-end testing, separate extras | pyinstaller 6.22.3, playwright 1.66.1 |
| Build backend | setuptools 84.2.1 in the lock, lower bound 84.2.1 in the build system |

The per-package record gives the version, license metadata, supported Python
specifier, first upload of a listed artifact, distribution sizes, installed
native files, exposure area and active release advisories. The script compares
**digest metadata** for every locked wheel and source archive against non-yanked
release files. It does not download and hash all 1,213 binaries. Require
installer integrity checks when materializing the selected artifacts.

### Footprint, portability and maintenance

Of the 64 locked packages, 51 have a platform-independent wheel listed.
The other 13 each have both a Windows x64 wheel and a Linux x64 wheel listed.
The minimum bytes for each platform family are a distribution-size indicator.
They do not guarantee compatibility with a specific interpreter ABI, C library
or CPU. Verify those tags before allowing a source build. The local
`installed` record is null for 13 packages, including the unselected GUI, OCR,
RTU, browser and executable-packaging extras and conditional dependencies.

The installed public packages accounted for 142,477,731 bytes (135.88 MiB)
of declared non-bytecode RECORD sizes. Exclude the interpreter, editable
project, pip caches, browser downloads, OS libraries, filesystem overhead
and any file with no size in RECORD. Native filenames include command
launchers. These numbers measure package payload, separately from benchmark
RSS and wheel size.

| Exposure area in JSON | Nodes | Installed RECORD bytes | Principal risk and operational control |
|---|---:|---:|---|
| documents | 6 | 10,769,328 | XML entities, ZIP expansion, merged ranges, YAML aliases and hostile spreadsheet formulas. Bound actual expansion and depth, disable external resolution, reject formulas in device facts. A reviewed strict CSV is the smaller alternative. |
| rendering | 9 | 43,466,641 | Native rasterizers, compressed streams, recognition errors and external OCR processes. Limit bytes, pages, pixels, workers and elapsed time. Isolate PDF decoding, preserve coordinates, prohibit implicit OCR approval. |
| network | 11 | 3,864,514 | Redirects, proxy settings, multipart spooling, slow responses and request parsing. Use opt-in outbound requests, pinned destinations, streaming byte limits, deadlines and isolated offline fixtures. |
| validation | 6 | 7,668,771 | Type coercion, unknown keys, non-finite numbers and version drift between models. Require strict validation and explicit schema versions at each boundary. |
| devices | 3 | 0 | Serial I/O can alter equipment and native UI availability varies. Use offline replay and explicit device selection. Preserve CLI access without GUI or serial dependencies. |
| distribution | 8 | 3,465,607 | Executable build hooks and platform-specific bootloaders. Isolate build jobs, pin backend and hooks, audit included files and smoke-test each target OS. |
| verification | 21 | 73,242,870 | Test discovery, third-party plugins and browser execution run code. Use trusted tests, bounded generated inputs, temporary roots, reproducible seeds and no production credentials. |

The measurement uses first artifact upload as an aging signal. Eleven pins
were older than two years at the audit date. Prioritize review of pyserial,
defusedxml, openpyxl, pytesseract and httpx at I/O boundaries. The remaining
six are colorama, darkdetect, et-xmlfile, mdurl, pefile and pywin32-ctypes.
Only Playwright's pin was less than 30 days old. These thresholds guide
maintenance review. Release age alone cannot establish abandonment, safety or
active support. Recheck upstream fixes and release notes before changing a
pin, then compare extraction, ordering, scale precision and golden bytes.

### Security finding and remediation

The [Pillow maintainer advisory](https://github.com/python-pillow/Pillow/security/advisories/GHSA-rr9w-vmjp-9cg9)
lists versions through 13.0.0 as affected by an ImageMath arithmetic crash
and names 13.1.0 as patched. Upstream rates it Low. The
[OSV record](https://osv.dev/vulnerability/GHSA-rr9w-vmjp-9cg9) identifies
CVE-2026-137940 and its database metadata rated it Moderate on the audit date.
The [PyPI package](https://pypi.org/project/pillow/) reported 13.0.0 as
latest, the 13.1.0 release metadata request returned HTTP 404 and the
scanners offered no installable fix.

The search `rg -n 'ImageMath|_imagingmath' -g '*.py' DefFileGenerator scripts web`
found no direct use. Wiring and GUI code use Pillow image and drawing APIs.
pdfplumber and the optional pytesseract dependency also require Pillow.
Removing the top-level declaration alone would leave the vulnerable package.
Exclude untrusted ImageMath operations, isolate rendering and keep the finding
open. When a fixed release is available, raise both the requirement and
constraint, resolve the lock, verify the release artifacts, rerun both audits,
then exercise PDF, OCR, wiring and GUI regressions. A reachability review
cannot turn a failing scanner into a passing security gate.

## Native and optional boundaries

The host reported CPython 3.12.10 on Windows 11 x64, SQLite 3.49.1, Expat
2.7.1, zlib 1.3.1, Tcl/Tk interface 8.6 and Python SSL linked to OpenSSL
3.0.16. The cryptography wheel reported its own OpenSSL 4.0.2. lxml reported
libxml2 2.11.9 and libxslt 1.1.45. PDFium reported 153.0.7999.0. Pillow
reported FreeType 2.14.3, Little CMS 2.19, WebP 1.6.0, AVIF 1.4.2,
libjpeg-turbo 3.2.0, JPEG 2000 2.5.4, libtiff 4.7.2 and zlib-ng 2.3.3.
Recheck those versions on the actual deployment platform.

```console
python -c "import sqlite3, ssl, pyexpat, zlib, tkinter; print(sqlite3.sqlite_version, ssl.OPENSSL_VERSION, pyexpat.EXPAT_VERSION, zlib.ZLIB_RUNTIME_VERSION, tkinter.TkVersion)"
python -c "from cryptography.hazmat.backends.openssl import backend; import lxml.etree as et, pypdfium2.version as pv; print(backend.openssl_version_text(), et.LIBXML_VERSION, et.LIBXSLT_VERSION, pv.PDFIUM_INFO)"
python -c "from PIL import features; print({k: features.version(k) for k in features.get_supported()})"
```

The Python package scan does not certify these native components.
The [Python 3.12 release schedule](https://peps.python.org/pep-0693/)
lists security releases after the local interpreter. Rebuild on a maintained
runtime, check the [OpenSSL 3.0 notices](https://www.openssl-library.org/news/vulnerabilities-3.0/index.html)
and verify native bill-of-materials and patched OS packages before release.
The [SQLite issue list](https://www3.sqlite.org/cves.html) includes
CVE-2025-6965 fixed in 3.50.2. For the SQLite spike use trusted schema and
parameterized inputs, never user-supplied SQL or an uploaded database.
Full native vulnerability coverage remains **NOT TESTED**.

| Optional dependency or tool outside the lock | Evidence and disposition |
|---|---|
| Tesseract executable and language data | Executable absent from PATH. The [OCR adapter](../../DefFileGenerator/extractors/ocr.py) calls pytesseract. Pin engine and data separately with a subprocess timeout, or leave OCR disabled. |
| RapidOCR, ONNX Runtime and NumPy | Opportunistic imports in the same adapter. RapidOCR and NumPy absent. Do not implicitly enable a locally installed backend or download model weights. Require a reviewed lock and model hashes before use. |
| WeasyPrint and native font libraries | [Commissioning bundle](../../DefFileGenerator/core/backends/commissioning_bundle.py) optionally renders PDF. WeasyPrint absent. Use HTML without that renderer, and isolate any later renderer from external assets. |
| ReportLab | [PDF test setup](../../tests/test_extractor.py) conditionally imports it. Absent here. Record affected skips and cover these cases with a locked test dependency or independent synthetic fixtures. |
| Git, POSIX shell, Node.js, browser and automation | Git 2.56.1.windows.2 and Node.js 24.24.0 observed. CI also declares Node 22. Browser binaries, their OS dependencies, runner images and hosted actions need separate pins. Browser execution was not measured in this audit. |
| uv and pip-audit | uv 0.13.1 observed. Standalone pip-audit absent from the project environment. The starting [security workflow](../../.github/workflows/security-and-codeql.yml) installs tools independently of the lock. Use isolated pinned tooling and retain its exit status. |

### License and distribution review

Use upstream metadata as a screening record. Most nodes declare MIT, BSD,
Apache, PSF or related permissive terms. Retain all applicable notices,
including dual-license choices and bundled native code. The wheel metadata
supplied the missing mypy-extensions license expression. Review certifi and
pathspec under their MPL terms before distributing modifications. Verify
the [PyInstaller exception](https://pyinstaller.org/en/stable/license.html)
and the separate hooks-contrib notices. Review PDFium's bundled build licenses
and the individual codec and font licenses before shipping a bundled executable.
No legal clearance or redistributable binary certification is claimed.

## Effect on the architecture decision

All three candidates inherit the same parser and packaging exposure. An
in-process handoff adds no runtime package and keeps typed objects intact,
but a decoder fault can terminate its process. A JSON worker adds standard
library process and framing overhead. Require bounded messages, strict
revalidation, cancellation, a restricted environment and no inherited
credentials. A subprocess alone is not a security sandbox. SQLite adds a
native database and ordering rules. Require explicit ordering, transactions
and exact numeric representations. None of these choices alone removes the
Pillow finding. Keep semantic validation independent of network, UI, OCR and
storage selection.
