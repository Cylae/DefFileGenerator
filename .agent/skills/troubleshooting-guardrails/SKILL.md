---
name: troubleshooting-guardrails
description: Living regression guardrails for real pitfalls in DefFileGenerator (Windows sandbox caches, rglob into sources/, SMB \\WDN-FILES stalls, .gitattributes SHA-256 hashes, CWD-polluting tests, CSV injection, and web/static/app.js DOM traps).
---

# Troubleshooting & Regression Guardrails

Consult these battle-tested guardrails before modifying tests, filesystem traversal, CI commands, CSV serializers, or `web/static/app.js`.

- **Trigger**: Encountering Windows sandbox cache errors, slow `rglob()` traversal, offline SMB stalls, `.gitattributes` hash drift, CWD-polluting tests, CSV formula injection, or `web/static/app.js` DOM regressions.
- **Inputs**: Failing command/test output, affected module path, and OS/environment context (Windows PowerShell vs Linux CI).
- **Expected Result**: Hermetic, deterministic tests using `tmp_path`, pruned `iter_definition_csvs()`, byte-exact `sources/`, and safe DOM/CSV handling.
- **Failure Recovery**: Apply the exact guardrail fix for the matched symptom below and re-run `.agent/skills/verification-and-e2e/scripts/verify_all.py --quick` to confirm zero regressions.

---

## 1. Windows AppContainer / Read-Only Sandbox Cache Errors

**Symptom**:
- `pytest` fails or warns on `.pytest_cache` creation.
- `ruff` fails writing `.ruff_cache`.
- `mypy` crashes with `INTERNAL ERROR` (as seen when `test_mypy_typecheck_passes` invokes `mypy` without cache overrides in a read-only sandbox).
- `starlette.testclient.TestClient` hangs indefinitely on Windows when loopback sockets (`127.0.0.1`) are blocked by AppContainer isolation (`FIND-003`).

**Fix**:
- Always pass sandbox-safe cache flags:
  - `pytest -p no:cacheprovider` (or `-o cache_dir="$env:TEMP\pytest_cache"`)
  - `ruff check --no-cache .` and `ruff format --check --no-cache .`
  - `mypy --no-incremental --cache-dir "$env:TEMP\mypy_cache" DefFileGenerator web`
- Or run `.agent/skills/verification-and-e2e/scripts/verify_all.py`, which configures isolated temp dirs automatically.

---

## 2. `rglob()` Traversing `sources/` Causing 40s+ Test Stalls

**Symptom**: Scanning `production/` or repo root with `Path.rglob("*.csv")` stalls for 40+ seconds traversing vendor manuals inside `sources/`.

**Fix**:
- Use `DefFileGenerator.io_utils.iter_definition_csvs()` to prune source directories while traversing the categorized and original catalog layouts:
  ```python
  from DefFileGenerator.io_utils import iter_definition_csvs

  csvs = iter_definition_csvs(root)
  ```

---

## 3. Unconditional `\\WDN-FILES.WEBDYN.COM` SMB Probes Stalling Offline

**Symptom**: Calling `os.path.exists(r"\\WDN-FILES.WEBDYN.COM\Support\Equipementiers")` outside the Webdyn corporate LAN blocks the Windows SMB redirector for 30–45 seconds per probe before returning `False` (`FIND-001`, `FIND-012`).

**Fix**:
- **Never** probe `\\WDN-FILES.WEBDYN.COM` unconditionally in tests or startup paths.
- Guard all network-share tests behind `os.environ.get("ENABLE_NETWORK_SHARE_TESTS") == "1"` **before** checking `os.path.exists(...)`.
- Copy sources to local storage and write catalog output locally. The user's explicit prior approval is required for any change on `\\WDN-FILES.WEBDYN.COM`. The catalog output guard rejects UNC paths, mapped network drives, symbolic links, and reparse points. [Repository policy](../../../AGENTS.md)

---

## 4. `.gitattributes` LF Normalization Breaking `sources/MANIFEST.json` SHA-256

**Symptom**: Git's `* text=auto` or `*.html text eol=lf` rewrites CRLF->LF on `.html` captures inside `sources/`, invalidating the cryptographic SHA-256 digests recorded in `sources/MANIFEST.json`.

**Fix**:
- Keep `sources/** -text` and `definitions_history/blobs/** -text` in `.gitattributes` so raw source documents and CAS blobs remain byte-identical across Windows and Linux checkouts.
- Keep `production/*.csv text eol=crlf` and `production/**/*.csv text eol=crlf` so gateway CSVs preserve CRLF.

---

## 5. CWD-Polluting Tests & `generate_all(REPO_ROOT)` Mutating Live `production/`

**Symptom**: Running tests dirties `git status` by regenerating tracked CSVs in `production/`, `Definitions/`, or `generated_definitions/` (`FIND-005`, `FIND-006`).

**Fix**:
- Never pass `REPO_ROOT` as the output target in automated tests.
- Always pass `tmp_path`, `tempfile.TemporaryDirectory()`, or explicit `-o <tmp_file>` / `output_root=tmp_path` so live `production/` and `generated_definitions/` remain untouched.

---

## 6. CSV Formula Injection & `;` Delimiter Injection

**Symptom**: Untrusted vendor register descriptions starting with `=`, `+`, `-`, `@`, `|`, `%` (or fullwidth `\uff1d`, `\uff0b`, `\uff0d`, `\uff20`, or preceded by zero-width/control whitespace) execute DDE formulas in Excel/LibreOffice, or embedded `;` / `\r\n` splits columns/rows.

**Fix**:
- Always pass every field through `Generator.sanitize_csv_field()` (preserves finite signed numbers like `-40.0` while prefixing formula payloads with `'`, stripping surrogates, and collapsing newlines).
- Always serialize CSVs using `csv.writer(..., delimiter=";", lineterminator="\r\n")` and `.ini` fields using `_sanitize_ini_field()`.

---

## 7. `web/static/app.js` UI / DOM Pitfalls

1. **Falsy `0` with `||` vs `??`**:
   - Modbus address `0` and `Factor: 0` are valid values! Using `r.Address || ''` or `r.Factor || '1'` erases `0`. Always use nullish coalescing (`r.Address ?? ''`, `r.Factor ?? '1'`).
2. **Filtered / Sliced Table Save Truncating Hidden Registers**:
   - In the inspect/edit modal, `renderInspectRows()` slices display rows (`maxDisplay = 1000`) and `inspectFilterInput` filters visible rows. Rebuilding `currentInspectData.registers` solely from `inspectTableBody.querySelectorAll('tr[data-idx]')` drops hidden/unrendered registers on save! Always update the underlying model record by stable row identity/index rather than replacing the full array from visible DOM rows.
3. **Implicit Globals**:
   - Always declare variables with `const` or `let` (e.g., avoid un-declared assignments like `metaText = ...` which leak globals or throw in strict mode).
4. **XSS & API Contract Drift**:
   - Always sanitize interpolated values with `escapeHtml()`, maintain dual-resilience keys between `web/app.py` and `web/static/app.js`, and verify every frontend edit with:
     ```powershell
     node tests/interface_frontend_contracts.js web/static/app.js
     ```

---

## 8. Case-Insensitive Fallback in `find_definition_file()`

**Symptom**: Nested `<Manufacturer>/<Category>/<Range>/` and earlier catalog directories expose case differences in filename lookups across Windows and Linux (`MET_CHINT_DTSU666.csv` vs `MET_Chint_DTSU666.csv`, `INV_Goodwe_MT_Series.csv` vs `INV_GoodWe_MT_series.csv`).

**Fix**:
- Always check an exact filename match first, then fall back to a `casefold()` comparison across `files` inside `DefFileGenerator.io_utils.find_definition_file()` so lookups are deterministic on both case-sensitive Linux filesystems and Windows.
- For a Web Studio request with a pinned `source` and historical `relative_path`, match the exact manufacturer, range, and filename within that source. Return `409` if multiple categorized entries have that identity.

---

## 9. NFKD Normalization Before Regex Filtering in Tag Generation

**Symptom**: Running `re.sub(r"[^a-z0-9_]", ...)` before `unicodedata.normalize("NFKD", ...)` drops accented letters instead of folding them (`Température` -> `temprature`).

**Fix**:
- Always decompose Unicode with `unicodedata.normalize("NFKD", text)` and strip combining marks (`not unicodedata.combining(ch)`) **before** applying ASCII regex filtering:
  ```python
  import re
  import unicodedata

  decomposed = unicodedata.normalize("NFKD", text)
  ascii_folded = "".join(ch for ch in decomposed if not unicodedata.combining(ch))
  slug = re.sub(r"[^a-z0-9_]+", "_", ascii_folded.lower()).strip("_")
  ```

---

## 10. Ruff Formatting of Markdown Python Blocks

**Symptom**: `ruff format --check --no-cache .` fails on `.agent/skills/**/*.md` or `README.md` even when no `.py` files changed, because Ruff 0.16+ checks Python fenced code blocks inside Markdown files.

**Fix**:
- Always run `ruff format --check --no-cache .` (or target `.agent/skills/`) after editing any Markdown file containing ```` ```python ```` blocks.

---

## 11. Custom `-o` Output Filenames vs. Production Filename Pillar

**Symptom**: Explicit CLI/API `-o custom_output.csv` invocations fail filename validation when `verify_file_pillars()` enforces `<PREFIX>_<Manufacturer>_<Model>.csv` unconditionally.

**Fix**:
- Use `verify_file_pillars(..., check_filename=...)` so `production/` audits keep strict `<PREFIX>_<Manufacturer>_<Model>.csv` enforcement while explicit `-o` user destinations still certify all 5 content pillars (encoding/BOM, 11-column schema, sequential index, valid bounds/codes, unique tags).

---

## 12. Windows Sandbox Worktree Management

**Symptom**: Inside a restricted Windows sandbox where `.git/` is read-only, `git worktree add` / `git worktree remove` fail with permission errors, and tests writing outside `tmp_path` risk dirtying the workspace.

**Fix**:
- Use the `worktree-manager` MCP tools (`worktree_add`, `worktree_remove`, `worktree_prune`) or unsandboxed `git worktree` commands when `.git/` is read-only to the terminal sandbox.
- Keep all test outputs strictly inside `tmp_path` (`output_root=tmp_path`) so live `production/` stays clean.
