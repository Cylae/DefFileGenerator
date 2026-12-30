# Externally blocked / supply-chain findings

Honest evidence log. Do **not** suppress audits (`--ignore-vuln`, skipped tests, weakened assertions).

## Pillow `CVE-2026-137940`

| Field | Value |
|-------|-------|
| **Prior status** | `EXTERNALLY_BLOCKED` (no fixed PyPI release; latest checked = 13.0.0) |
| **Current status** | **RESOLVED for core/security install** via dependency isolation (2026-12-30) — verified |
| **Root-cause route** | Owner: no gate exception. Remove from audited core set. |
| **Change** | Core deps: `pdfminer.six` + `pypdfium2` (no Pillow). Optional extras: `[pdf]` → `pdfplumber` (pulls Pillow), `[imaging]` → `pillow>=13.0.0`. GUI/OCR extras include Pillow. |
| **Security job install** | `pip install -e ".[dev,web]"` — must not install Pillow |
| **Quality/CI install** | `pip install -e ".[dev,web,pdf,imaging]"` — Pillow allowed for PDF/wiring tests |
| **Clean-room install** | `uv sync --locked … --extra web --extra dev --extra build --extra pdf --extra imaging` (gatekeeper `cold()`); security path stays isolated |
| **First-party ImageMath use** | None (wiring uses `Image`/`ImageDraw`/`ImageFont` only, behind `[imaging]`) |

### Verified evidence (EXECUTED_PASS)

```text
# Isolated env: uv pip install -e ".[dev,web]" then:
# PIL find_spec → None
# pip-audit → "No known vulnerabilities found"
# wiring render without Pillow → RuntimeError asking for [imaging]
```

### Exit / reopen criteria

- If a future core dependency reintroduces Pillow without a fixed release, reopen as `EXTERNALLY_BLOCKED`.
- If PyPI ships a fixed Pillow, prefer pinning that version inside `[imaging]`/`[pdf]` consumers.

## CodeQL on a private repository

| Field | Value |
|-------|-------|
| **Status** | `EXTERNALLY_BLOCKED` once the repository is private on GitHub Free |
| **Evidence** | [GitHub code scanning docs](https://docs.github.com/en/code-security/concepts/code-scanning/code-scanning), read 2026-12-30: "If you want to use code scanning on private repositories, you need a GitHub Code Security license." |
| **Behavior** | `codeql-analysis` in `.github/workflows/security-and-codeql.yml` runs on public repositories. On a private repository it is skipped and the security job emits an `EXTERNALLY_BLOCKED` warning. |
| **Still enforced** | Bandit, `pip-audit`, `uv lock --check`, secrets scan, workflow security guard |
| **Exit** | Set the repository variable `CODEQL_ENABLED=true` when Code Security is licensed. |

## Related

- `pyproject.toml` optional-dependencies `[pdf]`, `[imaging]`
- `DefFileGenerator/wiring_illustrations.py` → `_require_imaging()`
- Continuity board: `docs/PROGRESS.md` (PR #738 when present)
