"""Verify canonical error-code catalog parity with validators and generated docs."""

from __future__ import annotations

import re
from pathlib import Path

from DefFileGenerator.error_codes import (
    ERROR_CODE_CATALOG,
    get_error_code_spec,
    render_error_codes_markdown,
)

REPO_ROOT = Path(__file__).resolve().parents[1]


def test_def_gen_issue_codes_registered_in_catalog() -> None:
    core_files = [
        REPO_ROOT / "DefFileGenerator" / "def_gen.py",
        *sorted((REPO_ROOT / "DefFileGenerator" / "core").glob("*.py")),
    ]
    def_gen_text = "\n".join(path.read_text(encoding="utf-8") for path in core_files)
    emitted_codes = set(re.findall(r'code=["\']([A-Z0-9_]+)["\']', def_gen_text))
    assert emitted_codes
    missing = emitted_codes - set(ERROR_CODE_CATALOG)
    assert not missing, f"Unregistered def_gen ValidationIssue codes: {sorted(missing)}"


def test_error_code_specs_well_formed() -> None:
    for code, spec in ERROR_CODE_CATALOG.items():
        assert spec.code == code
        assert spec.severity in {"ERROR", "WARNING"}
        assert spec.rule_id
        assert spec.summary
        assert spec.remediation
        assert get_error_code_spec(code) is spec
    assert get_error_code_spec("NONEXISTENT_CODE_XYZ") is None


def test_error_codes_markdown_in_sync() -> None:
    docs_path = REPO_ROOT / "docs" / "error-codes.md"
    assert docs_path.is_file()
    expected = render_error_codes_markdown()
    actual = docs_path.read_text(encoding="utf-8")
    assert actual == expected
