"""Independent spec-derived oracle for WebdynSunPM CSV & Classic INI files.

CRITICAL ARCHITECTURAL RULE (Phase 3.4):
This module MUST NEVER import `DefFileGenerator.def_gen`,
`DefFileGenerator.production_governor`, or `DefFileGenerator.webdynsun_ini`.
It implements the written specification independently to detect blind spots
or divergence in the canonical engine.
"""

from __future__ import annotations

import csv
import io
import math
import re
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
PRODUCTION_DIR = REPO_ROOT / "production"

_SPEC_PREFIXES = {"INV", "MET", "SEN", "BAT", "COM", "OTH"}
_SPEC_FCS = {"1", "2", "3", "4"}
_SPEC_ACTIONS = {str(i) for i in range(13)}
_SPEC_UNIQUE_TAGS = {
    "P_AC",
    "Q_AC",
    "S_AC",
    "P_DC",
    "FREQ",
    "PF",
    "E_TOT",
    "E_DAY",
    "MODEL",
    "SERIAL",
}
_SPEC_BASE_WORDS: dict[str, int] = {
    "U8": 1,
    "I8": 1,
    "U16": 1,
    "I16": 1,
    "BITS": 1,
    "U32": 2,
    "I32": 2,
    "F32": 2,
    "IP": 2,
    "MAC": 3,
    "U64": 4,
    "I64": 4,
    "F64": 4,
    "IPV6": 8,
}
_SPEC_SWAP_ALLOWED = {"U8", "I8", "U16", "I16", "U32", "I32", "U64", "I64", "F32", "F64"}
_SPEC_STR_RE = re.compile(r"^STR([1-9]\d*)$")


def oracle_validate_sunpm_csv(path: Path) -> list[str]:
    """Independently validate a WebdynSunPM 11-column CSV from the written spec."""
    errors: list[str] = []
    raw = path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        errors.append("UTF-8 BOM present")
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError as exc:
        return [f"Invalid UTF-8: {exc}"]

    if b"\r\r\n" in raw:
        errors.append("Double CR (\\r\\r\\n) detected")
    for line_no, seg in enumerate(raw.split(b"\n")[:-1], 1):
        if not seg.endswith(b"\r"):
            errors.append(f"Line {line_no}: missing CR before LF")
            break

    pfx = path.name.split("_", 1)[0]
    if pfx not in _SPEC_PREFIXES:
        errors.append(f"Invalid filename prefix: {pfx!r}")

    rows = list(csv.reader(io.StringIO(text), delimiter=";"))
    if len(rows) < 2:
        return errors + ["Missing header or register rows"]
    header = rows[0]
    if len(header) != 11 or header[0].strip() != "Modbus":
        errors.append(f"Invalid header: {header!r}")

    seen_tags: set[str] = set()
    for row_idx, row in enumerate(rows[1:], 1):
        if len(row) != 11:
            errors.append(f"Row {row_idx}: expected 11 columns, got {len(row)}")
            continue
        if row[0] != str(row_idx):
            errors.append(f"Row {row_idx}: index {row[0]!r} != {row_idx}")
        if row[1].strip() not in _SPEC_FCS:
            errors.append(f"Row {row_idx}: invalid FC {row[1]!r}")

        dtype = row[3].strip().upper()
        words = _oracle_type_words(dtype)
        if words is None:
            errors.append(f"Row {row_idx}: unsupported type {row[3]!r}")
        elif not _oracle_check_addr(row[2].strip(), dtype, words):
            errors.append(f"Row {row_idx}: invalid address {row[2]!r} for {dtype}")

        for col_idx, label in ((7, "CoefA"), (8, "CoefB")):
            try:
                val = float(row[col_idx].strip())
                if not math.isfinite(val):
                    errors.append(f"Row {row_idx}: non-finite {label}")
            except ValueError:
                errors.append(f"Row {row_idx}: non-numeric {label} {row[col_idx]!r}")

        if row[10].strip() not in _SPEC_ACTIONS:
            errors.append(f"Row {row_idx}: invalid action {row[10]!r}")

        tag = row[6].strip()
        if tag in _SPEC_UNIQUE_TAGS:
            if tag in seen_tags:
                errors.append(f"Row {row_idx}: duplicate unique tag {tag}")
            seen_tags.add(tag)

    return errors


def _oracle_type_words(dtype: str) -> int | None:
    if dtype in {"STRING", "RAW"}:
        return 0
    m = _SPEC_STR_RE.match(dtype)
    if m:
        return (int(m.group(1)) + 1) // 2
    base = dtype
    for sfx in ("_WB", "_W", "_B"):
        if dtype.endswith(sfx):
            candidate = dtype[: -len(sfx)]
            if candidate in _SPEC_SWAP_ALLOWED:
                base = candidate
            break
    return _SPEC_BASE_WORDS.get(base)


def _oracle_check_addr(addr: str, dtype: str, words: int) -> bool:
    if not addr:
        return False
    if dtype == "BITS" and "_" in addr:
        parts = addr.split("_")
        if len(parts) != 3 or not all(p.isdigit() for p in parts):
            return False
        base, bit_s, bit_l = int(parts[0]), int(parts[1]), int(parts[2])
        return 0 <= base <= 65535 and bit_s >= 0 and bit_l > 0 and (bit_s + bit_l) <= 16
    if dtype in {"STRING", "RAW"} or dtype.startswith("STR"):
        parts = addr.split("_")
        if len(parts) == 2 and all(p.isdigit() for p in parts):
            base, blen = int(parts[0]), int(parts[1])
            if blen <= 0 or (dtype == "RAW" and blen % 2 != 0):
                return False
            w = (blen + 1) // 2
            return 0 <= base <= 65535 and (base + w - 1) <= 65535
        if addr.isdigit() and dtype.startswith("STR"):
            base = int(addr)
            return 0 <= base <= 65535 and (base + words - 1) <= 65535
        return False
    if "_" in addr:
        parts = addr.split("_")
        if len(parts) == 2 and parts[0].isdigit() and parts[1] in {"0", "1"}:
            base = int(parts[0])
            return 0 <= base <= 65535
        return False
    if not addr.isdigit():
        return False
    base = int(addr)
    return 0 <= base <= 65535 and (base + max(words, 1) - 1) <= 65535


def oracle_validate_classic_ini(path: Path) -> list[str]:
    """Independently validate a WebdynSun Classic .ini from the written spec."""
    errors: list[str] = []
    raw = path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        errors.append("INI has UTF-8 BOM")
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError as exc:
        return [f"INI invalid UTF-8: {exc}"]

    if b"\r\r\n" in raw:
        errors.append("INI has double CR")
    for line_no, seg in enumerate(raw.split(b"\n")[:-1], 1):
        if not seg.endswith(b"\r"):
            errors.append(f"INI line {line_no}: bare LF")
            break

    if "Modbus_RequestsTables={" not in text or "Modbus_VariablesTables={" not in text:
        errors.append("INI missing required Modbus tables")
    return errors


def test_independent_oracle_agrees_on_entire_production_catalog() -> None:
    csvs = sorted(p for p in PRODUCTION_DIR.rglob("*.csv") if "sources" not in p.parts)
    assert len(csvs) >= 648
    failures: list[str] = []
    for csv_path in csvs:
        errs = oracle_validate_sunpm_csv(csv_path)
        if errs:
            failures.append(f"{csv_path.name}: {errs[:3]}")
        ini_path = csv_path.parent.parent / "WebdynSun" / f"{csv_path.stem}.ini"
        if not ini_path.is_file():
            failures.append(f"Missing INI for {csv_path.name}")
        else:
            ini_errs = oracle_validate_classic_ini(ini_path)
            if ini_errs:
                failures.append(f"{ini_path.name}: {ini_errs[:3]}")
    assert not failures, "\n".join(failures[:20])


def test_independent_oracle_rejects_spec_violations(tmp_path: Path) -> None:
    bad = tmp_path / "MET_Test_Bad.csv"
    bad.write_bytes(b"\xef\xbb\xbfModbus;Meter;Test;Bad;;;;;;;\n1;9;70000;U32;;X;;nan;0;W;4\n")
    errs = oracle_validate_sunpm_csv(bad)
    joined = " | ".join(errs)
    assert "UTF-8 BOM" in joined
    assert "missing CR" in joined
    assert "invalid FC" in joined
    assert "invalid address" in joined
    assert "non-finite CoefA" in joined
