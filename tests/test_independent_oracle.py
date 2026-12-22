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
import json
import math
import re
from pathlib import Path

REPO_ROOT = Path(__file__).resolve().parents[1]
PRODUCTION_DIR = REPO_ROOT / "production"
CATALOG_DIR = REPO_ROOT / "catalog"

_SPEC_PREFIXES = {"INV", "MET", "SEN", "BAT", "COM", "OTH"}
_SPEC_FCS = {"1", "2", "3", "4"}
_SPEC_ACTIONS = {str(i) for i in range(13)}
_SPEC_SUN_ACTIONS = {"0", "1", "2", "4", "8"}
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
_SPEC_SIGNED_NUM_RE = re.compile(r"^[+-]\d+(?:\.\d+)?(?:[eE][+-]?\d+)?$")
_SPEC_FORMULA_PREFIXES = ("=", "+", "-", "@")
_SPEC_SPLIT64_TYPE_RE = re.compile(r"^[UIF]64(?:_(?:W|B|WB))?$")
_MAX_INI_REQUEST_REGS = 125


def _has_unescaped_formula_prefix(cell: str, *, allow_signed_numeric: bool = True) -> bool:
    """Return True if cell starts with an unescaped spreadsheet formula trigger."""
    if not cell or cell.startswith("'"):
        return False
    if cell[0] in ("\t", "\r"):
        return True
    stripped = cell.lstrip()
    if stripped and stripped[0] in _SPEC_FORMULA_PREFIXES:
        if allow_signed_numeric and _SPEC_SIGNED_NUM_RE.match(cell.strip()):
            return False
        return True
    return False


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
    if b"\r" in raw.replace(b"\r\n", b""):
        errors.append("Bare CR (\\r) detected")
    for line_no, seg in enumerate(raw.split(b"\n")[:-1], 1):
        if not seg.endswith(b"\r"):
            errors.append(f"Line {line_no}: missing CR before LF")
            break

    pfx = path.name.split("_", 1)[0]
    if pfx not in _SPEC_PREFIXES:
        errors.append(f"Invalid filename prefix: {pfx!r}")

    try:
        rows = list(csv.reader(io.StringIO(text, newline=""), delimiter=";"))
    except csv.Error as exc:
        return errors + [f"CSV parse error: {exc}"]
    if len(rows) < 2:
        return errors + ["Missing header or register rows"]
    header = rows[0]
    if len(header) != 11 or header[0].strip() != "Modbus":
        errors.append(f"Invalid header: {header!r}")
    if len(header) == 11 and any(c.strip() for c in header[5:]):
        errors.append(f"Non-empty header[5:] reserved columns: {header[5:]!r}")

    seen_tags: set[str] = set()
    for row_idx, row in enumerate(rows[1:], 1):
        if len(row) != 11:
            errors.append(f"Row {row_idx}: expected 11 columns, got {len(row)}")
            continue
        if row[0] != str(row_idx):
            errors.append(f"Row {row_idx}: index {row[0]!r} != {row_idx}")
        if row[1].strip() not in _SPEC_FCS:
            errors.append(f"Row {row_idx}: invalid FC {row[1]!r}")

        dtype = row[3].strip()
        words = _oracle_type_words(dtype)
        if words is None:
            errors.append(f"Row {row_idx}: non-canonical/unsupported type {row[3]!r}")
        elif not _oracle_check_addr(row[2].strip(), dtype, words):
            errors.append(f"Row {row_idx}: invalid address {row[2]!r} for {dtype}")

        for col_idx, label in ((7, "CoefA"), (8, "CoefB")):
            try:
                val = float(row[col_idx].strip())
                if not math.isfinite(val):
                    errors.append(f"Row {row_idx}: non-finite {label}")
            except ValueError:
                errors.append(f"Row {row_idx}: non-numeric {label} {row[col_idx]!r}")

        action = row[10].strip()
        if action not in _SPEC_ACTIONS:
            errors.append(f"Row {row_idx}: invalid action {row[10]!r}")

        if row[5].strip().lower() in {"reserve", "reserved"} and action != "0":
            errors.append(f"Row {row_idx}: active reserve row ({row[5]!r}, Action={action!r})")

        for col_idx, cell in enumerate(row):
            if _has_unescaped_formula_prefix(cell, allow_signed_numeric=True):
                errors.append(f"Row {row_idx} col {col_idx}: unescaped formula prefix in {cell!r}")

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


def _oracle_validate_split64(
    notes: list[str],
    requests: set[tuple[str, ...]],
    variables: set[tuple[str, ...]],
) -> list[str]:
    errors: list[str] = []
    seen_names: set[str] = set()
    seen_halves: set[str] = set()
    for idx, note in enumerate(notes, 1):
        try:
            item = json.loads(note)
        except (ValueError, RecursionError) as exc:
            errors.append(f"SPLIT64 #{idx}: invalid JSON ({exc})")
            continue
        if not isinstance(item, dict) or not all(
            isinstance(item.get(k), str) and item[k]
            for k in ("index", "type", "name", "high", "low", "factor", "offset", "request", "fc")
        ):
            errors.append(f"SPLIT64 #{idx}: missing required string fields")
            continue
        if (
            not _SPEC_SPLIT64_TYPE_RE.fullmatch(item["type"])
            or item["fc"] not in {"3", "4"}
            or type(item.get("address")) is not int
            or not 0 <= item["address"] <= 65532
            or item.get("action") not in ("0", "4")
            or not isinstance(item.get("unit"), str)
            or item["high"] == item["low"]
        ):
            errors.append(f"SPLIT64 #{idx}: invalid type/fc/address/action/halves")
            continue
        for k in ("factor", "offset"):
            try:
                if not math.isfinite(float(item[k])):
                    errors.append(f"SPLIT64 #{idx}: non-finite {k}")
            except ValueError:
                errors.append(f"SPLIT64 #{idx}: non-numeric {k}")
        req = item["request"]
        if (req, item["fc"], "0", str(item["address"]), "4", "1", "2") not in requests:
            errors.append(f"SPLIT64 #{idx}: missing matching 4-word read-only request {req}")
            continue
        high_name, low_name = (
            (item["low"], item["high"]) if "_W" in item["type"] else (item["high"], item["low"])
        )
        if (
            item["name"] in seen_names
            or high_name in seen_halves
            or low_name in seen_halves
            or item["name"] in seen_halves
            or high_name in seen_names
            or low_name in seen_names
        ):
            errors.append(f"SPLIT64 #{idx}: duplicate name or half-register name")
            continue
        for half_name, pos in ((high_name, "1"), (low_name, "3")):
            if (
                req,
                half_name,
                "5",
                "2",
                pos,
                "",
                "",
                "1",
                "0",
                "",
                item["action"],
            ) not in variables:
                errors.append(f"SPLIT64 #{idx}: missing U32 half variable {half_name} at pos {pos}")
        seen_names.add(item["name"])
        seen_halves.add(high_name)
        seen_halves.add(low_name)
    return errors


def oracle_validate_classic_ini(path: Path) -> list[str]:
    """Independently validate a WebdynSun Classic .ini from the written spec."""
    errors: list[str] = []
    raw = path.read_bytes()
    if raw.startswith(b"\xef\xbb\xbf"):
        errors.append("INI has UTF-8 BOM")
    if b"\r\r\n" in raw:
        errors.append("INI has double CR")
    remaining = raw.replace(b"\r\n", b"")
    if b"\r" in remaining or b"\n" in remaining:
        errors.append("INI expected strict CRLF line endings")
    try:
        text = raw.decode("utf-8")
    except UnicodeDecodeError as exc:
        return [f"INI invalid UTF-8 ({exc})"]

    if "Modbus_RequestsTables={" not in text or "Modbus_VariablesTables={" not in text:
        return errors + ["INI missing required Modbus tables"]

    request_sizes: dict[int, int] = {}
    variable_indices: set[int] = set()
    req_tuples: set[tuple[str, ...]] = set()
    var_tuples: set[tuple[str, ...]] = set()
    split_notes: list[str] = []

    seen_req = seen_var = in_req = in_var = False
    for line_no, line in enumerate(text.splitlines(), 1):
        if line.startswith("# SPLIT64 "):
            split_notes.append(line[len("# SPLIT64 ") :])
            continue
        s = line.strip()
        if not s or s.startswith("#"):
            continue
        if s == "Modbus_RequestsTables={":
            if seen_req or seen_var:
                errors.append(f"INI line {line_no}: duplicate or misplaced request table")
            seen_req, in_req, in_var = True, True, False
            continue
        if s == "Modbus_VariablesTables={":
            if not seen_req or in_req or seen_var:
                errors.append(f"INI line {line_no}: unclosed or duplicate variable table")
            seen_var, in_req, in_var = True, False, True
            continue
        if s == "}":
            if not (in_req or in_var):
                errors.append(f"INI line {line_no}: unexpected closing brace")
            in_req = in_var = False
            continue

        cols = s.split(";")
        if in_req:
            if len(cols) != 10:
                errors.append(f"INI line {line_no}: request row must have 10 fields")
                continue
            req_tuples.add((cols[0], *cols[2:8]))
            try:
                r_idx, r_fc, w_fc, r_start, r_nb = (
                    int(cols[0]),
                    int(cols[2]),
                    int(cols[3]),
                    int(cols[4]),
                    int(cols[5]),
                )
            except ValueError:
                errors.append(f"INI line {line_no}: non-integer request field")
                continue
            if r_idx <= 0 or r_idx in request_sizes:
                errors.append(f"INI line {line_no}: invalid or duplicate request index {r_idx}")
            request_sizes[r_idx] = r_nb
            if cols[6] not in {"1", "2"} or cols[7] not in {"1", "2"}:
                errors.append(f"INI line {line_no}: invalid request enable flag")
            if (r_fc == 0 and cols[6] == "1") or (
                (cols[7] == "2" and w_fc != 0)
                or (
                    cols[7] == "1"
                    and (
                        w_fc not in {5, 6, 15, 16}
                        or (w_fc in {5, 6} and r_nb != 1)
                        or (w_fc in {5, 15} and r_fc not in {0, 1})
                        or (w_fc in {6, 16} and r_fc not in {0, 3})
                        or (w_fc == 16 and r_nb > 123)
                    )
                )
            ):
                errors.append(f"INI line {line_no}: inconsistent read/write function or width")
            if r_fc not in {0, 1, 2, 3, 4}:
                errors.append(f"INI line {line_no}: invalid read FC {r_fc}")
            if not (0 <= r_start <= 65535):
                errors.append(f"INI line {line_no}: startRegister {r_start} out of bounds")
            if not (1 <= r_nb <= _MAX_INI_REQUEST_REGS):
                errors.append(f"INI line {line_no}: reqNbRegisters {r_nb} out of bounds")
            if r_start + r_nb > 65536:
                errors.append(f"INI line {line_no}: request exceeds 65535")
        elif in_var:
            if len(cols) != 12:
                errors.append(f"INI line {line_no}: variable row must have 12 fields")
                continue
            var_tuples.add(tuple(cols[1:]))
            try:
                v_idx, v_req, v_type, v_sign, v_pos = (
                    int(cols[0]),
                    int(cols[1]),
                    int(cols[3]),
                    int(cols[4]),
                    int(cols[5]),
                )
            except ValueError:
                errors.append(f"INI line {line_no}: non-integer variable field")
                continue
            if v_idx <= 0 or v_idx in variable_indices:
                errors.append(f"INI line {line_no}: invalid or duplicate variable index {v_idx}")
            variable_indices.add(v_idx)
            if v_req not in request_sizes:
                errors.append(f"INI line {line_no}: unknown varReqIndex {v_req}")
            elif v_pos + int(v_type in {5, 6, 7, 8}) > request_sizes[v_req]:
                errors.append(f"INI line {line_no}: variable exceeds request size")
            if v_type not in range(1, 11) or v_sign not in {1, 2} or v_pos < 1:
                errors.append(f"INI line {line_no}: invalid varType/varSigned/varPosition")
            for ci, label in ((8, "coeffA"), (9, "coeffB")):
                raw_c = cols[ci].strip()
                if raw_c:
                    try:
                        if not math.isfinite(float(raw_c)):
                            errors.append(f"INI line {line_no}: non-finite {label}")
                    except ValueError:
                        errors.append(f"INI line {line_no}: non-numeric {label} {raw_c!r}")
            if cols[11].strip() not in _SPEC_SUN_ACTIONS:
                errors.append(f"INI line {line_no}: invalid varAction {cols[11]!r}")
        else:
            errors.append(f"INI line {line_no}: unexpected content outside tables")

    if in_req or in_var or not request_sizes or not variable_indices:
        errors.append("INI unclosed or empty table")
    if split_notes:
        errors.extend(_oracle_validate_split64(split_notes, req_tuples, var_tuples))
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


def test_independent_oracle_agrees_on_entire_catalog_imt_and_gill() -> None:
    csvs = sorted(p for p in CATALOG_DIR.rglob("*.csv") if "sources" not in p.parts)
    assert len(csvs) >= 20
    failures: list[str] = []
    for csv_path in csvs:
        errs = oracle_validate_sunpm_csv(csv_path)
        if errs:
            failures.append(f"{csv_path.name}: {errs[:3]}")
    assert not failures, "\n".join(failures[:20])


def test_independent_oracle_rejects_spec_violations(tmp_path: Path) -> None:
    bad = tmp_path / "MET_Test_Bad.csv"
    bad.write_bytes(
        b"\xef\xbb\xbfModbus;Meter;Test;Bad;;EXTRA;;;;;\n"
        b"1;9;70000;FLOAT32;;=CMD();;nan;0;W;4\n"
        b"2;3;10;U16;;Reserved;;1.0;0.0;;4\r\n"
    )
    errs = oracle_validate_sunpm_csv(bad)
    joined = " | ".join(errs)
    assert "UTF-8 BOM" in joined
    assert "missing CR" in joined
    assert "header[5:]" in joined
    assert "invalid FC" in joined
    assert "non-canonical/unsupported type" in joined
    assert "unescaped formula prefix" in joined
    assert "non-finite CoefA" in joined
    assert "active reserve row" in joined

    bare_cr = tmp_path / "MET_Test_BareCR.csv"
    bare_cr.write_bytes(b"Modbus;Meter;Test;Model;;;;;;;\r\n1;3;0;U16;;Val\rX;;1.0;0.0;V;4\r\n")
    assert "Bare CR" in " | ".join(oracle_validate_sunpm_csv(bare_cr))

    bad_ini = tmp_path / "MET_Test_Bad.ini"
    bad_ini.write_bytes(
        b'# SPLIT64 {"index":"1","type":"U64","name":"E","high":"H","low":"L",'
        b'"factor":"1","offset":"0","request":"1","fc":"3","address":0,"action":"4","unit":"Wh"}\r\n'
        b"Modbus_RequestsTables={\r\n"
        b"1;Req1;3;0;0;1;1;2;0;0\r\n"
        b"}\r\n"
        b"Modbus_VariablesTables={\r\n"
        b"1;1;V1;3;2;2;;;1;0;;4\r\n"
        b"}\r\n"
    )
    ini_joined = " | ".join(oracle_validate_classic_ini(bad_ini))
    assert "variable exceeds request size" in ini_joined
    assert "SPLIT64 #1" in ini_joined
