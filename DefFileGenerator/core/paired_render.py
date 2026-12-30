"""Deterministic paired gateway emission and independent physical layout checks."""

from __future__ import annotations

import csv
import io
import json
import re
import unicodedata
from collections.abc import Iterator
from decimal import Decimal

from DefFileGenerator.core.models import MAX_DOCUMENT_INPUT_BYTES
from DefFileGenerator.core.paired_domain import Point, checked_tag, checked_text

# PM type -> Classic type and sign, restricted to the common representation.
_CLASSIC = {
    "BITS": (1, 2),
    "U16": (3, 2),
    "I16": (3, 1),
    "U16_B": (4, 2),
    "I16_B": (4, 1),
    "U32": (5, 2),
    "I32": (5, 1),
    "U32_W": (6, 2),
    "I32_W": (6, 1),
    "F32": (7, 1),
    "F32_W": (8, 1),
}
_SUFFIX = {"ABCD": "", "BADC": "_B", "CDAB": "_W", "DCBA": "_WB"}
_SPLIT = {"U64", "I64", "F64"}
_BASE_KINDS = frozenset({"BITS", "U16", "I16", "U32", "I32", "F32", "U64", "I64", "F64"})
_POINT_ID_RE = re.compile(r"[A-Za-z][A-Za-z0-9_.-]{0,95}")
_REQUESTS = "Modbus_RequestsTables={"
_VARIABLES = "Modbus_VariablesTables={"
_NOTE = "# SPLIT64 "


def _check_layout(manufacturer: str, model: str, category: str, points: tuple[Point, ...]) -> None:
    """Check physical representability before emitting any row from an approved plan."""
    for text in (manufacturer, model, category):
        checked_text(text, "header")
    if not 1 <= len(points) <= 50000:
        raise ValueError("Expected 1..50000 paired parents")
    names: set[str] = set()
    ids: set[str] = set()
    tags: set[str] = set()
    prev_fc = 0
    ends: dict[int, int] = {}
    for p in points:
        if not isinstance(p.id, str) or not _POINT_ID_RE.fullmatch(p.id) or p.id in ids:
            raise ValueError("Missing, invalid, or duplicate paired point identifier")
        ids.add(p.id)
        if p.kind not in _BASE_KINDS:
            raise ValueError("Unsupported paired base data type")
        checked_text(p.name, "name")
        if p.tag:
            checked_text(p.tag, "tag")
            if p.tag in tags:
                raise ValueError("Duplicate paired script tag")
            tags.add(p.tag)
        if p.unit:
            checked_text(p.unit, "unit")
        for number in (p.factor, p.offset):
            if not re.fullmatch(r"-?[0-9]{1,24}(?:\.[0-9]{1,24})?", number):
                raise ValueError("Expected plain decimal coefficients")
            dec = Decimal(number)
            if not dec:
                canonical_num = "0"
            else:
                canonical_num = format(dec, "f")
                if "." in canonical_num:
                    canonical_num = canonical_num.rstrip("0").rstrip(".")
            if canonical_num != number:
                raise ValueError("Expected canonical decimal coefficients")
        if Decimal(p.factor) == 0:
            raise ValueError("Paired factor must be non-zero")
        if p.kind == "BITS" and (p.factor != "1" or p.offset != "0"):
            raise ValueError("A bit point must retain raw scaling")
        checked_tag(p.tag, p.unit, p.kind, p.fc, p.action, p.name)
        if type(p.fc) is not int or p.fc < prev_fc:
            raise ValueError("Paired points must be ordered by (fc, address)")
        prev_fc = p.fc
        children: tuple[str, ...]
        if p.kind in _SPLIT:
            children = (p.name, p.name + "_HI", p.name + "_LO")
            if p.action not in (0, 4):
                raise ValueError("Split values require disabled or instantaneous reads")
            width = 4
        else:
            children = (p.name,)
            width = 2 if p.kind.endswith("32") else 1
        for name in children:
            key = unicodedata.normalize("NFKC", name).casefold()
            if key in names or len(key) > 128:
                raise ValueError("Duplicate paired variable or split name")
            names.add(key)
        if (
            any(type(i) is not int for i in (p.action, p.address, p.fc, p.count))
            or p.order not in _SUFFIX
            or (width != 4 and p.kind + _SUFFIX[p.order] not in _CLASSIC)
            or p.fc not in (1, 2, 3, 4)
            or (p.fc <= 2) != (p.kind == "BITS")
            or p.count != width
            or p.address < ends.get(p.fc, 0)
            or p.address + width > 65536
        ):
            raise ValueError("Unsupported or overlapping paired layout")
        ends[p.fc] = p.address + width
        if p.action == 1:
            write = 5 if p.fc == 1 else (6 if width == 1 else 16)
            if p.fc not in (1, 3) or type(p.write_fc) is not int or p.write_fc != write:
                raise ValueError("Invalid paired write function")
        elif p.write_fc is not None or p.action not in (0, 2, 4, 8):
            raise ValueError("Invalid paired access or action")


def _requests(points: tuple[Point, ...]) -> Iterator[tuple[int, int, int]]:
    """Yield the first and exclusive last point index and total address units."""
    first = 0
    while first < len(points):
        p = points[first]
        count = p.count
        stop = first + 1
        if p.write_fc is None and p.count != 4:
            while stop < len(points):
                q = points[stop]
                if (
                    q.fc != p.fc
                    or q.write_fc is not None
                    or q.count == 4
                    or q.address != p.address + count
                    or count + q.count > 32
                ):
                    break
                count += q.count
                stop += 1
        yield first, stop, count
        first = stop


def render_pair(
    manufacturer: str, model: str, category: str, points: tuple[Point, ...]
) -> tuple[bytes, bytes]:
    """Lower ordered, approved parents to UTF-8 PM and Classic bytes with CRLF."""
    _check_layout(manufacturer, model, category, points)
    pm = io.StringIO(newline="")
    writer = csv.writer(pm, delimiter=";", lineterminator="\r\n")
    writer.writerow(["Modbus", category, manufacturer, model, "", "", "", "", "", "", ""])
    notes: list[str] = []
    requests: list[str] = []
    variables: list[str] = []
    for req, (first, stop, size) in enumerate(_requests(points), 1):
        lead = points[first]
        write = lead.write_fc or 0
        requests.append(
            f"{req};Req{req};{lead.fc};{write};{lead.address};{size};1;{1 if write else 2};;"
        )
        for index in range(first, stop):
            p = points[index]
            dtype = p.kind + _SUFFIX[p.order]
            names = [p.name]
            factor, offset, unit, tag = p.factor, p.offset, p.unit, p.tag
            if p.count == 4:
                high, low = p.name + "_HI", p.name + "_LO"
                split = {
                    "index": str(index + 1),
                    "name": p.name,
                    "address": p.address,
                    "fc": str(p.fc),
                    "type": dtype,
                    "high": high,
                    "low": low,
                    "factor": factor,
                    "offset": offset,
                    "unit": unit,
                    "action": str(p.action),
                    "request": str(req),
                }
                notes.append(_NOTE + json.dumps(split, sort_keys=True, separators=(",", ":")))
                names = [low, high] if "W" in dtype else [high, low]
                dtype, factor, offset, unit, tag = "U32", "1", "0", "", ""
            code, sign = _CLASSIC[dtype]
            for part, name in enumerate(names):
                address = p.address + 2 * part
                position = address - lead.address + 1
                row = len(variables) + 1
                info2 = f"{address}_0_1" if p.fc <= 2 else str(address)
                writer.writerow(
                    [row, p.fc, info2, dtype, "", name, tag, factor, offset, unit, p.action]
                )
                variables.append(
                    f"{row};{req};{name};{code};{sign};{position};;;{factor};{offset};{unit};{p.action}"
                )
    ini = "\r\n".join([*notes, _REQUESTS, *requests, "}", "", _VARIABLES, *variables, "}", ""])
    return pm.getvalue().encode(), ini.encode()


def _require(condition: bool, detail: str) -> None:
    if not condition:
        raise ValueError(f"Paired verification failed for {detail}")


def _lines(data: bytes, limit: int, target: str) -> list[str]:
    _require(
        len(data) <= MAX_DOCUMENT_INPUT_BYTES
        and data.endswith(b"\r\n")
        and data.count(b"\r\n") <= limit,
        f"{target} size or line count",
    )
    text = data.decode("utf-8")
    rows = text[:-2].split("\r\n")
    _require(
        not text.startswith("\ufeff")
        and not any("\r" in row or "\n" in row or "\x00" in row for row in rows),
        f"{target} encoding or CRLF",
    )
    return rows


def _csv_fields(line: str) -> list[str]:
    _require(line.count(";") == 10, "PM column count")
    try:
        fields = next(csv.reader([line], delimiter=";", strict=True))
    except csv.Error as exc:
        raise ValueError("Invalid PM quoting") from exc
    # Approved fields never require quoting. Refuse even a quoted alias of a legal name.
    _require(len(fields) == 11 and ";".join(fields) == line, "PM quoting")
    return fields


def _check_note(line: str, p: Point, index: int, req: int) -> None:
    _require(line.startswith(_NOTE), "split marker")
    payload = line[len(_NOTE) :]
    _require(len(payload) <= 8192, "split metadata size")
    try:
        note = json.loads(payload)
    except (ValueError, RecursionError) as exc:
        raise ValueError("Invalid split metadata") from exc
    _require(
        isinstance(note, dict)
        and type(note.get("address")) is int
        and json.dumps(note, separators=(",", ":"), sort_keys=True) == payload,
        "split encoding",
    )
    base, _, suffix = str(note.get("type")).partition("_")
    order = {"": "ABCD", "B": "BADC", "W": "CDAB", "WB": "DCBA"}.get(suffix)
    _require(
        len(note) == 12
        and base == p.kind
        and order == p.order
        and note["type"] == base + ("_" + suffix if suffix else "")
        and note.get("index") == str(index)
        and note.get("request") == str(req)
        and note.get("address") == p.address
        and note.get("fc") == str(p.fc)
        and note.get("action") == str(p.action)
        and note.get("name") == p.name
        and note.get("high") == p.name + "_HI"
        and note.get("low") == p.name + "_LO"
        and note.get("unit") == p.unit
        and note.get("factor") == p.factor
        and note.get("offset") == p.offset,
        f"split parent {index}",
    )


def _check_type(pm_type: str, code: str, sign: str, kind: str, order: str) -> None:
    """Decode each target independently of the forward type lookup."""
    scalar, _, swap = pm_type.partition("_")
    pm_order = {"": "ABCD", "W": "CDAB", "B": "BADC"}.get(swap)
    _require(
        scalar == kind and pm_order == order and not pm_type.endswith("_"),
        "PM type or byte order",
    )
    _require(sign in ("1", "2"), "Classic sign")
    prefix = "I" if sign == "1" else "U"
    if code == "1":
        decoded = "BITS"
        _require(sign == "2", "unsigned bit")
    elif code in ("3", "4"):
        decoded = prefix + "16"
    elif code in ("5", "6"):
        decoded = prefix + "32"
    elif code in ("7", "8"):
        decoded = "F32"
        _require(sign == "1", "float sign")
    else:
        raise ValueError("Invalid Classic variable type")
    classic_order = {"4": "BADC", "6": "CDAB", "8": "CDAB"}.get(code, "ABCD")
    _require((decoded, classic_order) == (kind, order), "Classic type or byte order")


def verify_pair(
    manufacturer: str,
    model: str,
    category: str,
    points: tuple[Point, ...],
    csv_data: bytes,
    ini_data: bytes,
) -> None:
    """Reparse both files and reconcile every request, variable and split with its parent."""
    _check_layout(manufacturer, model, category, points)
    splits = sum(p.kind in _SPLIT for p in points)
    rows = len(points) + splits
    pm = _lines(csv_data, rows + 1, "PM")
    _require(len(pm) == rows + 1, "PM register count")
    _require(
        _csv_fields(pm[0]) == ["Modbus", category, manufacturer, model] + [""] * 7,
        "PM header",
    )

    ini = _lines(ini_data, splits + len(points) + rows + 5, "Classic")
    # Locate tables from the expected physical row count, independently of request packing.
    boundary = len(ini) - rows - 4
    _require(
        boundary > splits + 1
        and ini[splits] == _REQUESTS
        and ini[boundary : boundary + 3] == ["}", "", _VARIABLES]
        and ini[-1] == "}",
        "Classic tables",
    )
    requests = ini[splits + 1 : boundary]
    variables = ini[boundary + 3 : -1]
    req = child = note = 0
    start = end = cursor = 0
    previous: Point | None = None
    for index, p in enumerate(points, 1):
        split = p.kind in _SPLIT
        dedicated = split or p.write_fc is not None
        if cursor == end:
            # A fully consumed request may end only at a legitimate packing boundary.
            if (
                previous is not None
                and previous.write_fc is None
                and previous.kind not in _SPLIT
                and not dedicated
                and p.fc == previous.fc
                and p.address == end
            ):
                _require(end - start + p.count > 32, "premature read boundary")
            _require(req < len(requests), "missing Classic request")
            fields = requests[req].split(";", 10)
            req += 1
            _require(
                len(fields) == 10 and re.fullmatch(r"[1-9][0-9]?", fields[5]) is not None,
                f"request {req} width",
            )
            width = int(fields[5])
            _require(
                width <= 32
                and (not dedicated or width == p.count)
                and fields[:5]
                == [str(req), f"Req{req}", str(p.fc), str(p.write_fc or 0), str(p.address)]
                and fields[6:] == ["1", "2" if p.write_fc is None else "1", "", ""],
                f"request {req} routing or permissions",
            )
            start = cursor = p.address
            end = start + width
        else:
            _require(
                previous is not None and previous.fc == p.fc and not dedicated,
                f"request {req} mixed access",
            )
        _require(cursor == p.address and cursor + p.count <= end, f"request {req} span")
        if split:
            _check_note(ini[note], p, index, req)
            note += 1
        for part in range(2 if split else 1):
            var = variables[child].split(";", 12)
            child += 1
            row = _csv_fields(pm[child])
            _require(len(var) == 12 and var[1] == str(req), f"Classic variable {child}")
            _require(var[0] == row[0] == str(child), f"variable {child} index")
            if split:
                high = part == (1 if p.order in ("CDAB", "DCBA") else 0)
                name = p.name + ("_HI" if high else "_LO")
                coeffs = ["1", "0", ""]
                _check_type(row[3], var[3], var[4], "U32", "ABCD")
            else:
                name = p.name
                coeffs = [p.factor, p.offset, p.unit]
                _check_type(row[3], var[3], var[4], p.kind, p.order)
            address = str(cursor) + ("_0_1" if p.kind == "BITS" else "")
            _require(
                row[1:3] == [str(p.fc), address]
                and row[4] == ""
                and var[5:8] == [str(cursor - start + 1), "", ""],
                f"variable {child} address",
            )
            _require(
                row[5] == var[2] == name
                and row[6] == ("" if split else p.tag)
                and row[7:10] == var[8:11] == coeffs
                and row[10] == var[11] == str(p.action),
                f"variable {child} identity, scaling or action",
            )
            cursor += 2 if split else p.count
        previous = p
    _require(cursor == end and req == len(requests), "unconsumed Classic request data")
