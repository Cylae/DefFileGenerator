"""Deterministic generator of hostile manufacturer manuals for fuzzing and QA."""

from __future__ import annotations

import argparse
import hashlib
import io
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from openpyxl import Workbook

CATEGORIES: tuple[str, ...] = (
    "mixed_delimiters_csv",
    "bom_cp1252_and_broken_bytes",
    "csv_formula_injection",
    "reserved_and_padding",
    "acc64_and_swaps",
    "overlapping_and_out_of_range",
    "duplicate_blank_headers",
    "hostile_xlsx",
    "malformed_json_and_truncated",
    "hostile_xml",
)


def _seed_token(seed: int, index: int, salt: str) -> str:
    digest = hashlib.sha256(f"{seed}:{index}:{salt}".encode()).hexdigest()
    return digest[:8]


def _seed_int(seed: int, index: int, salt: str, modulo: int) -> int:
    digest = hashlib.sha256(f"{seed}:{index}:{salt}".encode()).digest()
    return int.from_bytes(digest[:4], "big") % modulo


def _write_xlsx(path: Path, variant: int, token: str) -> None:
    wb = Workbook()
    ws = wb.active
    if ws is None:
        raise RuntimeError("Workbook missing active worksheet")
    ws.title = "ModbusMap"
    ws.append([f"Vendor Banner v{variant}", "", "", "", ""])
    ws.append(["Ignored Subtitle Row", "Rev 2.1", "", "", ""])
    ws.append(["RegisterType", "Address", "Type", "Name", "Factor", "Offset", "Unit", "Action"])
    ws.append(["Holding", 40001 + variant, "FLOAT", f"Active_Power_{token}", 0.1, 0, "W", "RO"])
    ws.append(["Holding", 40003 + variant, "U64", f"Energy_Acc_{token}", 1, 0, "Wh", "RO"])
    ws.append(["Holding", 40007 + variant, "U16", "Reserved", 1, 0, "", "RO"])
    ws.append(["Input", 30001 + variant, "I16", "Température onduleur", 0.1, -40, "°C", "RO"])
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    out_buf = io.BytesIO()
    with (
        zipfile.ZipFile(buf, "r") as zin,
        zipfile.ZipFile(out_buf, "w", compression=zipfile.ZIP_DEFLATED) as zout,
    ):
        for info in sorted(zin.infolist(), key=lambda entry: entry.filename):
            raw = zin.read(info.filename)
            if info.filename == "docProps/core.xml":
                raw = re.sub(
                    rb"<dcterms:(created|modified)([^>]*)>[^<]*</dcterms:\1>",
                    rb"<dcterms:\1\2>2026-01-01T00:00:00Z</dcterms:\1>",
                    raw,
                )
            fixed_info = zipfile.ZipInfo(info.filename, date_time=(2026, 1, 1, 0, 0, 0))
            fixed_info.compress_type = zipfile.ZIP_DEFLATED
            zout.writestr(fixed_info, raw)
    path.write_bytes(out_buf.getvalue())


def _build_case(out_dir: Path, index: int, seed: int) -> tuple[Path, str]:
    category = CATEGORIES[index % len(CATEGORIES)]
    variant = _seed_int(seed, index, "var", 500)
    token = _seed_token(seed, index, category)

    if category == "mixed_delimiters_csv":
        path = out_dir / f"hostile_{index:03d}_{category}.csv"
        lines = [
            "RegisterType;Address;Type;Name;Factor;Offset;Unit;Action",
            f'3;{40001 + variant};U16;"Grid;Voltage_{token}";0.1;0;V;4',
            f"3,{40002 + variant},F32,ActivePower_{token},1,0,W,4",
            f"4\t{30001 + variant}\tI16\tTemp_Internal_{token}\t0.1\t-40\tC\t4",
        ]
        path.write_bytes("\r\n".join(lines).encode("utf-8"))
        return path, category

    if category == "bom_cp1252_and_broken_bytes":
        path = out_dir / f"hostile_{index:03d}_{category}.csv"
        body = (
            "RegisterType;Address;Type;Name;Factor;Offset;Unit;Action\r\n"
            f"3;{40010 + variant};I16;Température onduleur {token};0.1;-40;°C;4\r\n"
            f"3;{40011 + variant};U16;Puissance réactive;1;0;var;4\r\n"
        )
        if index % 2 == 0:
            raw = b"\xef\xbb\xbf" + body.encode("utf-8")
        else:
            raw = body.encode("cp1252") + b"\r\n3;40099;U16;Broken\xff\xfeByte;1;0;;4\r\n"
        path.write_bytes(raw)
        return path, category

    if category == "csv_formula_injection":
        path = out_dir / f"hostile_{index:03d}_{category}.csv"
        lines = [
            "RegisterType;Address;Type;Name;Tag;Factor;Offset;Unit;Action",
            f"3;{40100 + variant};U16;=CMD|' /C calc'!A0_{token};=1+1;1;-40.0;+1+1;4",
            f"3;{40101 + variant};I16;-@SUM(1,2)_{token};BAD_TAG;0.1;+25.0;\t=HYPERLINK();4",
            f"3;{40102 + variant};U16;\uff1d2+2_{token};SAFE_TAG;1;0;\uff20evil;4",
        ]
        path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8"))
        return path, category

    if category == "reserved_and_padding":
        path = out_dir / f"hostile_{index:03d}_{category}.csv"
        lines = [
            "RegisterType;Address;Type;Name;Factor;Offset;Unit;Action",
            f"3;{40200 + variant};U16;Reserve;1;0;;4",
            f"3;{40201 + variant};pad;RESERVED_{token};1;0;;4",
            f"3;{40202 + variant};U16;Dummy_Register;1;0;;4",
            f"3;{40203 + variant};U16;Valid_State_{token};1;0;;4",
        ]
        path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8"))
        return path, category

    if category == "acc64_and_swaps":
        path = out_dir / f"hostile_{index:03d}_{category}.csv"
        lines = [
            "RegisterType;Address;Type;Name;Factor;Offset;Unit;Action",
            f"3;{40300 + variant};U64;Total_Energy_{token};1;0;Wh;4",
            f"3;{40304 + variant};I64;Signed_Accum_{token};1;0;Wh;4",
            f"3;{40308 + variant};F64;HighPrec_Flow_{token};1;0;W;4",
            f"3;{40312 + variant};FLOAT;Legacy_Float_{token};1;0;W;4",
            f"3;{40314 + variant};F32_WB;Swapped_Float_{token};1;0;V;4",
        ]
        path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8"))
        return path, category

    if category == "overlapping_and_out_of_range":
        path = out_dir / f"hostile_{index:03d}_{category}.csv"
        lines = [
            "RegisterType;Address;Type;Name;Factor;Offset;Unit;Action",
            f"3;{100 + variant};U32;Span_32_{token};1;0;W;4",
            f"3;{101 + variant};U16;Overlap_16_{token};1;0;W;4",
            "3;-1;U16;Negative_Addr;1;0;;4",
            "3;70000;U16;Above_65535;1;0;;4",
            f"3;{110 + variant};U16;NaN_Factor;NaN;Infinity;W;4",
        ]
        path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8"))
        return path, category

    if category == "duplicate_blank_headers":
        path = out_dir / f"hostile_{index:03d}_{category}.csv"
        lines = [
            "Modbus FC;Register;;DataType;Register;Description;Gain;;Unit",
            f"3;{40400 + variant};;{('float32' if index % 2 == 0 else 'IEEE754')};999;Power_{token};0.1;;W",
            f"4;{30400 + variant};;uint16;888;Status_{token};1;;",
        ]
        path.write_bytes(("\r\n".join(lines) + "\r\n").encode("utf-8"))
        return path, category

    if category == "hostile_xlsx":
        path = out_dir / f"hostile_{index:03d}_{category}.xlsx"
        _write_xlsx(path, variant, token)
        return path, category

    if category == "malformed_json_and_truncated":
        path = out_dir / f"hostile_{index:03d}_{category}.json"
        if index % 2 == 0:
            path.write_text('{"registers": [{"Address": "40001", "Type": ', encoding="utf-8")
        else:
            payload = [
                {
                    "RegisterType": "3",
                    "Address": str(40500 + variant),
                    "Type": "U16",
                    "Name": f"JSON_Reg_{token}",
                    "Factor": "1",
                    "Offset": "0",
                    "Unit": "V",
                    "Action": "4",
                }
            ]
            path.write_text(json.dumps(payload), encoding="utf-8")
        return path, category

    # hostile_xml
    path = out_dir / f"hostile_{index:03d}_{category}.xml"
    if index % 2 == 0:
        xml_payload = (
            '<?xml version="1.0"?>'
            '<!DOCTYPE lolz [<!ENTITY lol "lol"><!ENTITY lol2 "&lol;&lol;">]>'
            f"<registers><row><address>{40600 + variant}</address><name>&lol2;</name></row></registers>"
        )
    else:
        xml_payload = f"<registers><row><address>{40600 + variant}</address><name>{token}"
    path.write_text(xml_payload, encoding="utf-8")
    return path, category


def generate_corpus(out_dir: Path, *, count: int = 50, seed: int = 42) -> dict[str, Any]:
    """Generate a deterministic corpus of hostile manuals strictly inside out_dir."""
    if count < 1:
        raise ValueError(f"count must be >= 1, got {count}")
    target = out_dir.resolve()
    target.mkdir(parents=True, exist_ok=True)
    entries: list[dict[str, Any]] = []
    for idx in range(count):
        file_path, category = _build_case(target, idx, seed)
        raw = file_path.read_bytes()
        entries.append(
            {
                "index": idx,
                "filename": file_path.name,
                "category": category,
                "bytes": len(raw),
                "sha256": hashlib.sha256(raw).hexdigest(),
            }
        )
    manifest = {"seed": seed, "count": count, "files": entries}
    manifest_path = target / "manifest.json"
    manifest_path.write_text(json.dumps(manifest, indent=2) + "\n", encoding="utf-8")
    return manifest


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--count", type=int, default=50, help="Number of hostile manuals.")
    parser.add_argument("--out", type=Path, required=True, help="Output directory.")
    parser.add_argument("--seed", type=int, default=42, help="Deterministic corpus seed.")
    args = parser.parse_args(argv)
    manifest = generate_corpus(args.out, count=args.count, seed=args.seed)
    print(json.dumps({"generated": manifest["count"], "out": str(args.out), "seed": args.seed}))
    return 0


if __name__ == "__main__":
    sys.exit(main())
