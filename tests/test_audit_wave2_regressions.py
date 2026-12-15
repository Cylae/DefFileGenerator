"""
Wave 2 Audit Regression Tests — Falsifiable proofs for every defect fixed in the post-fc4294a3 audit.
"""

from __future__ import annotations

import csv
import io
import json
import os
import re
import time
from pathlib import Path

from DefFileGenerator.batch_parser import BatchModbusParser
from DefFileGenerator.def_gen import Generator, GeneratorConfig, run_generator
from DefFileGenerator.discovery.definition_exporter import DefinitionExporter
from DefFileGenerator.discovery.document_extractor import DocumentExtractor
from DefFileGenerator.discovery.identity_resolver import IdentityResolver
from DefFileGenerator.discovery.metadata_detector import detect_source_metadata
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    IdentityCandidate,
    ProtocolTransport,
    RegisterDataType,
)
from DefFileGenerator.discovery.register_normalizer import RegisterNormalizer
from DefFileGenerator.extractor import RE_FIRST_ADDR_CANDIDATE, Extractor
from DefFileGenerator.io_utils import iter_definition_csvs
from DefFileGenerator.knowledge_miner import (
    auto_fix_definition_file,
    enrich_definition_file,
    infer_sunpm_tag,
)
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.versioning import update_range_versions


def test_discovery_exporter_string_bitfield_and_action3_pass_pillars(tmp_path: Path) -> None:
    model = CanonicalEquipmentModel(
        manufacturer="TestVendor",
        model="ModelX",
        category="Inverter",
        registers=[
            CanonicalRegisterRecord(
                id="r1",
                name="Serial Number",
                address=100,
                read_fc=3,
                data_type=RegisterDataType.STRING,
                register_count=8,
            ),
            CanonicalRegisterRecord(
                id="r2",
                name="Fault Bits 16",
                address=110,
                read_fc=3,
                data_type=RegisterDataType.BITFIELD16,
                register_count=1,
            ),
            CanonicalRegisterRecord(
                id="r3",
                name="Status Bits 32",
                address=112,
                read_fc=3,
                data_type=RegisterDataType.BITFIELD32,
                register_count=2,
            ),
            CanonicalRegisterRecord(
                id="r4",
                name="Power Limit Param",
                address=120,
                read_fc=3,
                data_type=RegisterDataType.U16,
                action_code=3,
                is_writable=True,
            ),
        ],
    )
    csv_text = DefinitionExporter().export(model)
    out = tmp_path / "INV_TestVendor_ModelX.csv"
    out.write_bytes(csv_text.encode("utf-8"))
    ok, issues = verify_file_pillars(out, strict_crlf=True)
    assert ok, issues
    rows = list(csv.reader(io.StringIO(csv_text), delimiter=";"))[1:]
    assert rows[0][2] == "100_16"
    assert rows[0][3] == "STRING"
    assert rows[1][3] == "U16"
    assert rows[2][3] == "U32"
    assert rows[3][10] == "1"


def test_normalizer_identical_tagged_rows_and_readonly_fc_guards() -> None:
    csv_bytes = (
        b"FC,Address,Name,Type,Scale,Unit,Access\n"
        b"3,100,Active Power,U16,1,W,R\n"
        b"3,100,Active Power,U16,1,W,R\n"
        b"1,10,Start Coil,U16,1,,RW\n"
        b"4,20,Input Voltage,U16,0.1,V,RW\n"
    )
    doc = DocumentExtractor().extract_document_from_bytes(csv_bytes, filename="norm.csv")
    model = RegisterNormalizer().normalize(
        tables=doc.tables,
        identity=IdentityCandidate(
            manufacturer="Acme", model_family="M1", exact_model="M1", category="Inverter"
        ),
    )
    assert model.unresolved_rows == []
    assert len(model.registers) == 3
    by_addr = {r.address: r for r in model.registers}
    assert by_addr[100].canonical_sunpm_tag == "P_AC"
    assert by_addr[10].is_writable is True
    assert by_addr[10].write_fc == 5
    assert by_addr[20].is_writable is False
    assert by_addr[20].write_fc is None


def test_metadata_detector_does_not_false_positive_on_sunsynk() -> None:
    meta = detect_source_metadata(
        filename="Sunsynk_8kW_Hybrid_Inverter.pdf",
        text_sample="Sunsynk Hybrid Inverter Modbus Protocol Rev 1.2 (holding registers 0..500)",
    )
    assert meta.transport == ProtocolTransport.MODBUS
    assert meta.sunspec_base_address is None


def test_extractor_redos_bom_json_scalefactor_and_read_coil_status(tmp_path: Path) -> None:
    t0 = time.perf_counter()
    assert RE_FIRST_ADDR_CANDIDATE.match("1-" * 40 + "!") is None
    assert RE_FIRST_ADDR_CANDIDATE.match("1 1 " * 40 + "!") is None
    assert (time.perf_counter() - t0) < 0.05

    bom_json = tmp_path / "bom.json"
    bom_json.write_bytes(
        b"\xef\xbb\xbf"
        + json.dumps(
            {
                "holding_registers": [
                    {"address": 100, "name": "Grid Voltage", "type": "U16", "unit": "V"}
                ]
            }
        ).encode("utf-8")
    )
    ext = Extractor()
    rows_json = [r for tbl in ext.extract_from_json(str(bom_json)) for r in tbl]
    assert len(rows_json) == 1

    raw_rows = [
        [
            {"Address": "", "Name": "Function Code 0x01 - Read Coil Status", "Type": ""},
            {"Address": "10", "Name": "Relay Coil", "Type": "U16"},
            {
                "RegisterType": "Holding Register",
                "Address": "100",
                "Name": "Grid V",
                "Type": "U16",
                "ScaleFactor": "-2",
            },
        ]
    ]
    mapped = list(ext.map_and_clean(iter(raw_rows)))
    assert mapped[0]["RegisterType"] == "Coil"
    assert mapped[1]["Factor"] == "0.01"
    assert mapped[1]["ScaleFactor"] == "0"
    proc = list(Generator().process_rows(iter([mapped[1]])))
    assert proc[0]["CoefA"] == "0.010000"


def test_knowledge_miner_enrich_autofix_and_cmd_percent(tmp_path: Path) -> None:
    assert infer_sunpm_tag("Active Power Setpoint") == "CMD_P_AC_SET_PERCENT"
    assert infer_sunpm_tag("cmdPwrPct") == "CMD_P_AC_SET_PERCENT"
    assert infer_sunpm_tag("Active Power Limit (kW)") == "CMD_P_AC_SET_ABS"

    csv_p = tmp_path / "INV_Acme_M1.csv"
    csv_p.write_bytes(
        b"Modbus;Inverter;Acme;M1;;;;;;;\r\n"
        b"1;3;100;U16;;Active Power;RealPower;1.000000;0.000000;W;4\r\n"
        b"2;3;101;U16;;Total Active Power;;1.000000;0.000000;W;4\r\n"
    )
    enrich_definition_file(str(csv_p), str(csv_p))
    ok, issues = verify_file_pillars(csv_p, strict_crlf=True)
    assert ok, issues

    dup_p = tmp_path / "INV_Acme_Dup.csv"
    dup_p.write_bytes(
        b"Modbus;Inverter;Acme;Dup;;;;;;;\r\n"
        b"1;3;100;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
        b"2;3;100;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
        b"3;3;101;U16;;Grid Voltage;U_AC_1;0.100000;0.000000;V;4\r\n"
    )
    counts = auto_fix_definition_file(dup_p, dup_p)
    assert counts["duplicates_removed"] == 1
    ok2, issues2 = verify_file_pillars(dup_p, strict_crlf=True)
    assert ok2, issues2


def test_batch_parser_removes_invalid_post_tag_file_and_run_generator_cp1252(
    tmp_path: Path,
) -> None:
    in_dir = tmp_path / "in"
    out_dir = tmp_path / "out"
    in_dir.mkdir()
    (in_dir / "Acme_Inv1.csv").write_text(
        "Address,Name,Type,Unit,Tag\n100,Active Power,U16,W,P_AC\n101,Grid Power,U16,W,P_AC\n",
        encoding="utf-8",
    )
    bp = BatchModbusParser(strict=True, force=False, tag=False)
    s1 = bp.process_directory(in_dir, out_dir)
    assert s1["failures"] == 1
    assert list(out_dir.glob("*.csv")) == []

    cp_in = tmp_path / "cp1252.csv"
    cp_in.write_bytes("Address,Name,Type,Unit\r\n100,Température,U16,°C\r\n".encode("cp1252"))
    cp_out = tmp_path / "INV_Acme_CP.csv"
    assert run_generator(
        GeneratorConfig(
            input_file=str(cp_in),
            output=str(cp_out),
            manufacturer="Acme",
            model="CP",
            strict_validation=True,
        )
    )
    ok, issues = verify_file_pillars(cp_out, strict_crlf=True)
    assert ok, issues


def test_iter_definition_csvs_prunes_sources_and_preserves_order(tmp_path: Path) -> None:
    (tmp_path / "VendorA" / "R1" / "WebdynSunPM").mkdir(parents=True)
    (tmp_path / "VendorB" / "R2" / "WebdynSunPM").mkdir(parents=True)
    (tmp_path / "sources" / "VendorA").mkdir(parents=True)
    a = tmp_path / "VendorA" / "R1" / "WebdynSunPM" / "INV_VendorA_R1.csv"
    b = tmp_path / "VendorB" / "R2" / "WebdynSunPM" / "MET_VendorB_R2.csv"
    src_csv = tmp_path / "sources" / "VendorA" / "manual.csv"
    for p in (a, b, src_csv):
        p.write_text("x\n", encoding="utf-8")

    expected = sorted(
        (p for p in tmp_path.rglob("*.csv") if "sources" not in p.parts),
        key=lambda p: p.as_posix(),
    )
    actual = iter_definition_csvs(tmp_path)
    assert actual == expected
    assert os.fspath(src_csv) not in [os.fspath(p) for p in actual]


def test_run_generator_streaming_utf8_across_64k_boundary_and_late_cp1252(
    tmp_path: Path,
) -> None:
    # 1. Place UTF-8 two-byte char '°' (C2 B0) straddling byte offset 65535/65536
    header = b"Address,Name,Type,Unit\r\n"
    pad_row = b"1,Voltage Sample,U16,V\r\n"
    rows: list[bytes] = [header]
    total = len(header)
    addr = 1
    while total + len(pad_row) < 65520:
        r = f"{addr},Sample_{addr:04d},U16,V\r\n".encode("ascii")
        rows.append(r)
        total += len(r)
        addr += 1
    prefix = f"{addr},Temp_".encode("ascii")
    # Put filler in Name column; total + len(prefix) + filler == 65529 + len(",U16,") == 65535 -> '°' (C2 B0) straddles 65535/65536
    filler_len = 65535 - (total + len(prefix) + len(b",U16,"))
    assert filler_len >= 0
    split_row = prefix + b"X" * filler_len + b",U16," + "°C\r\n".encode()
    split_bytes = b"".join(rows) + split_row
    assert split_bytes[65535:65537] == "°".encode()
    # Confirm '°' crosses byte index 65535 or sits past 64 KiB cleanly
    utf8_in = tmp_path / "split_utf8.csv"
    utf8_in.write_bytes(split_bytes)
    utf8_out = tmp_path / "INV_Acme_SplitUtf8.csv"
    assert run_generator(
        GeneratorConfig(
            input_file=str(utf8_in),
            output=str(utf8_out),
            manufacturer="Acme",
            model="SplitUtf8",
            strict_validation=True,
        )
    )
    out_text = utf8_out.read_text(encoding="utf-8")
    assert "°C" in out_text
    assert "Â°C" not in out_text

    # 2. Pure ASCII before 64 KiB + CP1252 '°' (0xB0) past 64 KiB must decode as windows-1252
    cp_rows = [b"Address,Name,Type,Unit\r\n"]
    cur_len = len(cp_rows[0])
    idx = 1
    while cur_len < 66000:
        line = f"{idx},Signal_{idx:05d},U16,V\r\n".encode("ascii")
        cp_rows.append(line)
        cur_len += len(line)
        idx += 1
    cp_rows.append(f"{idx},Ambient Temp,U16,".encode("ascii") + "°C\r\n".encode("cp1252"))
    cp_in = tmp_path / "late_cp1252.csv"
    cp_in.write_bytes(b"".join(cp_rows))
    cp_out = tmp_path / "INV_Acme_LateCP1252.csv"
    assert run_generator(
        GeneratorConfig(
            input_file=str(cp_in),
            output=str(cp_out),
            manufacturer="Acme",
            model="LateCP1252",
            strict_validation=True,
        )
    )
    assert "°C" in cp_out.read_text(encoding="utf-8")


def test_enrich_definition_preserves_later_explicit_canonical_tag(tmp_path: Path) -> None:
    csv_p = tmp_path / "INV_Acme_Tags.csv"
    csv_p.write_bytes(
        b"Modbus;Inverter;Acme;Tags;;;;;;;\r\n"
        b"1;3;100;U16;;Active Power;;1.000000;0.000000;W;4\r\n"
        b"2;3;101;U16;;Total Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    enrich_definition_file(str(csv_p), str(csv_p))
    rows = list(csv.reader(io.StringIO(csv_p.read_text(encoding="utf-8")), delimiter=";"))[1:]
    # Row 2 must keep its explicit P_AC tag and Row 1 must not duplicate or wipe it
    assert rows[1][6] == "P_AC"
    assert rows[0][6] == ""


def test_versioning_preserves_sources_provenance_without_local_sources_dir(tmp_path: Path) -> None:
    range_dir = tmp_path / "Acme" / "M100"
    (range_dir / "WebdynSunPM").mkdir(parents=True)
    csv_p = range_dir / "WebdynSunPM" / "INV_Acme_M100_Generic.csv"
    csv_p.write_bytes(
        b"Modbus;Inverter;Acme;M100;;;;;;;\r\n"
        b"1;3;100;U16;;Grid Voltage;U_AC_1;0.100000;0.000000;V;4\r\n"
    )
    (range_dir / "sources").mkdir()
    manual = range_dir / "sources" / "Acme_M100_Modbus.pdf"
    manual.write_bytes(b"%PDF-1.4 mock content")
    first = update_range_versions(range_dir)
    assert len(first["sources"]) == 1
    saved_sha = first["sources"][0]["sha256"]

    # Remove per-range sources/ mirror and re-run versioning: provenance must survive
    manual.unlink()
    (range_dir / "sources").rmdir()
    second = update_range_versions(range_dir)
    assert len(second["sources"]) == 1
    assert second["sources"][0]["sha256"] == saved_sha
    assert second["files"]["WebdynSunPM/INV_Acme_M100_Generic.csv"]["sources"] == [
        "Acme_M100_Modbus.pdf"
    ]


def test_identity_resolver_boundary_and_alarm_action_code_export() -> None:
    cands = IdentityResolver().resolve("SMA Sunny Tripower Smart Energy")
    assert cands and cands[0].exact_model == "Sunny Tripower Smart Energy"

    model = CanonicalEquipmentModel(
        manufacturer="Acme",
        model="Inverter1",
        category="Inverter",
        registers=[
            CanonicalRegisterRecord(
                id="r1",
                name="Inverter Fault Alarm",
                address=100,
                read_fc=4,
                data_type=RegisterDataType.U16,
                action_code=1,
                is_writable=False,
            ),
            CanonicalRegisterRecord(
                id="r2",
                name="Power Limit Setpoint",
                address=101,
                read_fc=3,
                data_type=RegisterDataType.U16,
                action_code=3,
                is_writable=True,
            ),
        ],
    )
    csv_text = DefinitionExporter().export(model)
    rows = list(csv.reader(io.StringIO(csv_text), delimiter=";"))[1:]
    assert rows[0][10] == "9"  # Read-only alarm -> WebdynSunPM Alarm action 9
    assert rows[1][10] == "1"  # Writable param -> WebdynSunPM Command action 1


def test_production_catalog_zero_encoding_quote_and_semantic_defects() -> None:
    """Ensure all canonical production WebdynSunPM CSVs are free of encoding, quote, and tag/unit defects."""
    prod_root = Path(__file__).resolve().parent.parent / "production"
    csv_files = sorted(prod_root.glob("*/*/WebdynSunPM/*.csv"))
    assert len(csv_files) >= 600

    issues: list[str] = []
    for cp in csv_files:
        rel = cp.relative_to(prod_root).as_posix()
        raw = cp.read_text(encoding="utf-8")
        for r in list(csv.reader(raw.splitlines(), delimiter=";"))[1:]:
            if len(r) < 11:
                continue
            joined = ";".join(r)
            row_id = f"{rel}:row{r[0]}(addr={r[2]})"
            if "\ufffd" in joined:
                issues.append(f"{row_id}: U+FFFD replacement char")
            if any(m in joined for m in ("Â°", "Â³", "Â²", "Âµ")):
                issues.append(f"{row_id}: mojibake unit/text")
            if "（" in joined or "）" in joined:
                issues.append(f"{row_id}: fullwidth CJK parentheses")
            if r[9] in ("'-", "'%"):
                issues.append(f"{row_id}: quote placeholder unit {r[9]!r}")

            t = r[6].strip()
            if not t:
                continue
            if t in ("CMD_ON", "CMD_OFF") and "harmonic" in r[5].lower():
                issues.append(f"{row_id}: false-positive {t} on harmonic register")
            if not re.fullmatch(r"[A-Za-z0-9_]+", t) and not t.startswith(("PLN[", "WMaxLim_Ena_")):
                issues.append(f"{row_id}: malformed tag {t!r}")

            u = r[9].strip().lstrip("'").lower()
            tu = t.upper()
            if not u or tu.startswith(("CMD_", "NUM_", "STATE_", "STATUS_", "ALARM_", "FAULT_")):
                continue
            mismatch = (
                (
                    re.match(r"^U_(?:AC|DC|CELL)", tu)
                    and u
                    in (
                        "a",
                        "ma",
                        "ka",
                        "w",
                        "kw",
                        "mw",
                        "wh",
                        "kwh",
                        "mwh",
                        "hz",
                        "var",
                        "kvar",
                        "va",
                        "kva",
                        "°c",
                        "c",
                        "%",
                    )
                )
                or (
                    re.match(r"^I_(?:AC|DC)", tu)
                    and u
                    in (
                        "v",
                        "mv",
                        "kv",
                        "w",
                        "kw",
                        "mw",
                        "wh",
                        "kwh",
                        "mwh",
                        "hz",
                        "var",
                        "kvar",
                        "va",
                        "kva",
                        "°c",
                        "c",
                        "%",
                    )
                )
                or (
                    re.match(r"^P_(?:AC|DC|RATED|CHG|DISCHG)", tu)
                    and u
                    in ("v", "mv", "kv", "a", "ma", "ka", "wh", "kwh", "mwh", "hz", "°c", "c", "%")
                )
                or (
                    re.match(r"^Q_AC", tu)
                    and u in ("v", "a", "w", "kw", "mw", "wh", "kwh", "kvarh", "hz", "°c", "c", "%")
                )
                or (
                    re.match(r"^S_AC", tu)
                    and u in ("v", "a", "w", "kw", "mw", "wh", "kwh", "hz", "°c", "c", "%")
                )
                or (
                    re.match(r"^E_(?:TOT|DAY|EXP|IMP|CHG|DISCHG)", tu)
                    and u in ("v", "a", "w", "kw", "hz", "°c", "c", "%")
                )
                or (
                    re.match(r"^FREQ", tu)
                    and u in ("v", "a", "w", "kw", "wh", "kwh", "°c", "c", "%")
                )
                or (
                    re.match(r"^TEMP", tu)
                    and u
                    in ("v", "a", "w", "kw", "wh", "kwh", "hz", "var", "kvar", "va", "kva", "%")
                )
            )
            if mismatch:
                issues.append(f"{row_id}: tag/unit mismatch {t!r} vs {r[9]!r} ({r[5]!r})")

    assert not issues, f"Found {len(issues)} catalog defects:\n" + "\n".join(issues[:25])


def test_vendor_writers_preserve_existing_file_on_midwrite_failure(tmp_path: Path) -> None:
    """Verify vendor CSV writers use atomic staging so mid-write errors never corrupt existing output."""
    import pytest

    from DefFileGenerator.vendors.classic import write_certified_csv
    from DefFileGenerator.vendors.goodwe import write_goodwe_csv
    from DefFileGenerator.vendors.sma import write_sma_csv
    from DefFileGenerator.vendors.x7 import write_definition_file

    sentinel = b"Modbus;Inverter;KnownGood;Baseline;;;;;;;\r\n1;3;100;U16;;P;P_AC;1.000000;0.000000;W;4\r\n"
    bad_rows: list[dict[str, object]] = [
        {"fc": "3", "address": "100", "data_type": "U16", "name": "OK", "tag": "P_AC"},
        {"fc": "3", "data_type": "U16", "name": "MissingAddress"},  # triggers KeyError mid-write
    ]

    writers = [
        ("classic.csv", write_certified_csv),
        ("goodwe.csv", write_goodwe_csv),
        ("sma.csv", write_sma_csv),
        ("x7.csv", write_definition_file),
    ]
    for fname, writer_fn in writers:
        target = tmp_path / fname
        target.write_bytes(sentinel)
        with pytest.raises(KeyError):
            writer_fn(target, "Inverter", "Acme", "AtomicTest", bad_rows)  # type: ignore[arg-type]
        assert target.read_bytes() == sentinel, f"{fname} was corrupted after mid-write failure"
        leftover_tmps = [p for p in tmp_path.iterdir() if p.suffix == ".tmp"]
        assert not leftover_tmps, f"Leftover temp files after failure in {fname}: {leftover_tmps}"


def test_x7_compute_coefficients_rejects_nan_and_infinity() -> None:
    """Non-finite scale inputs must fall back safely to (1.0, 0.0)."""
    from DefFileGenerator.vendors.x7 import compute_coefficients

    assert compute_coefficients("nan") == (1.0, 0.0)
    assert compute_coefficients("inf") == (1.0, 0.0)
    assert compute_coefficients("-inf") == (1.0, 0.0)
    assert compute_coefficients("0") == (1.0, 0.0)


def test_sma_nested_webdynsunpm_routes_companion_ini_to_sibling_webdynsun(tmp_path: Path) -> None:
    """When SMA production resolves inside WebdynSunPM/, companion .ini goes into ../WebdynSun/."""
    from DefFileGenerator.vendors.sma import generate_all_sma_definitions

    repo_root = Path(__file__).resolve().parent.parent
    nested_wpm = tmp_path / "production" / "SMA" / "SunnyBoy" / "WebdynSunPM"
    nested_wpm.mkdir(parents=True, exist_ok=True)
    # Seed one canonical CSV target inside nested WebdynSunPM/
    csv_target = nested_wpm / "INV_SMA_SunnyBoy.csv"
    csv_target.write_bytes(
        b"Modbus;Inverter;SMA;SB;;;;;;;\r\n1;3;30001;U16;;P;P_AC;1.0;0.0;W;4\r\n"
    )

    generate_all_sma_definitions(repo_root, output_root=tmp_path)
    expected_ini = nested_wpm.parent / "WebdynSun" / "INV_SMA_SunnyBoy.ini"
    assert expected_ini.is_file()
    assert not csv_target.with_suffix(".ini").exists()
