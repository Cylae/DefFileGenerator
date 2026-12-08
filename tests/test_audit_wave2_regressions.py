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


def test_run_generator_streaming_utf8_boundary_65535(tmp_path: Path) -> None:
    header = b"Address,Name,Type,Unit\n"
    row2_prefix = b"101,Temp"  # 'é' in "Température" must straddle 65535..65536
    row1_overhead = len(b"100,,U16,W\n")
    pad_len = 65535 - len(header) - row1_overhead - len(row2_prefix)
    assert pad_len > 0
    row1 = b"100," + (b"a" * pad_len) + b",U16,W\n"
    split_payload = header + row1 + row2_prefix + "érature,U16,C\n".encode()
    assert split_payload[65535:65537] == b"\xc3\xa9"

    in_csv = tmp_path / "split_utf8.csv"
    in_csv.write_bytes(split_payload)
    out_csv = tmp_path / "INV_Acme_SplitUtf8.csv"
    assert run_generator(
        GeneratorConfig(
            input_file=str(in_csv),
            output=str(out_csv),
            manufacturer="Acme",
            model="SplitUtf8",
            strict_validation=True,
        )
    )
    out_text = out_csv.read_text(encoding="utf-8")
    assert "Température" in out_text
    assert "Ã©" not in out_text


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
