"""Adversarial & boundary tests for DefinitionCompiler, enrichment, encoding, and Web Lab/Inspector."""

from __future__ import annotations

from pathlib import Path

import pytest
from fastapi import HTTPException

from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler
from DefFileGenerator.io_utils import staged_text_output
from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.semantics.auditor import (
    audit_definition_file,
    enrich_definition_file,
    enrich_definition_rows,
)
from DefFileGenerator.webdynsun_ini import verify_webdynsun_ini
from web.services.lab import _decode_text_bytes_strict, run_virtual_lab_simulation


def test_enrich_definition_rows_uniqueness_and_idempotency() -> None:
    rows = [
        {
            "Name": "Active Power",
            "Tag": "pac",
            "RegisterType": "3",
            "Type": "U16",
            "Unit": "W",
            "Action": "4",
        },
        {
            "Name": "Active Power Backup",
            "Tag": "pac",
            "RegisterType": "3",
            "Type": "U16",
            "Unit": "W",
            "Action": "4",
        },
        {
            "Name": "Voltage",
            "Tag": "P_AC",
            "RegisterType": "3",
            "Type": "U16",
            "Unit": "V",
            "Action": "4",
        },
        {
            "Name": "Grid Frequency",
            "Tag": "",
            "RegisterType": "3",
            "Type": "U16",
            "Unit": "Hz",
            "Action": "4",
        },
    ]
    mod1 = enrich_definition_rows(rows, equipment_type="Inverter")
    assert mod1 == 4
    assert [r["Tag"] for r in rows] == ["P_AC", "", "U_DC", "FREQ"]
    non_empty = [r["Tag"] for r in rows if r["Tag"]]
    assert len(non_empty) == len(set(non_empty))

    mod2 = enrich_definition_rows(rows, equipment_type="Inverter")
    assert mod2 == 0


@pytest.mark.parametrize("src_encoding", ["utf-8-sig", "windows-1252", "utf-16"])
def test_enrich_definition_file_encodings_crlf_and_idempotency(
    tmp_path: Path, src_encoding: str
) -> None:
    csv_text = (
        "Modbus;Inverter;Acme;M1;;;;;;;\n"
        "1;3;0;U16;;Température;;0.100000;0.000000;°C;4\r\n"
        "2;3;1;U16;;Active Power;pac;1.000000;0.000000;W;4\n"
    )
    target = tmp_path / "INV_Acme_M1.csv"
    target.write_bytes(csv_text.encode(src_encoding))

    mod1 = enrich_definition_file(str(target), str(target))
    assert mod1 >= 1
    first_bytes = target.read_bytes()
    assert not first_bytes.startswith(b"\xef\xbb\xbf")
    assert b"\r\n" in first_bytes
    assert b"\n" not in first_bytes.replace(b"\r\n", b"")
    ok, issues = verify_file_pillars(target, strict_crlf=True)
    assert ok, issues

    mod2 = enrich_definition_file(str(target), str(target))
    assert mod2 == 0
    assert target.read_bytes() == first_bytes


def test_enrich_and_audit_reject_corrupt_and_nul_bytes(tmp_path: Path) -> None:
    bad_cp1252 = tmp_path / "bad_cp1252.csv"
    bad_cp1252.write_bytes(
        b"Modbus;Inverter;Acme;M1;;;;;;;\r\n1;3;0;U16;;Power\x81;;1.000000;0.000000;W;4\r\n"
    )
    with pytest.raises(ValueError, match="losslessly"):
        enrich_definition_file(str(bad_cp1252), str(bad_cp1252))

    rep = audit_definition_file(bad_cp1252)
    assert rep.is_valid is False
    assert any(i.code in {"ENCODING_ERROR", "IO_ERROR"} for i in rep.errors)

    nul_csv = tmp_path / "nul.csv"
    nul_csv.write_bytes(
        b"Modbus;Inverter;Acme;M1;;;;;;;\r\n1;3;0;U16;;Power\x00;;1.000000;0.000000;W;4\r\n"
    )
    with pytest.raises(ValueError, match="NUL"):
        enrich_definition_file(str(nul_csv), str(nul_csv))


def test_compiler_per_row_explicit_tag_and_double_compile_idempotency(tmp_path: Path) -> None:
    rows = [
        {
            "RegisterType": "3",
            "Address": "0",
            "Type": "U16",
            "Name": "Custom Point",
            "Tag": "active_power",
            "Unit": "W",
            "Action": "4",
        },
        {
            "RegisterType": "3",
            "Address": "1",
            "Type": "U16",
            "Name": "Active Power",
            "Tag": "",
            "Unit": "W",
            "Action": "4",
        },
        {
            "RegisterType": "3",
            "Address": "2",
            "Type": "U64",
            "Name": "Total Energy",
            "Tag": "",
            "Unit": "Wh",
            "Action": "4",
        },
        {
            "RegisterType": "3",
            "Address": "6",
            "Type": "I32",
            "Name": "=SUM(A1)+evil",
            "Tag": "",
            "Unit": "W",
            "Action": "4",
        },
    ]
    compiler = DefinitionCompiler()
    opts = CompileOptions(
        manufacturer="Acme",
        model="M64",
        auto_tag=True,
        emit_classic_ini=True,
        ini_split_64bit=True,
    )
    res1 = compiler.compile_rows(rows, opts)
    assert res1.is_valid is True
    assert ";active_power;" in res1.csv_content
    assert ";P_AC;" in res1.csv_content
    assert ";E_TOT;" in res1.csv_content
    assert "'=SUM(A1)+evil" in res1.csv_content
    assert (
        res1.ini_content is not None
        and "Total Energy_HI" in res1.ini_content
        and "Total Energy_LO" in res1.ini_content
    )

    out_csv = tmp_path / "INV_Acme_M64.csv"
    out_csv.write_bytes(res1.csv_content.encode("utf-8"))
    res2 = compiler.compile_file(out_csv, opts)
    assert res2.csv_content == res1.csv_content
    assert res2.ini_content == res1.ini_content


def test_staged_text_output_preserves_existing_file_on_write_failure(tmp_path: Path) -> None:
    target = tmp_path / "INV_Acme_Existing.csv"
    original = "Modbus;Inverter;Acme;Existing;;;;;;;\r\n"
    target.write_bytes(original.encode("utf-8"))

    with pytest.raises(RuntimeError, match="disk write failure"):
        with staged_text_output(target, encoding="utf-8") as fp:
            fp.write("CORRUPT_PARTIAL")
            raise RuntimeError("disk write failure")

    assert target.read_bytes().decode("utf-8") == original


def test_verify_webdynsun_ini_rejects_oversized_file(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import DefFileGenerator.webdynsun_ini as wini

    monkeypatch.setattr(wini, "MAX_DOCUMENT_INPUT_BYTES", 32)
    ini_path = tmp_path / "big.ini"
    ini_path.write_bytes(b"[Modbus_RequestsTables]\r\n" + b"A" * 64)
    ok, issues = verify_webdynsun_ini(ini_path)
    assert ok is False
    assert any("maximum allowed size" in msg for msg in issues)


def test_web_lab_64bit_split_ini_and_strict_decode() -> None:
    csv_64 = (
        "Modbus;Inverter;Acme;Pack64;;;;;;;\r\n"
        "1;3;0;U64;;Total Energy;E_TOT;1.000000;0.000000;Wh;4\r\n"
    )
    res = run_virtual_lab_simulation(csv_content=csv_64, verify_ini=True)
    assert res["passed"] is True
    assert res["ini_signals_verified"] >= 1

    with pytest.raises(HTTPException) as exc_info:
        _decode_text_bytes_strict(b"bad\x81byte", "Test CSV")
    assert exc_info.value.status_code == 400


def test_wave5_utf16_nul_and_utf32_rejected(tmp_path: Path) -> None:
    u16_nul = ("Modbus;Inverter;Acme;M1;;;;;;;\r\n1;3;0;U16;;Power\x00Bad;;1;0;W;4\r\n").encode(
        "utf-16"
    )
    f_u16_nul = tmp_path / "u16_nul.csv"
    f_u16_nul.write_bytes(u16_nul)
    with pytest.raises(ValueError, match="NUL"):
        enrich_definition_file(str(f_u16_nul), str(f_u16_nul))

    u32_bom = "Modbus;Inverter;Acme;M1;;;;;;;\r\n".encode("utf-32-le")
    f_u32 = tmp_path / "u32le.csv"
    f_u32.write_bytes(b"\xff\xfe\x00\x00" + u32_bom)
    with pytest.raises(ValueError, match="UTF-32"):
        enrich_definition_file(str(f_u32), str(f_u32))


def test_wave5_enrich_rows_none_tag_and_compiler_duplicate_sort_and_case_keys() -> None:
    rows_none = [
        {"Name": "Active Power", "Tag": None, "RegisterType": "3", "Type": "U16", "Unit": "W"},
        {"Name": "Grid Frequency", "Tag": None, "RegisterType": "3", "Type": "U16", "Unit": "Hz"},
    ]
    assert enrich_definition_rows(rows_none, equipment_type="Inverter") == 2
    assert [r["Tag"] for r in rows_none] == ["P_AC", "FREQ"]

    compiler = DefinitionCompiler()
    opts = CompileOptions(
        manufacturer="Acme",
        model="MDup",
        auto_tag=True,
        sort_registers=True,
        deduplicate_policy="warn",
        strict_validation=False,
    )
    dup_rows = [
        {
            "RegisterType": "3",
            "Address": "10",
            "Type": "U16",
            "Name": "Active Power",
            "Tag": "",
            "Unit": "W",
        },
        {
            "RegisterType": "3",
            "Address": "10",
            "Type": "U16",
            "Name": "Active Power",
            "Tag": "custom_explicit",
            "Unit": "W",
        },
        {
            "RegisterType": "3",
            "Address": "20",
            "Type": "U16",
            "Name": "Grid Voltage",
            "TAG": "uppercase_key",
            "Unit": "V",
        },
        {
            "RegisterType": "3",
            "Address": "21",
            "Type": "U16",
            "Name": "Grid Current",
            " Tag ": "padded_key",
            "Unit": "A",
        },
    ]
    res = compiler.compile_rows(dup_rows, opts)
    assert ";P_AC;" in res.csv_content
    assert ";custom_explicit;" in res.csv_content
    assert ";uppercase_key;" in res.csv_content
    assert ";padded_key;" in res.csv_content


def test_wave5_web_lab_inline_nul_surrogate_utf16_and_quality_isolation(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    from web.services import lab as _lab_svc

    with pytest.raises(HTTPException) as exc_nul:
        run_virtual_lab_simulation(
            csv_content="Modbus;Inverter;Acme;M1;;;;;;;\r\n1;3;0;U16;;Bad\x00Power;P_AC;1.0;0.0;W;4\r\n"
        )
    assert exc_nul.value.status_code == 400

    with pytest.raises(HTTPException) as exc_sur:
        run_virtual_lab_simulation(
            csv_content="Modbus;Inverter;Acme;M1;;;;;;;\r\n1;3;0;U16;;Bad\ud800Power;P_AC;1.0;0.0;W;4\r\n"
        )
    assert exc_sur.value.status_code == 400

    u16_valid = (
        "Modbus;Inverter;Acme;M1;;;;;;;\r\n"
        "1;3;0;U16;;Température;TEMP_AMB;0.100000;0.000000;°C;4\r\n"
    ).encode("utf-16")
    assert "Température" in _decode_text_bytes_strict(u16_valid, "UTF-16 CSV")

    prod_dir = tmp_path / "production"
    range_dir = prod_dir / "Acme" / "M1" / "WebdynSunPM"
    range_dir.mkdir(parents=True)
    (range_dir / "INV_Acme_Valid.csv").write_bytes(
        b"Modbus;Inverter;Acme;Valid;;;;;;;\r\n1;3;0;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n"
    )
    (range_dir / "INV_Acme_BadCP1252.csv").write_bytes(
        b"Modbus;Inverter;Acme;Bad;;;;;;;\r\n1;3;0;U16;;Power\x81;;1.000000;0.000000;W;4\r\n"
    )
    monkeypatch.setattr(
        _lab_svc,
        "_scan_definition_entries",
        lambda _dir: [
            (str(range_dir / "INV_Acme_Valid.csv"), "INV_Acme_Valid.csv", 1, 100),
            (str(range_dir / "INV_Acme_BadCP1252.csv"), "INV_Acme_BadCP1252.csv", 1, 100),
        ],
    )
    _lab_svc.clear_quality_cache()
    q_res = _lab_svc.compute_catalog_quality(
        prod_dir, catalog_label="production", source_name="production"
    )
    assert q_res["total_definitions"] == 1


def test_web_lab_inline_nul_delegates_to_shared_guard(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    """Inline CSV NUL screening uses the central io_utils guard, not a duplicated check."""
    from web.services import lab as _lab_svc

    seen: list[tuple[str, str]] = []

    def spy_reject_nul_bytes(text: str, label: str = "definition file") -> None:
        seen.append((text, label))
        if "\x00" in text:
            raise ValueError(f"Binary NUL bytes detected in {label}.")

    monkeypatch.setattr(_lab_svc, "reject_nul_bytes", spy_reject_nul_bytes)
    with pytest.raises(HTTPException) as exc_info:
        run_virtual_lab_simulation(csv_content="Modbus;Bad\x00Power;;;;;;;;")
    assert exc_info.value.status_code == 400
    assert exc_info.value.detail == "Binary NUL bytes detected in Definition CSV."
    assert seen == [("Modbus;Bad\x00Power;;;;;;;;", "Definition CSV")]
