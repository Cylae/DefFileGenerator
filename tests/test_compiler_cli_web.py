"""End-to-end CLI and Web Studio integration tests for DefinitionCompiler and protocol intel."""

from __future__ import annotations

import csv
import json
from pathlib import Path

from fastapi.testclient import TestClient

import web.app as web_app
from DefFileGenerator.main import main as cli_main


def test_cli_compile_full_pipeline_with_ini_scorecard_and_loopback(tmp_path: Path) -> None:
    src = tmp_path / "source.csv"
    src.write_text(
        "\n".join(
            [
                "RegisterType,Address,Type,Name,Factor,Unit,Action",
                "Holding,40003,F32,Active Power (W),x0.1,,RO",
                "Holding,40001,U16,Device Status,1,,RO",
                "Holding,40001,U16,Dup Status,1,,RO",
                "Input,30010,U64,Total Energy (kWh),/10,,RO",
            ]
        )
        + "\n",
        encoding="utf-8",
    )
    out_csv = tmp_path / "out.csv"
    out_ini = tmp_path / "out.ini"
    score_json = tmp_path / "scorecard.json"

    cli_main(
        [
            "compile",
            str(src),
            "--manufacturer",
            "CliMfg",
            "--model",
            "CliModel",
            "-o",
            str(out_csv),
            "--emit-ini",
            str(out_ini),
            "--address-convention",
            "modicon5",
            "--byte-order",
            "ABCD",
            "--sort-registers",
            "--deduplicate",
            "drop",
            "--canonicalize-units",
            "--extract-units-from-name",
            "--verify-loopback",
            "--scorecard-json",
            str(score_json),
        ]
    )

    assert out_csv.is_file()
    assert out_ini.is_file()
    assert score_json.is_file()

    rows = list(csv.reader(out_csv.read_text(encoding="utf-8").splitlines(), delimiter=";"))
    assert len(rows) == 4  # header + 3 non-duplicate rows
    assert rows[1][1:4] == ["3", "0", "U16"]
    assert rows[2][1:4] == ["3", "2", "F32"]
    assert rows[3][1:4] == ["4", "9", "U64"]

    summary = json.loads(score_json.read_text(encoding="utf-8"))
    assert summary["success"] is True
    assert summary["register_count"] == 3
    assert summary["scorecard"]["score"] >= 80
    assert summary["ini_stats"]["split64_count"] == 1
    assert summary["loopback"]["passed"] is True


def test_cli_generate_and_run_with_protocol_intel_flags(tmp_path: Path) -> None:
    src = tmp_path / "raw.csv"
    src.write_text(
        "RegisterType,Address,Type,Name,Factor,Unit,Action\n"
        "Holding,40005,F32,Grid Power (W),1,,RO\n"
        "Holding,40001,U16,Status,1,,RO\n",
        encoding="utf-8",
    )
    out_run = tmp_path / "run_out.csv"
    cli_main(
        [
            "run",
            str(src),
            "--manufacturer",
            "RunMfg",
            "--model",
            "RunModel",
            "-o",
            str(out_run),
            "--address-convention",
            "modicon5",
            "--byte-order",
            "CDAB",
            "--sort-registers",
            "--extract-units-from-name",
            "--canonicalize-units",
            "--canonical-tags",
        ]
    )
    rows = list(csv.reader(out_run.read_text(encoding="utf-8").splitlines(), delimiter=";"))
    assert rows[1][2] == "0"
    assert rows[2][2] == "4"
    assert rows[2][3] == "F32_W"
    assert rows[2][9] == "W"

    out_gen = tmp_path / "gen_out.csv"
    cli_main(
        [
            "generate",
            str(src),
            "--manufacturer",
            "GenMfg",
            "--model",
            "GenModel",
            "-o",
            str(out_gen),
            "--address-convention",
            "modicon5",
            "--sort-registers",
        ]
    )
    gen_rows = list(csv.reader(out_gen.read_text(encoding="utf-8").splitlines(), delimiter=";"))
    assert gen_rows[1][2] == "0"
    assert gen_rows[2][2] == "4"


def test_web_convert_with_protocol_intel_ini_scorecard_and_loopback() -> None:
    payload = (
        b"RegisterType,Address,Type,Name,Factor,Unit,Action\n"
        b"Holding,40003,F32,Active Power (W),x0.1,,RO\n"
        b"Holding,40001,U16,Status,1,,RO\n"
        b"Holding,40001,U16,Dup Status,1,,RO\n"
    )

    with TestClient(web_app.app) as client:
        resp = client.post(
            "/api/convert",
            files={"file": ("regs.csv", payload, "text/csv")},
            data={
                "manufacturer": "WebMfg",
                "model": "WebModel",
                "address_convention": "modicon5",
                "byte_order": "ABCD",
                "sort_registers": "true",
                "deduplicate_policy": "drop",
                "canonicalize_units": "true",
                "extract_units_from_name": "true",
                "emit_classic_ini": "true",
                "verify_loopback": "true",
            },
        )
        assert resp.status_code == 200, resp.text
        body = resp.json()
        assert body["is_valid"] is True
        assert body["register_count"] == 2
        assert body["scorecard"]["score"] >= 80
        assert body["ini_content"] and "Modbus_RequestsTables={" in body["ini_content"]
        assert body["ini_stats"]["request_count"] == 1
        assert body["loopback"]["passed"] is True
        assert body["loopback"]["csv_signals_verified"] == 2

        bad = client.post(
            "/api/convert",
            files={"file": ("regs.csv", payload, "text/csv")},
            data={"address_convention": "bad_conv"},
        )
        assert bad.status_code == 400


def test_modicon_addresses_match_across_cli_and_web(tmp_path: Path) -> None:
    src = tmp_path / "references.csv"
    src.write_bytes(
        b"Address,Name,Type,Action\n"
        b"00012,Contact,U16,R\n"
        b"10010,Relay,U16,R\n"
        b"30001,Voltage,FLOAT,R\n"
        b"40011,Power,FLOAT,R\n"
        b"49999,Status,U16,R\n"
    )

    def registers(text: str) -> list[list[str]]:
        rows = list(csv.reader(text.splitlines(), delimiter=";"))
        return [r[1:4] for r in rows[1:]]

    expected = [
        ["1", "13", "U16"],
        ["2", "11", "U16"],
        ["4", "2", "F32"],
        ["3", "12", "F32"],
        ["3", "10000", "U16"],
    ]
    outputs = {}
    for command in ("generate", "run", "compile"):
        out = tmp_path / f"{command}.csv"
        cli_main(
            [
                command,
                str(src),
                "--manufacturer",
                "Lab",
                "--model",
                "Meter",
                "-o",
                str(out),
                "--address-convention",
                "modicon5",
                "--address-offset",
                "2",
            ]
        )
        outputs[command] = registers(out.read_text(encoding="utf-8"))

    with TestClient(web_app.app) as client:
        response = client.post(
            "/api/convert",
            files={"file": (src.name, src.read_bytes(), "text/csv")},
            data={"address_convention": "modicon5", "address_offset": "2"},
        )
    assert response.status_code == 200, response.text
    outputs["web"] = registers(response.json()["csv_content"])
    assert outputs == dict.fromkeys(("generate", "run", "compile", "web"), expected)


def test_modicon_run_rejects_offset_before_first_register(tmp_path: Path) -> None:
    import pytest

    src = tmp_path / "negative.csv"
    src.write_text("Address,Name,Type\n40001,Power,U16\n", encoding="utf-8")
    out = tmp_path / "existing.csv"
    out.write_bytes(b"last known good")
    with pytest.raises(SystemExit) as exc:
        cli_main(
            [
                "run",
                str(src),
                "-o",
                str(out),
                "--manufacturer",
                "Lab",
                "--model",
                "Meter",
                "--address-convention",
                "modicon5",
                "--address-offset",
                "-1",
                "--force",
            ]
        )
    assert exc.value.code != 0
    assert out.read_bytes() == b"last known good"


def test_modicon_explicit_function_and_section_override_inference() -> None:
    from DefFileGenerator.extractor import Extractor

    rows = [
        {"Address": "300001", "Name": "Phase", "Type": "U16"},
        {"Address": "300002", "Name": "Current", "Type": "U16", "RegisterType": "3"},
        {"Address": "", "Name": "FC04"},
        {"Address": "400011", "Name": "Voltage", "Type": "U16"},
    ]
    mapped = list(Extractor().map_and_clean([rows], address_convention="modicon6"))
    assert [r["RegisterType"] for r in mapped] == ["Input", "3", "Input Register"]
