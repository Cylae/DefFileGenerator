"""Comprehensive tests for Canonical Modbus IR v3, lossless adapters, 8 backends, compiler, and CLI."""

from __future__ import annotations

import base64
import csv
import json
import math
import sys
import tomllib
from pathlib import Path
from unittest.mock import patch

import pytest
import yaml
from pydantic import ValidationError

from DefFileGenerator.core.backends import (
    BackendContext,
    BackendRegistry,
)
from DefFileGenerator.core.compiler import CompileOptions, DefinitionCompiler
from DefFileGenerator.core.ir import (
    IR_SCHEMA_VERSION,
    IRModel,
    IRRegister,
    SourceFact,
    TagAttribution,
    canonical_model_from_ir,
    ir_from_canonical_model,
    ir_from_csv_text,
    ir_from_extracted_rows,
    ir_to_webdyn_rows,
    load_ir_schema_v3,
    validate_ir_schema,
)
from DefFileGenerator.core.validator import validate_csv_text_detailed
from DefFileGenerator.discovery.models import (
    CanonicalEquipmentModel,
    CanonicalRegisterRecord,
    Endianness,
    ProtocolTransport,
    ProvenanceRecord,
    RegisterDataType,
    RegisterSpace,
)
from DefFileGenerator.webdynsun_ini import verify_webdynsun_ini


def _sample_ir_model() -> IRModel:
    return ir_from_extracted_rows(
        [
            {
                "RegisterType": "3",
                "Address": "40001",
                "Type": "U16",
                "Name": "Operating State",
                "Tag": "STATE",
                "Factor": "1",
                "Offset": "0",
                "Unit": "",
                "Action": "9",
            },
            {
                "RegisterType": "3",
                "Address": "40002",
                "Type": "F32_W",
                "Name": "Active Power",
                "Tag": "P_AC",
                "Factor": "1",
                "Offset": "0",
                "Unit": "W",
                "Action": "4",
            },
            {
                "RegisterType": "4",
                "Address": "30010",
                "Type": "U64",
                "Name": "Total Energy",
                "Tag": "E_TOT",
                "Factor": "0.001",
                "Offset": "0",
                "Unit": "kWh",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "40100",
                "Type": "U16",
                "Name": "Power Limit Command",
                "Tag": "CMD_P_AC_SET_PERCENT",
                "Factor": "0.1",
                "Offset": "0",
                "Unit": "%",
                "Action": "1",
            },
            {
                "RegisterType": "1",
                "Address": "10",
                "Type": "BITS",
                "Name": "Remote Start Coil",
                "Tag": "CMD_ON",
                "Factor": "1",
                "Offset": "0",
                "Unit": "",
                "Action": "1",
            },
            {
                "RegisterType": "2",
                "Address": "5",
                "Type": "BITS",
                "Name": "Door Open Discrete",
                "Tag": "DOOR_ALARM",
                "Factor": "1",
                "Offset": "0",
                "Unit": "",
                "Action": "9",
            },
        ],
        manufacturer="SolarLab",
        model="InverterX",
        category="Inverter",
        address_convention="modicon5",
    )


def test_ir_v3_schema_and_json_round_trip() -> None:
    schema = load_ir_schema_v3()
    assert schema["properties"]["ir_schema_version"]["const"] == "3.0"

    ir = _sample_ir_model()
    assert ir.ir_schema_version == IR_SCHEMA_VERSION
    assert len(ir.registers) == 6
    # Modicon5 resolved 40001 -> 0, 30010 -> 9, 00010
    assert ir.registers[0].address == 0
    assert ir.registers[1].endianness == "CDAB"
    assert ir.registers[2].address == 9
    assert ir.registers[3].is_writable is True
    assert ir.registers[3].write_fc == 6

    payload = ir.model_dump(mode="json")
    assert validate_ir_schema(payload) == []

    json_text = ir.to_json()
    restored = IRModel.from_json(json_text)
    assert restored == ir


def test_ir_json_is_independent_of_nested_key_order() -> None:
    first = IRModel(metadata={"device": {"name": "Meter", "id": 0}})
    second = IRModel(metadata={"device": {"id": 0, "name": "Meter"}})
    assert first.to_json() == second.to_json()


def test_ir_ingest_quarantines_explicit_invalid_fc_and_type() -> None:
    rows = [
        {"Address": "0", "RegisterType": "FC003", "Type": "U16"},
        {"Address": "1", "RegisterType": "3", "Type": "UNSUPPORTED"},
        {"Address": "2", "RegisterType": "FC04", "Type": "U16"},
    ]
    ir = ir_from_extracted_rows(rows)
    assert [(reg.read_fc, reg.address) for reg in ir.registers] == [(4, 2)]
    assert ir.unresolved_rows == [
        {"row_index": 1, "reason": "invalid_function_code", "row": rows[0]},
        {"row_index": 2, "reason": "invalid_type", "row": rows[1]},
    ]


def test_ir_v3_rejects_hostile_boundaries() -> None:
    with pytest.raises(ValidationError):
        IRRegister(
            id="r1",
            name="BadFactorZero",
            address=10,
            register_space="holding_register",
            read_fc=3,
            factor=0.0,
        )
    with pytest.raises(ValidationError):
        IRRegister(
            id="r2",
            name="BadFactorNaN",
            address=10,
            register_space="holding_register",
            read_fc=3,
            factor=math.nan,
        )
    with pytest.raises(ValidationError):
        IRRegister(
            id="r3",
            name="BadOffsetInf",
            address=10,
            register_space="holding_register",
            read_fc=3,
            offset=math.inf,
        )
    with pytest.raises(ValidationError):
        IRRegister(
            id="r4",
            name="SpanOverflow",
            address=65535,
            register_space="holding_register",
            read_fc=3,
            data_type="U32",
            register_count=2,
        )
    with pytest.raises(ValidationError):
        IRRegister(
            id="r5",
            name="ReadOnlyWriteFC",
            address=10,
            register_space="input_register",
            read_fc=4,
            write_fc=6,
            is_writable=True,
        )
    with pytest.raises(ValidationError):
        IRRegister(
            id="r6",
            name="OddRaw",
            address=10,
            register_space="holding_register",
            read_fc=3,
            data_type="RAW",
            byte_length=3,
            register_count=2,
        )
    with pytest.raises(ValidationError):
        SourceFact(extraction_confidence=math.nan)

    # Empty tag forces confidence to 0.0
    attr = TagAttribution(tag="  ", confidence=0.9, evidence="none")
    assert attr.confidence == 0.0


def test_canonical_equipment_model_lossless_round_trip() -> None:
    canonical = CanonicalEquipmentModel(
        manufacturer="DiscoveryVendor",
        model="HybridPro",
        hardware_revisions=["HW-B"],
        supported_firmwares=["v2.1.0", "v2.2.0"],
        transport=ProtocolTransport.SUNSPEC_TCP,
        category="Inverter",
        sunspec_base_address=40000,
        registers=[
            CanonicalRegisterRecord(
                id="reg_be",
                name="Grid Frequency",
                address=40010,
                register_space=RegisterSpace.HOLDING_REGISTER,
                read_fc=3,
                data_type=RegisterDataType.S16,
                register_count=1,
                endianness=Endianness.BIG_ENDIAN,
                factor=0.01,
                unit="Hz",
                canonical_sunpm_tag="FREQ",
                action_code=4,  # Measurement -> Webdyn "4"
                is_writable=False,
                provenance=ProvenanceRecord(
                    document_sha256="abc123",
                    document_title="Manual.pdf",
                    page_number=12,
                    extraction_confidence=0.95,
                ),
            ),
            CanonicalRegisterRecord(
                id="reg_le",
                name="Active Power",
                address=40012,
                register_space=RegisterSpace.HOLDING_REGISTER,
                read_fc=3,
                data_type=RegisterDataType.FLOAT32,
                register_count=2,
                endianness=Endianness.LITTLE_ENDIAN,
                factor=1.0,
                unit="W",
                canonical_sunpm_tag="P_AC",
                action_code=2,  # Event -> Webdyn "4", discovery_role="event"
                is_writable=False,
            ),
            CanonicalRegisterRecord(
                id="reg_mbe",
                name="Apparent Power",
                address=40014,
                register_space=RegisterSpace.INPUT_REGISTER,
                read_fc=4,
                data_type=RegisterDataType.S32,
                register_count=2,
                endianness=Endianness.MID_BIG_ENDIAN,
                factor=1.0,
                unit="VA",
                canonical_sunpm_tag="S_AC",
                action_code=4,
                is_writable=False,
            ),
            CanonicalRegisterRecord(
                id="reg_mle",
                name="Total Energy",
                address=40016,
                register_space=RegisterSpace.HOLDING_REGISTER,
                read_fc=3,
                data_type=RegisterDataType.FLOAT64,
                register_count=4,
                endianness=Endianness.MID_LITTLE_ENDIAN,
                factor=1.0,
                unit="Wh",
                canonical_sunpm_tag="E_TOT",
                action_code=4,
                is_writable=False,
            ),
            CanonicalRegisterRecord(
                id="reg_alarm",
                name="Fault Word",
                address=40020,
                register_space=RegisterSpace.HOLDING_REGISTER,
                read_fc=3,
                data_type=RegisterDataType.BITFIELD16,
                register_count=1,
                endianness=Endianness.BIG_ENDIAN,
                canonical_sunpm_tag="ALARM_1",
                action_code=1,  # Alarm (conflicting numerically with Webdyn 1=Write!) -> Webdyn "9"
                is_writable=False,
                bit_allocations={"bit_offset": 2, "bit_width": 3},
            ),
            CanonicalRegisterRecord(
                id="reg_param",
                name="Rated Power Setting",
                address=40022,
                register_space=RegisterSpace.HOLDING_REGISTER,
                read_fc=3,
                data_type=RegisterDataType.S64,
                register_count=4,
                endianness=Endianness.MID_LITTLE_ENDIAN,
                action_code=3,  # Param -> Webdyn "8"
                is_writable=False,
            ),
            CanonicalRegisterRecord(
                id="reg_cmd",
                name="Active Power Setpoint",
                address=40030,
                register_space=RegisterSpace.HOLDING_REGISTER,
                read_fc=3,
                write_fc=6,
                data_type=RegisterDataType.U16,
                register_count=1,
                endianness=Endianness.BIG_ENDIAN,
                canonical_sunpm_tag="CMD_P_AC_SET_PERCENT",
                action_code=3,
                is_writable=True,  # Writable CMD -> Webdyn "1"
            ),
            CanonicalRegisterRecord(
                id="reg_bf32",
                name="Extended Status",
                address=40040,
                register_space=RegisterSpace.HOLDING_REGISTER,
                read_fc=3,
                data_type=RegisterDataType.BITFIELD32,
                register_count=2,
                endianness=Endianness.MID_LITTLE_ENDIAN,
                action_code=4,
                sentinels=[0xFFFFFFFF],
            ),
        ],
    )
    canonical.total_registers = len(canonical.registers)

    ir = ir_from_canonical_model(canonical)
    # Verify exact Endianness & Action translation
    assert [r.endianness for r in ir.registers[:4]] == ["ABCD", "CDAB", "BADC", "DCBA"]
    assert ir.registers[0].data_type == "I16"
    assert ir.registers[1].data_type == "F32"
    assert ir.registers[2].data_type == "I32"
    assert ir.registers[3].data_type == "F64"
    assert ir.registers[4].webdyn_action == "9"  # Alarm 1 -> 9
    assert ir.registers[4].webdyn_type() == "BITS"
    assert ir.registers[4].webdyn_address() == "40020_2_3"
    assert ir.registers[5].webdyn_action == "8"  # Param 3 -> 8
    assert ir.registers[5].data_type == "I64"
    assert ir.registers[6].webdyn_action == "1"  # Writable CMD -> 1
    assert ir.registers[7].webdyn_type() == "U32_WB"  # DCBA not collapsed to CDAB!

    # Round-trip back to CanonicalEquipmentModel
    round_tripped = canonical_model_from_ir(ir)
    assert round_tripped == canonical


def test_ir_preserves_webdyn_native_types() -> None:
    rows = [
        {"Info1": "3", "Info2": "10_0", "Info3": "U8", "Name": "Byte0", "Action": "4"},
        {"Info1": "3", "Info2": "10_1", "Info3": "I8", "Name": "Byte1", "Action": "4"},
        {"Info1": "3", "Info2": "20_12", "Info3": "STR12", "Name": "Serial", "Action": "4"},
        {"Info1": "3", "Info2": "30_4", "Info3": "RAW", "Name": "RawBlock", "Action": "4"},
        {"Info1": "3", "Info2": "40", "Info3": "IP", "Name": "IPv4", "Action": "4"},
        {"Info1": "3", "Info2": "42", "Info3": "IPV6", "Name": "IPv6", "Action": "4"},
        {"Info1": "3", "Info2": "50", "Info3": "MAC", "Name": "MacAddr", "Action": "4"},
    ]
    ir = ir_from_extracted_rows(rows, manufacturer="Net", model="GW")
    assert [r.data_type for r in ir.registers] == [
        "U8",
        "I8",
        "STR12",
        "RAW",
        "IP",
        "IPV6",
        "MAC",
    ]
    assert [r.register_count for r in ir.registers] == [1, 1, 6, 2, 2, 8, 3]
    lowered = ir_to_webdyn_rows(ir)
    assert lowered[0]["Info2"] == "10_0"
    assert lowered[1]["Info2"] == "10_1"
    assert lowered[2]["Info2"] == "20_12"
    assert lowered[2]["Info3"] == "STRING"
    assert lowered[3]["Info2"] == "30_4"
    assert lowered[3]["Info3"] == "RAW"
    assert lowered[4]["Info3"] == "IP"
    assert lowered[5]["Info3"] == "IPV6"
    assert lowered[6]["Info3"] == "MAC"


def test_backend_registry_lists_all_8_backends_and_aliases() -> None:
    registry = BackendRegistry.default()
    targets = registry.list_targets()
    assert targets == (
        "commissioning_bundle",
        "home_assistant",
        "ir_json",
        "mbpoll",
        "sunspec_json",
        "telegraf",
        "webdyn_classic",
        "webdyn_sunpm",
    )
    assert registry.resolve_name("csv") == "webdyn_sunpm"
    assert registry.resolve_name("ini") == "webdyn_classic"
    assert registry.resolve_name("ha_yaml") == "home_assistant"
    assert registry.resolve_name("telegraf-toml") == "telegraf"
    with pytest.raises(ValueError, match="Unknown export target"):
        registry.resolve_name("nonexistent_backend")


def test_all_8_backends_lowering(tmp_path: Path) -> None:
    ir = _sample_ir_model()
    registry = BackendRegistry.default()
    ctx = BackendContext(
        host="10.0.0.50",
        port=502,
        unit_id=3,
        include_pdf=True,
        filename_stem="INV_SolarLab_InverterX",
    )
    results = registry.export_many(ir, registry.list_targets(), context=ctx)
    assert len(results) == 8
    for name, res in results.items():
        assert res.success is True, f"Backend {name} failed: {res.diagnostics}"
        assert res.artifacts

    # 1. webdyn_sunpm: strict CRLF, no BOM, 11-col, valid
    csv_bytes = results["webdyn_sunpm"].primary_bytes
    assert not csv_bytes.startswith(b"\xef\xbb\xbf")
    assert b"\r\n" in csv_bytes
    assert b"\n" not in csv_bytes.replace(b"\r\n", b"")
    csv_text = csv_bytes.decode("utf-8")
    assert csv_text.startswith("Modbus;Inverter;SolarLab;InverterX;")
    assert validate_csv_text_detailed(csv_text, strict=True).is_valid is True

    # 2. webdyn_classic: valid INI (fallback when _W + BITS _0_16 present), plus explicit SPLIT64 check
    ini_path = tmp_path / "out.ini"
    ini_path.write_bytes(results["webdyn_classic"].primary_bytes)
    ini_valid, ini_issues = verify_webdynsun_ini(ini_path)
    assert ini_valid is True, ini_issues

    split64_ir = ir_from_extracted_rows(
        [
            {"RegisterType": "3", "Address": "10", "Type": "U16", "Name": "State", "Action": "4"},
            {
                "RegisterType": "3",
                "Address": "12",
                "Type": "F32",
                "Name": "Power",
                "Unit": "W",
                "Action": "4",
            },
            {
                "RegisterType": "3",
                "Address": "20",
                "Type": "U64",
                "Name": "Energy",
                "Unit": "kWh",
                "Action": "4",
            },
        ],
        manufacturer="SolarLab",
        model="Split64Model",
    )
    split_res = registry.export(split64_ir, "webdyn_classic")
    assert split_res.success is True
    assert "# SPLIT64 " in split_res.primary_text
    split_ini_path = tmp_path / "split64.ini"
    split_ini_path.write_bytes(split_res.primary_bytes)
    assert verify_webdynsun_ini(split_ini_path)[0] is True

    # 3. sunspec_json: deterministic JSON
    ss_data = json.loads(results["sunspec_json"].primary_text)
    assert ss_data["schema"] == "sunspec-pics-json/1.0"
    assert ss_data["models"][0]["count"] == 6

    # 4. commissioning_bundle: HTML with base64 PNG + scorecard + graceful PDF diagnostic
    html_text = results["commissioning_bundle"].primary_text
    assert "data:image/png;base64," in html_text
    b64_part = html_text.split("data:image/png;base64,", 1)[1].split('"', 1)[0]
    png_raw = base64.b64decode(b64_part)
    assert png_raw.startswith(b"\x89PNG\r\n\x1a\n")
    assert "Quality Scorecard" in html_text
    # Either PDF artifact exists or graceful PDF_BACKEND_UNAVAILABLE diagnostic emitted
    if len(results["commissioning_bundle"].artifacts) == 1:
        assert any(
            d.get("code") == "PDF_BACKEND_UNAVAILABLE"
            for d in results["commissioning_bundle"].diagnostics
        )

    # 5. mbpoll: script + CSV table
    mb_res = results["mbpoll"]
    assert len(mb_res.artifacts) == 2
    assert "mbpoll -m tcp -p 502 -a 3" in mb_res.artifacts[0].as_text()
    poll_rows = list(csv.reader(mb_res.artifacts[1].as_text().splitlines()))
    assert poll_rows[0][0] == "Index"
    assert len(poll_rows) == 7

    # 6. home_assistant: valid YAML, strictly write-gated
    ha_cfg = yaml.safe_load(results["home_assistant"].primary_text)
    hub = ha_cfg["modbus"][0]
    assert hub["host"] == "10.0.0.50"
    assert hub["port"] == 502
    switch_addrs = {s["address"] for s in hub["switches"]}
    # Only writable FC01/FC03 registers (addr 99=CMD_P_AC_SET_PERCENT and addr 9=CMD_ON)
    assert switch_addrs == {99, 9}
    # Read-only FC02 discrete input (addr 4) and FC04 input (addr 9) must NOT be in switches
    assert all(bs["address"] == 4 for bs in hub["binary_sensors"])

    # 7. telegraf: valid TOML
    tg_cfg = tomllib.loads(results["telegraf"].primary_text)
    tg_modbus = tg_cfg["inputs"]["modbus"][0]
    assert tg_modbus["slave_id"] == 3
    assert tg_modbus["controller"] == "tcp://10.0.0.50:502"
    assert any(r["byte_order"] == "CDAB" for r in tg_modbus["holding_registers"])

    # 8. ir_json: schema-validated IR v3 JSON
    ir_loaded = IRModel.from_json(results["ir_json"].primary_text)
    assert ir_loaded.manufacturer == "SolarLab"
    assert len(ir_loaded.registers) == 6


def test_webdyn_classic_rejects_unrepresentable_byte_swaps() -> None:
    ir = ir_from_extracted_rows(
        [
            {
                "RegisterType": "3",
                "Address": "10",
                "Type": "F32_WB",
                "Name": "DCBA Float",
                "Action": "4",
            }
        ],
        manufacturer="SwapVendor",
        model="S1",
    )
    res = BackendRegistry.default().export(ir, "webdyn_classic")
    assert res.success is False
    assert any(d.get("code") == "UNREPRESENTABLE_ENDIAN" for d in res.diagnostics)


def test_commissioning_bundle_xss_and_webdyn_dde_escaped() -> None:
    xss_ir = ir_from_extracted_rows(
        [
            {
                "RegisterType": "3",
                "Address": "10",
                "Type": "U16",
                "Name": '=CMD("calc")<script>alert(1)</script>',
                "Tag": "P_AC",
                "Unit": '"><img src=x onerror=alert(1)>',
                "Action": "4",
            }
        ],
        manufacturer='Mfg<script>alert("x")</script>',
        model='Mod"onclick="evil()',
    )
    registry = BackendRegistry.default()

    html_res = registry.export(xss_ir, "commissioning_bundle")
    assert html_res.success is True
    html_text = html_res.primary_text
    assert "<script>" not in html_text
    assert "<img src=x" not in html_text
    assert "&lt;script&gt;" in html_text
    assert "&lt;img src=x onerror=alert(1)&gt;" in html_text

    csv_res = registry.export(xss_ir, "webdyn_sunpm")
    assert csv_res.success is True
    assert "'=CMD" in csv_res.primary_text


def test_definition_compiler_ir_v3_and_multi_target_export(tmp_path: Path) -> None:
    rows = [
        {
            "RegisterType": "Holding",
            "Address": "100",
            "Type": "F32_W",
            "Name": "Active Power (W)",
            "Factor": "1",
            "Unit": "",
            "Action": "4",
        },
        {
            "RegisterType": "Holding",
            "Address": "102",
            "Type": "U16",
            "Name": "Set Power Limit",
            "Tag": "CMD_P_AC_SET_PERCENT",
            "Factor": "0.1",
            "Unit": "%",
            "Action": "1",
        },
    ]
    opts = CompileOptions(
        manufacturer="ACME",
        model="Inv50",
        export_targets=("ir_json", "telegraf", "home_assistant", "mbpoll"),
    )
    out_csv = tmp_path / "INV_ACME_Inv50.csv"
    export_dir = tmp_path / "exports"
    res = DefinitionCompiler().compile_rows(rows, opts, output_csv=out_csv, export_dir=export_dir)
    assert res.success is True
    assert res.ir_model is not None
    assert res.ir_model.ir_schema_version == "3.0"
    assert sorted(res.exported_targets.keys()) == [
        "home_assistant",
        "ir_json",
        "mbpoll",
        "telegraf",
    ]
    assert (export_dir / "INV_ACME_Inv50_ir_v3.json").is_file()
    assert (export_dir / "INV_ACME_Inv50_telegraf.toml").is_file()
    assert (export_dir / "INV_ACME_Inv50_home_assistant.yaml").is_file()
    assert (export_dir / "INV_ACME_Inv50_mbpoll.sh").is_file()

    # Round-trip compile_ir
    recompiled = DefinitionCompiler().compile_ir(res.ir_model, output_csv=tmp_path / "re.csv")
    assert recompiled.success is True
    assert recompiled.register_count == 2


def test_cli_compile_with_target_and_export_format(tmp_path: Path) -> None:
    from DefFileGenerator.main import main

    src_csv = tmp_path / "input.csv"
    src_csv.write_text(
        "Address,RegisterType,Type,Name,Unit,Action\n"
        "10,Holding,U16,Grid Voltage,V,4\n"
        "12,Holding,F32,Active Power,W,4\n",
        encoding="utf-8",
    )
    out_csv = tmp_path / "out" / "INV_CliVendor_M1.csv"
    export_dir = tmp_path / "multi_targets"

    argv = [
        "deffilegen",
        "compile",
        str(src_csv),
        "--manufacturer",
        "CliVendor",
        "--model",
        "M1",
        "-o",
        str(out_csv),
        "--target",
        "ir_json,telegraf",
        "--export-format",
        "commissioning_bundle",
        "--export-dir",
        str(export_dir),
    ]
    with patch.object(sys, "argv", argv):
        main()

    assert out_csv.is_file()
    assert (export_dir / "INV_CliVendor_M1_ir_v3.json").is_file()
    assert (export_dir / "INV_CliVendor_M1_telegraf.toml").is_file()
    assert (export_dir / "INV_CliVendor_M1_commissioning.html").is_file()


def test_compiler_does_not_double_apply_address_convention(tmp_path: Path) -> None:
    rows = [
        {"RegisterType": "3", "Address": "40001", "Type": "U16", "Name": "State", "Action": "4"},
        {"RegisterType": "3", "Address": "40010", "Type": "U16", "Name": "Power", "Action": "4"},
    ]
    res = DefinitionCompiler().compile_rows(
        rows,
        CompileOptions(manufacturer="Mfg", model="Mod", address_convention="modicon5"),
        output_csv=tmp_path / "mod5.csv",
    )
    assert res.ir_model is not None
    assert [r.address for r in res.ir_model.registers] == [0, 9]
    assert all(r.address_convention_applied == "modicon5" for r in res.ir_model.registers)

    one_based = DefinitionCompiler().compile_rows(
        [{"RegisterType": "3", "Address": "10", "Type": "U16", "Name": "Freq", "Action": "4"}],
        CompileOptions(manufacturer="Mfg", model="Mod1B", address_convention="one_based"),
    )
    assert one_based.ir_model is not None
    assert one_based.ir_model.registers[0].address == 9
    assert one_based.ir_model.registers[0].address_convention_applied == "one_based"


def test_cli_run_with_target_without_force_succeeds_once(tmp_path: Path) -> None:
    from DefFileGenerator.main import main

    src_csv = tmp_path / "run_input.csv"
    src_csv.write_text(
        "Address,RegisterType,Type,Name,Unit,Action\n10,Holding,U16,Voltage,V,4\n",
        encoding="utf-8",
    )
    out_csv = tmp_path / "INV_RunMfg_RunMod.csv"
    export_dir = tmp_path / "run_exports"
    argv = [
        "deffilegen",
        "run",
        str(src_csv),
        "--manufacturer",
        "RunMfg",
        "--model",
        "RunMod",
        "-o",
        str(out_csv),
        "--target",
        "ir_json",
        "--export-dir",
        str(export_dir),
    ]
    with patch.object(sys, "argv", argv):
        main()

    assert out_csv.is_file()
    assert (export_dir / "INV_RunMfg_RunMod_ir_v3.json").is_file()


def test_ir_to_webdyn_rows_preserves_submicro_scaling() -> None:
    ir = IRModel(
        manufacturer="Prec",
        model="SubMicro",
        registers=[
            IRRegister(
                id="r_sub",
                name="TinyScale",
                address=10,
                register_space="holding_register",
                read_fc=3,
                data_type="U32",
                register_count=2,
                factor=1e-7,
                offset=1e-8,
                unit="MWh",
            )
        ],
    )
    rows = ir_to_webdyn_rows(ir)
    assert float(rows[0]["CoefA"]) == pytest.approx(1e-7)
    assert float(rows[0]["CoefB"]) == pytest.approx(1e-8)
    csv_res = BackendRegistry.default().export(ir, "webdyn_sunpm")
    assert csv_res.success is True
    assert ";1e-07;1e-08;" in csv_res.primary_text


def test_mbpoll_host_newline_and_telegraf_del_escaped() -> None:
    ir = IRModel(
        manufacturer="Sec\x7fMfg",
        model="Mod\x7f1",
        registers=[
            IRRegister(
                id="r1",
                name="Power\x7fMeter",
                address=10,
                register_space="holding_register",
                read_fc=3,
                data_type="U16",
                register_count=1,
            )
        ],
    )
    registry = BackendRegistry.default()
    mb_res = registry.export(
        ir,
        "mbpoll",
        context=BackendContext(host="10.0.0.1\nrm -rf / #"),
    )
    assert mb_res.success is True
    script = mb_res.primary_text
    assert "\nrm -rf" not in script
    assert "# Target: 10.0.0.1 rm -rf / #:502" in script

    tg_res = registry.export(ir, "telegraf")
    assert tg_res.success is True
    parsed = tomllib.loads(tg_res.primary_text)
    assert parsed["inputs"]["modbus"][0]["name"] == "Sec\x7fMfg_Mod\x7f1"


def test_ir_register_and_schema_reject_bools_type_width_and_bits_bounds() -> None:
    # 1. Booleans rejected on numeric fields in IRRegister
    with pytest.raises(ValidationError):
        IRRegister(
            id="b1", name="BoolAddr", address=True, register_space="holding_register", read_fc=3
        )  # type: ignore[arg-type]
    with pytest.raises(ValidationError):
        IRRegister(
            id="b2",
            name="BoolFactor",
            address=10,
            register_space="holding_register",
            read_fc=3,
            factor=True,
        )  # type: ignore[arg-type]
    with pytest.raises(ValidationError):
        IRRegister(
            id="b3",
            name="BoolCount",
            address=10,
            register_space="holding_register",
            read_fc=3,
            register_count=True,
        )  # type: ignore[arg-type]

    # 2. Booleans rejected in validate_ir_schema
    valid_payload = _sample_ir_model().model_dump(mode="json")
    valid_payload["registers"][0]["address"] = False
    assert validate_ir_schema(valid_payload)

    # 3. register_count consistency against data_type
    with pytest.raises(ValidationError):
        IRRegister(
            id="w1",
            name="BadU32Width",
            address=10,
            register_space="holding_register",
            read_fc=3,
            data_type="U32",
            register_count=1,
        )
    with pytest.raises(ValidationError):
        IRRegister(
            id="w2",
            name="BadMacWidth",
            address=10,
            register_space="holding_register",
            read_fc=3,
            data_type="MAC",
            register_count=2,
        )

    # 4. 16-bit BITS bit_offset / bit_width boundaries
    with pytest.raises(ValidationError):
        IRRegister(
            id="bit1",
            name="BadBitOffset",
            address=10,
            register_space="holding_register",
            read_fc=3,
            data_type="BITS",
            bit_offset=16,
            bit_width=1,
        )
    with pytest.raises(ValidationError):
        IRRegister(
            id="bit2",
            name="BadBitSlice",
            address=10,
            register_space="holding_register",
            read_fc=3,
            data_type="BITS",
            bit_offset=12,
            bit_width=5,
        )


def test_compile_rows_sort_and_drop_preserve_source_fact_provenance() -> None:
    rows = [
        {
            "RegisterType": "4",
            "Address": "30020",
            "Type": "U64",
            "Name": "Total Energy (kWh)",
            "Factor": "0.1",
            "Unit": "",
            "Action": "4",
            "is_ocr": True,
            "page_number": 9,
            "needs_review": True,
            "extraction_confidence": 0.72,
        },
        {
            "RegisterType": "3",
            "Address": "40001",
            "Type": "U16",
            "Name": "Device Status",
            "Factor": "1",
            "Unit": "",
            "Action": "4",
            "is_ocr": False,
            "page_number": 2,
            "needs_review": False,
            "extraction_confidence": 0.99,
        },
        # Duplicate of 40001 -> dropped under deduplicate_policy="drop"
        {
            "RegisterType": "3",
            "Address": "40001",
            "Type": "U16",
            "Name": "Duplicate Status",
            "Factor": "1",
            "Unit": "",
            "Action": "4",
            "is_ocr": True,
            "page_number": 99,
            "needs_review": True,
        },
        {
            "RegisterType": "3",
            "Address": "40005",
            "Type": "F32",
            "Name": "Grid Power (W)",
            "Factor": "1",
            "Unit": "",
            "Action": "4",
            "is_ocr": True,
            "page_number": 5,
            "needs_review": True,
            "extraction_confidence": 0.81,
        },
    ]
    res = DefinitionCompiler().compile_rows(
        rows,
        CompileOptions(
            manufacturer="ProvMfg",
            model="P1",
            address_convention="modicon5",
            sort_registers=True,
            deduplicate_policy="drop",
            extract_units_from_name=True,
        ),
    )
    assert res.success is True
    assert res.ir_model is not None
    regs_by_name = {r.name: r for r in res.ir_model.registers}
    assert set(regs_by_name) == {"Device Status", "Grid Power", "Total Energy"}

    status_sf = regs_by_name["Device Status"].source_fact
    assert status_sf is not None
    assert status_sf.is_ocr is False
    assert status_sf.page_number == 2
    assert status_sf.raw_address == "40001"

    power_sf = regs_by_name["Grid Power"].source_fact
    assert power_sf is not None
    assert power_sf.is_ocr is True
    assert power_sf.page_number == 5
    assert power_sf.raw_address == "40005"

    energy_sf = regs_by_name["Total Energy"].source_fact
    assert energy_sf is not None
    assert energy_sf.is_ocr is True
    assert energy_sf.page_number == 9
    assert energy_sf.raw_address == "30020"
    assert energy_sf.raw_fc == "4"

    # Direct ir_from_csv_text alignment consumes matched source_rows by identity
    csv_text = (
        "Modbus;Inverter;DirectMfg;D1;;;;;;;\r\n"
        "1;3;10;U16;;Alpha;;1.000000;0.000000;V;4\r\n"
        "2;4;20;U16;;Beta;;1.000000;0.000000;A;4\r\n"
    )
    direct_sources = [
        {"RegisterType": "4", "Address": "20", "Name": "Beta", "is_ocr": True, "page_number": 12},
        {
            "RegisterType": "3",
            "Address": "10",
            "Name": "Dropped",
            "is_ocr": True,
            "page_number": 88,
        },
        {"RegisterType": "3", "Address": "10", "Name": "Alpha", "is_ocr": False, "page_number": 3},
    ]
    direct_ir = ir_from_csv_text(csv_text, source_rows=direct_sources)
    assert direct_ir.registers[0].name == "Alpha"
    assert direct_ir.registers[0].source_fact is not None
    assert direct_ir.registers[0].source_fact.page_number == 3
    assert direct_ir.registers[0].source_fact.is_ocr is False
    assert direct_ir.registers[1].name == "Beta"
    assert direct_ir.registers[1].source_fact is not None
    assert direct_ir.registers[1].source_fact.page_number == 12
    assert direct_ir.registers[1].source_fact.is_ocr is True


def test_core_ir_facade_reexports_public_and_split_modules() -> None:
    """Public IR import path stays stable after the ir.py module split."""
    import DefFileGenerator.core.ir as ir_facade
    from DefFileGenerator.core import (
        ir_adapters,
        ir_ingest,
        ir_models,
        ir_schema,
        ir_types,
        ir_webdyn,
    )

    for name in ir_facade.__all__:
        assert hasattr(ir_facade, name), name
    assert ir_facade.IRModel is ir_models.IRModel
    assert ir_facade.IRRegister is ir_models.IRRegister
    assert ir_facade.validate_ir_schema is ir_schema.validate_ir_schema
    assert ir_facade.ir_from_extracted_rows is ir_ingest.ir_from_extracted_rows
    assert ir_facade.ir_to_webdyn_rows is ir_webdyn.ir_to_webdyn_rows
    assert ir_facade.ir_from_canonical_model is ir_adapters.ir_from_canonical_model
    assert ir_facade.IR_SCHEMA_VERSION is ir_types.IR_SCHEMA_VERSION
    assert Path(ir_models.__file__).name == "ir_models.py"
    assert Path(ir_facade.__file__).name == "ir.py"
