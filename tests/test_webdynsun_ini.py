#!/usr/bin/env python3
"""
Tests for WebdynSun Classic (.ini) conversion, validation, and FoxESS
<Manufacturer>/<Range>/ repository layout.
"""

from __future__ import annotations

import json
import struct
import subprocess
import sys
import tempfile
import unittest
from pathlib import Path

import pytest

from DefFileGenerator.range_consolidator import is_legacy_range
from DefFileGenerator.webdynsun_ini import (
    convert_sunpm_csv_to_webdynsun_ini,
    render_webdynsun_ini_from_rows,
    verify_webdynsun_ini,
)


@pytest.mark.parametrize("kind", ["U64", "I64", "F64"])
@pytest.mark.parametrize("suffix", ["", "_W", "_B", "_WB"])
def test_classic_atomic_split_and_diagnostics(kind: str, suffix: str) -> None:
    from DefFileGenerator.webdynsun_ini import read_split_metadata, reassemble_split_value

    rows = [
        ["1", "3", "100", kind + suffix, "", "Energy", "", "0.001", "-40", "Wh", "1"],
        ["2", "3", "104", "U16", "", "Voltage", "", "1", "0", "V", "4"],
    ]
    events = []
    content, skipped = render_webdynsun_ini_from_rows(rows, split_64bit=True, diagnostics=events)
    assert not skipped
    assert "1;Req1;3;0;100;4;1;2;;" in content
    first, second = ("LO", "HI") if "W" in suffix else ("HI", "LO")
    assert f"1;1;Energy_{first};5;2;1;;;1;0;;4" in content
    assert f"2;1;Energy_{second};5;2;3;;;1;0;;4" in content
    assert "3;2;Voltage;3;2;1;;;1;0;V;4" in content
    event = next(evt for evt in events if evt["code"] == "SPLIT64")
    (metadata,) = read_split_metadata(content)
    assert metadata == event["split"]
    assert metadata["factor"] == "0.001" and metadata["offset"] == "-40"
    assert metadata["unit"] == "Wh" and metadata["type"] == kind + suffix
    assert not read_split_metadata(content.replace("1;Req1;3;0;100", "1;Req1;3;0;101"))
    assert not read_split_metadata(content.replace("Energy_LO;5;2", "Energy_LO;7;1"))
    assert not read_split_metadata("# SPLIT64 []\n# SPLIT64 invalid\n")
    raw = {"U64": 0xFEDCBA9876543210, "I64": -12345678901234567, "F64": -128.125}[kind]
    packed = struct.pack({"U64": ">Q", "I64": ">q", "F64": ">d"}[kind], raw)
    words = [packed[i : i + 2] for i in range(0, 8, 2)]
    if "B" in suffix:
        words = [word[::-1] for word in words]
    if "W" in suffix:
        words.reverse()
    wire = b"".join(words)
    values = {
        "Energy_" + first: int.from_bytes(wire[:4]),
        "Energy_" + second: int.from_bytes(wire[4:]),
    }
    assert reassemble_split_value(metadata, values) == raw
    with pytest.raises(ValueError):
        reassemble_split_value(metadata, {**values, "Energy_LO": True})


def test_classic_cli_rejects_bad_source_without_replacing_target(tmp_path: Path) -> None:
    source = tmp_path / "source.csv"
    target = tmp_path / "target.ini"
    header = "Modbus;Meter;Lab;Test;;;;;;;\r\n"
    source.write_bytes((header + "1;3;100;U64;;Energy;;1;0;Wh;4\r\n").encode())
    args = [sys.executable, "-m", "DefFileGenerator.webdynsun_ini", str(source), str(target)]
    result = subprocess.run(args, capture_output=True, text=True, timeout=20)
    assert result.returncode == 0, result.stderr
    assert json.loads(result.stdout)["diagnostics"][0]["code"] == "SPLIT64"
    original = target.read_bytes()
    assert verify_webdynsun_ini(target) == (True, [])
    with pytest.raises(ValueError, match="differ"):
        convert_sunpm_csv_to_webdynsun_ini(source, source)
    source.write_bytes((header + "1;3;65533;U64;;Energy;;1;0;Wh;4\r\n").encode())
    result = subprocess.run(args, capture_output=True, text=True, timeout=20)
    assert result.returncode == 1
    assert json.loads(result.stdout)["diagnostics"][0]["code"] == "SKIPPED"
    assert target.read_bytes() == original


def test_split_keeps_disabled_halves_and_avoids_existing_names() -> None:
    rows = [
        ["1", "3", "100", "U64", "", "Energy", "", "1", "0", "Wh", "0"],
        ["2", "3", "104", "U16", "", "Energy_HI", "", "1", "0", "V", "4"],
    ]
    text, skipped = render_webdynsun_ini_from_rows(rows, split_64bit=True)
    assert not skipped
    assert "1;1;Energy_1_HI;5;2;1;;;1;0;;0" in text
    assert "2;1;Energy_1_LO;5;2;3;;;1;0;;0" in text


@pytest.mark.parametrize(
    ("old", "bad"),
    [
        (";;\r\n", ";\r\n"),
        (";V;4", ";V;4;"),
        (";V;4", ";V;4\r\n1;1;Other;3;2;1;;;1;0;V;4"),
        (";3;0;100", ";3;16;100"),
        (";3;2;1;", ";5;2;1;"),
        (";;;1;0;", ";;;NaN;0;"),
        ("}\r\n", "\r\n"),
        ("\r\n", "\n"),
    ],
)
def test_classic_verify_refuses_malformed_tables(tmp_path: Path, old: str, bad: str) -> None:
    text, _ = render_webdynsun_ini_from_rows(
        [["1", "3", "100", "U16", "", "Voltage", "", "1", "0", "V", "4"]]
    )
    path = tmp_path / "bad.ini"
    path.write_bytes(text.replace(old, bad, 1).encode())
    valid, issues = verify_webdynsun_ini(path)
    assert not valid and issues


@pytest.mark.parametrize(
    ("address", "dtype"),
    [
        ("100_-1", "STRING"),
        ("100_3", "RAW"),
        ("100_15_2", "BITS"),
        ("100_f", "STRING"),
        ("100_1", "U16"),
        ("65533", "F64"),
        ("100", "STR" + "1" * 5000),
    ],
)
def test_invalid_classic_rows_produce_diagnostics(address: str, dtype: str) -> None:
    diagnostics = []
    _, skipped = render_webdynsun_ini_from_rows(
        [["1", "3", address, dtype, "", "Example", "", "1", "0", "", "4"]],
        split_64bit=True,
        diagnostics=diagnostics,
    )
    assert len(skipped) == 1
    assert diagnostics[0]["code"] == "SKIPPED" and diagnostics[0]["line"] == 2


def test_classic_conversion_preserves_scale_and_offset_precision() -> None:
    rows = [["1", "3", "100", "U16", "", "Power", "", "0.123456789", "9007199254740993", "W", "4"]]
    content, skipped = render_webdynsun_ini_from_rows(rows)
    assert skipped == []
    assert ";0.123456789;9007199254740993;W;4" in content


@pytest.mark.parametrize("scale", ["NaN", "1e999", "1e-999", "bad"])
def test_classic_conversion_preserves_existing_ini_on_invalid_scale(
    tmp_path: Path, scale: str
) -> None:
    source = tmp_path / "source.csv"
    target = tmp_path / "target.ini"
    source.write_text(
        "Modbus;Inverter;Vendor;Model;;;;;;;\n"
        "1;3;100;U16;;Valid;;1;0;W;4\n"
        f"2;3;101;U16;;Invalid;;{scale};0;W;4\n",
        encoding="utf-8",
    )
    target.write_bytes(b"previous")
    with pytest.raises(ValueError, match="Row 2: invalid WebdynSun scaling coefficient"):
        convert_sunpm_csv_to_webdynsun_ini(source, target)
    assert target.read_bytes() == b"previous"


@pytest.mark.parametrize(
    ("old", "new"),
    [
        ("Modbus", "Other"),
        (";;;;;;;", ";;unexpected;;;;;"),
        ("1;3;0", "2;3;0"),
        (";V;4", ";V;999"),
        ("Value;;", "Value;CMD_ON;"),
    ],
)
def test_classic_conversion_rejects_malformed_source_fields(tmp_path: Path, old, new) -> None:
    source = tmp_path / "source.csv"
    target = tmp_path / "target.ini"
    content = "Modbus;Meter;Lab;Device;;;;;;;\r\n1;3;0;U16;;Value;;1;0;V;4\r\n"
    source.write_bytes(content.replace(old, new).encode())
    target.write_bytes(b"previous")
    with pytest.raises(ValueError):
        convert_sunpm_csv_to_webdynsun_ini(source, target)
    assert target.read_bytes() == b"previous"


def test_classic_conversion_preserves_existing_ini_on_header_only_input(tmp_path: Path) -> None:
    source = tmp_path / "source.csv"
    target = tmp_path / "target.ini"
    source.write_text("Modbus;Inverter;Vendor;Model;;;;;;;\n", encoding="utf-8")
    target.write_bytes(b"previous")
    with pytest.raises(ValueError, match="contains no registers"):
        convert_sunpm_csv_to_webdynsun_ini(source, target)
    assert target.read_bytes() == b"previous"


REPO_ROOT = Path(__file__).resolve().parent.parent
PROD_DIR = REPO_ROOT / "production"


class TestWebdynSunIni(unittest.TestCase):
    """Validates WebdynSun .ini generation and FoxESS dual-target layout."""

    def test_types_signedness_and_varposition_mapping(self) -> None:
        """Verify U16/I32/F32_W/STRING mapping, signedness, and 1-based varPosition."""
        rows = [
            ["1", "3", "39000", "U16", "", "Model ID", "MODEL", "1.000000", "0.000000", "", "4"],
            [
                "2",
                "3",
                "39001",
                "I32",
                "",
                "Rated Power",
                "P_NOM",
                "0.001000",
                "0.000000",
                "kW",
                "4",
            ],
            ["3", "3", "39003", "F32_W", "", "Freq", "FREQ", "1.000000", "0.000000", "Hz", "9"],
            [
                "4",
                "3",
                "46001",
                "U16",
                "",
                "Power Limit",
                "CMD_PLIM",
                "1.000000",
                "0.000000",
                "%",
                "1",
            ],
            [
                "5",
                "3",
                "30000_32",
                "STRING",
                "",
                "Serial Number",
                "SERIAL",
                "1.000000",
                "0.000000",
                "",
                "4",
            ],
        ]
        ini_text, skipped = render_webdynsun_ini_from_rows(rows)
        self.assertEqual(skipped, [])
        self.assertIn("Modbus_RequestsTables={", ini_text)
        self.assertIn("Modbus_VariablesTables={", ini_text)
        # U16 (addr 39000) pos 1, I32 (addr 39001) pos 2, F32_W (addr 39003) pos 4, alarm 9 -> 8
        self.assertIn("1;1;Model ID;3;2;1;;;1;0;;4", ini_text)
        self.assertIn("2;1;Rated Power;5;1;2;;;0.001;0;kW;4", ini_text)
        self.assertIn("3;1;Freq;8;1;4;;;1;0;Hz;8", ini_text)
        # Writable register gets write FC 6 and enableWriting=1
        self.assertIn(";3;6;46001;1;1;1;;", ini_text)
        self.assertIn(";Power Limit;3;2;1;;;1;0;%;1", ini_text)
        # String uses varType 9 and 16 registers
        self.assertIn(";3;0;30000;16;1;2;;", ini_text)
        self.assertIn(";Serial Number;9;2;1;;;1;0;;4", ini_text)

    def test_contiguous_coils_and_discrete_inputs_use_packet_positions(self) -> None:
        rows = [
            ["1", "1", "10_0_1", "BITS", "", "Coil A", "", "1", "0", "", "4"],
            ["2", "1", "11_0_1", "BITS", "", "Coil B", "", "1", "0", "", "4"],
            ["3", "2", "50_0_1", "BITS", "", "Input A", "", "1", "0", "", "8"],
            ["4", "2", "51_0_1", "BITS", "", "Input B", "", "1", "0", "", "8"],
        ]

        ini_text, skipped = render_webdynsun_ini_from_rows(rows)

        self.assertEqual(skipped, [])
        self.assertIn("1;Req1;1;0;10;2;1;2;;", ini_text)
        self.assertIn("2;Req2;2;0;50;2;1;2;;", ini_text)
        self.assertIn("1;1;Coil A;1;2;1;;;1;0;;4", ini_text)
        self.assertIn("2;1;Coil B;1;2;2;;;1;0;;4", ini_text)
        self.assertIn("3;2;Input A;1;2;1;;;1;0;;8", ini_text)
        self.assertIn("4;2;Input B;1;2;2;;;1;0;;8", ini_text)

    def test_descending_requests_do_not_read_undocumented_gaps(self) -> None:
        rows = [
            ["1", "3", "104", "U16", "", "Voltage", "", "1", "0", "V", "4"],
            ["2", "3", "102", "U16", "", "Current", "", "1", "0", "A", "4"],
            ["3", "3", "100", "U32", "", "Energy", "", "1", "0", "Wh", "4"],
        ]

        ini_text, skipped = render_webdynsun_ini_from_rows(rows)

        self.assertEqual(skipped, [])
        self.assertIn("1;Req1;3;0;104;1;1;2;;", ini_text)
        self.assertIn("2;Req2;3;0;100;3;1;2;;", ini_text)
        self.assertIn("2;2;Current;3;2;3;;;1;0;A;4", ini_text)
        self.assertIn("3;2;Energy;5;2;1;;;1;0;Wh;4", ini_text)

    def test_export_rejects_spans_outside_the_target_request_bounds(self) -> None:
        rows = [
            ["1", "3", "65535", "U32", "", "Overrun", "", "1", "0", "", "4"],
            ["2", "3", "200_251", "STRING", "", "Too long", "", "1", "0", "", "4"],
            ["3", "3", "65534", "U32", "", "Last pair", "", "1", "0", "", "4"],
            ["4", "3", "300_250", "STRING", "", "Longest", "", "1", "0", "", "4"],
            ["5", "3", "500_128", "STRING", "", "Legacy width", "", "1", "0", "", "4"],
        ]

        ini_text, skipped = render_webdynsun_ini_from_rows(rows)

        self.assertEqual(len(skipped), 2)
        self.assertIn("Overrun", skipped[0])
        self.assertIn("Too long", skipped[1])
        self.assertIn("1;Req1;3;0;65534;2;1;2;;", ini_text)
        self.assertIn("2;Req2;3;0;300;125;1;2;;", ini_text)
        self.assertIn("3;Req3;3;0;500;64;1;2;;", ini_text)

    def test_verify_rejects_request_spanning_past_end_of_address_space(self) -> None:
        with tempfile.TemporaryDirectory() as tmp:
            ini_path = Path(tmp) / "overrun.ini"
            ini_path.write_text(
                "Modbus_RequestsTables={\n1;Req1;3;0;65535;2;1;2;;\n}\n"
                "Modbus_VariablesTables={\n1;1;Var;5;2;1;;;1;0;;4\n}\n",
                encoding="utf-8",
            )

            ok, issues = verify_webdynsun_ini(ini_path)

        self.assertFalse(ok)
        self.assertTrue(any("address space" in issue for issue in issues))

    def test_64bit_not_silently_truncated(self) -> None:
        """Verify U64/I64/F64 are explicitly documented as skipped rather than truncated."""
        rows = [
            [
                "1",
                "3",
                "100",
                "U64",
                "",
                "Total Energy 64",
                "E_TOT",
                "1.000000",
                "0.000000",
                "kWh",
                "4",
            ],
        ]
        ini_text, skipped = render_webdynsun_ini_from_rows(rows)
        self.assertEqual(len(skipped), 1)
        self.assertIn(
            "# NOTE: Skipped unsupported WebdynSun type/address: Total Energy 64", ini_text
        )

    def test_verify_rejects_bad_ini(self) -> None:
        """Verify validator catches malformed varType, out-of-range registers, and BOM."""
        with tempfile.TemporaryDirectory() as tmp:
            bad = Path(tmp) / "bad.ini"
            bad.write_bytes(
                b"\xef\xbb\xbfModbus_RequestsTables={\n1;Req1;3;0;70000;32;1;2;;\n}\n"
                b"Modbus_VariablesTables={\n1;99;Var;99;2;0;;;1;0;;4\n}\n"
            )
            ok, issues = verify_webdynsun_ini(bad)
            self.assertFalse(ok)
            self.assertGreaterEqual(len(issues), 4)

    def test_convert_csv_to_ini_roundtrip(self) -> None:
        """Verify atomic CSV -> INI export passes verify_webdynsun_ini with CRLF and no BOM."""
        with tempfile.TemporaryDirectory() as tmp:
            csv_p = Path(tmp) / "INV_Demo_Test.csv"
            ini_p = Path(tmp) / "INV_Demo_Test.ini"
            csv_p.write_text(
                "Modbus;Inverter;Demo;Test;;;;;;;\r\n"
                "1;3;100;U16;;Voltage;U_AC_1;0.100000;0.000000;V;4\r\n",
                encoding="utf-8",
                newline="",
            )
            ok_conv, skipped = convert_sunpm_csv_to_webdynsun_ini(csv_p, ini_p)
            self.assertTrue(ok_conv)
            self.assertEqual(skipped, [])
            ok_val, issues = verify_webdynsun_ini(ini_p)
            self.assertTrue(ok_val, issues)
            raw = ini_p.read_bytes()
            self.assertFalse(raw.startswith(b"\xef\xbb\xbf"))
            self.assertIn(b"\r\n", raw)

    def test_foxess_ranges_dual_format_and_sources(self) -> None:
        """Verify every FoxESS range has WebdynSunPM/, WebdynSun/, and sources/."""
        fox_root = PROD_DIR / "FoxESS"
        self.assertTrue(fox_root.is_dir())
        expected_ranges = {
            "Battery_HV_ECS_EP_Mira",
            "Commercial_V1_05",
            "G_MAX",
            "H1_G1_AC1",
            "H1_G2_P1",
            "H3",
            "P3_H3_Pro",
            "P3_H3_Smart_Common",
            "R_Series",
            "R_V_H3plus_GmaxPlus",
        }
        actual_ranges = {d.name for d in fox_root.iterdir() if d.is_dir()}
        historical = {name for name in actual_ranges if is_legacy_range(fox_root / name)}
        self.assertEqual(historical, set())
        self.assertEqual(expected_ranges, actual_ranges)
        for rng in actual_ranges:
            rng_dir = fox_root / rng
            wpm_dir = rng_dir / "WebdynSunPM"
            wsun_dir = rng_dir / "WebdynSun"
            self.assertTrue(wpm_dir.is_dir(), f"Missing WebdynSunPM/ in FoxESS/{rng}")
            self.assertTrue(wsun_dir.is_dir(), f"Missing WebdynSun/ in FoxESS/{rng}")
            self.assertTrue(
                (rng_dir / "VERSIONS.json").is_file(), f"Missing VERSIONS.json in FoxESS/{rng}"
            )
            # Zero loose CSV/INI directly in range root
            self.assertEqual(list(rng_dir.glob("*.csv")), [], f"Loose CSV at FoxESS/{rng} root")
            self.assertEqual(list(rng_dir.glob("*.ini")), [], f"Loose INI at FoxESS/{rng} root")
            csvs = list(wpm_dir.glob("*.csv"))
            inis = list(wsun_dir.glob("*.ini"))
            self.assertEqual(
                len(csvs), 1, f"Expected single deduplicated CSV in FoxESS/{rng}/WebdynSunPM"
            )
            self.assertEqual(
                len(inis), 1, f"Expected single deduplicated INI in FoxESS/{rng}/WebdynSun"
            )
            self.assertGreater(len(csvs), 0, f"No CSVs in FoxESS/{rng}/WebdynSunPM")
            for c in csvs:
                ini = wsun_dir / c.with_suffix(".ini").name
                self.assertTrue(ini.is_file(), f"Missing .ini for {c} in WebdynSun/")
                ok, issues = verify_webdynsun_ini(ini)
                self.assertTrue(ok, f"{ini}: {issues}")

    def test_all_roots_enforce_webdynsun_subfolders(self) -> None:
        """Every manufacturer/range across production/ places files inside WebdynSunPM/ and WebdynSun/."""
        for root_name in ("production",):
            root_dir = REPO_ROOT / root_name
            if not root_dir.exists():
                continue
            csvs = [
                p
                for p in root_dir.rglob("*.csv")
                if "sources" not in p.parts and p.parent.name == "WebdynSunPM"
            ]
            inis = [
                p
                for p in root_dir.rglob("*.ini")
                if "sources" not in p.parts and p.parent.name == "WebdynSun"
            ]
            self.assertGreater(len(csvs), 0, f"No CSVs found in {root_name}")
            for c in csvs:
                self.assertEqual(c.parent.name, "WebdynSunPM", f"{c} is not inside WebdynSunPM/")
                rng_dir = c.parent.parent
                self.assertTrue(
                    (rng_dir / "WebdynSun" / c.with_suffix(".ini").name).is_file(),
                    f"Missing WebdynSun INI for {c}",
                )
                self.assertTrue(
                    (rng_dir / "VERSIONS.json").is_file(),
                    f"Missing VERSIONS.json alongside {c}",
                )
            for ini in inis:
                self.assertEqual(ini.parent.name, "WebdynSun", f"{ini} is not inside WebdynSun/")

    def test_render_ini_sanitizes_unicode_line_separators_and_c1_controls(self) -> None:
        from tempfile import TemporaryDirectory

        from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows

        rows = [
            [
                "1",
                "3",
                "30001",
                "U16",
                "",
                "Tension\x85nom\u2028seuil\u2029min\x0bL1\x0c",
                "U_AC_1",
                "0.100000",
                "0.000000",
                "V",
                "4",
            ]
        ]
        content, skipped = render_webdynsun_ini_from_rows(rows)
        self.assertEqual(skipped, [])
        with TemporaryDirectory() as tmp:
            ini_path = Path(tmp) / "test.ini"
            ini_path.write_text(content, encoding="utf-8", newline="")
            ok, issues = verify_webdynsun_ini(ini_path)
            self.assertTrue(ok, issues)


if __name__ == "__main__":
    unittest.main()


@pytest.mark.parametrize(
    ("address", "dtype"), [("0_1", "U8"), ("0_1_2", "BITS"), ("0", "U32_B"), ("0", "U32_W")]
)
def test_complete_classic_export_rejects_unrepresentable_layouts(address, dtype):
    _, skipped = render_webdynsun_ini_from_rows(
        [["1", "3", address, dtype, "", "Reading", "", "1", "0", "", "4"]], split_64bit=True
    )
    assert len(skipped) == 1


def test_classic_rejects_source_alias_to_implicit_ledger(tmp_path):
    source = tmp_path / "input.csv"
    source.write_bytes(b"Modbus;Meter;A;B;;;;;;;\r\n1;3;0;U16;;Label;;1;0;;4\r\n")
    (tmp_path / "VERSIONS.json").hardlink_to(source)
    target = tmp_path / "WebdynSun" / "MET_A_B.ini"
    target.parent.mkdir()
    target.write_bytes(b"previous")
    with pytest.raises(ValueError, match="source"):
        convert_sunpm_csv_to_webdynsun_ini(source, target)
    assert target.read_bytes() == b"previous"


def test_writable_width_bounds_enforced_in_both_modes(tmp_path):
    # FC 3 writable string > 123 registers (248 bytes = 124 regs) must be skipped/rejected
    rows_bad_fc3 = [
        ["1", "3", "100_248", "STRING", "", "LongWrite", "", "1", "0", "", "1"],
        ["2", "3", "400", "U16", "", "ValidRead", "", "1", "0", "V", "4"],
    ]
    ini_text, skipped = render_webdynsun_ini_from_rows(rows_bad_fc3, split_64bit=False)
    assert len(skipped) == 1
    assert "LongWrite" in skipped[0]
    p = tmp_path / "fc3_width.ini"
    p.write_text(ini_text, encoding="utf-8", newline="")
    ok, issues = verify_webdynsun_ini(p)
    assert ok, issues

    csv_fc3 = tmp_path / "fc3_width.csv"
    csv_fc3.write_text(
        "Modbus;Inverter;Vendor;Model;;;;;;;\r\n1;3;100_248;STRING;;LongWrite;;1;0;;1\r\n",
        encoding="utf-8",
        newline="",
    )
    with pytest.raises(ValueError, match="incomplete"):
        convert_sunpm_csv_to_webdynsun_ini(csv_fc3, tmp_path / "out_fc3.ini", split_64bit=True)

    # FC 3 writable string == 123 registers (246 bytes) is valid
    rows_ok_fc3 = [["1", "3", "100_246", "STRING", "", "MaxWrite", "", "1", "0", "", "1"]]
    ini_ok, skipped_ok = render_webdynsun_ini_from_rows(rows_ok_fc3, split_64bit=False)
    assert skipped_ok == []
    p_ok = tmp_path / "fc3_ok.ini"
    p_ok.write_text(ini_ok, encoding="utf-8", newline="")
    assert verify_webdynsun_ini(p_ok)[0] is True

    # Writable FC 1 with reg_count > 1 must be skipped/rejected
    rows_bad_fc1 = [
        ["1", "1", "10_4", "STRING", "", "CoilStr", "", "1", "0", "", "1"],
        ["2", "1", "20_0_1", "BITS", "", "ValidCoil", "", "1", "0", "", "1"],
    ]
    ini_fc1, skipped_fc1 = render_webdynsun_ini_from_rows(rows_bad_fc1, split_64bit=False)
    assert len(skipped_fc1) == 1
    assert "CoilStr" in skipped_fc1[0]
    p_fc1 = tmp_path / "fc1_ok.ini"
    p_fc1.write_text(ini_fc1, encoding="utf-8", newline="")
    assert verify_webdynsun_ini(p_fc1)[0] is True


def test_fc1_fc2_bits_with_nonzero_offset_advance_address_and_enforce_bounds(tmp_path):
    rows = [
        ["1", "1", "10_2_1", "BITS", "", "CoilOffset", "", "1", "0", "", "1"],
        ["2", "2", "20_3_1", "BITS", "", "DiscOffset", "", "1", "0", "", "4"],
        ["3", "1", "65535_1_1", "BITS", "", "Over65535", "", "1", "0", "", "4"],
    ]
    ini_text, skipped = render_webdynsun_ini_from_rows(rows, split_64bit=False)
    assert len(skipped) == 1
    assert "Over65535" in skipped[0]
    assert "1;Req1;1;5;12;1;1;1;;" in ini_text
    assert "2;Req2;2;0;23;1;1;2;;" in ini_text
    assert "1;1;CoilOffset;1;2;1;;;1;0;;1" in ini_text
    assert "2;2;DiscOffset;1;2;1;;;1;0;;4" in ini_text

    p = tmp_path / "bits_offset.ini"
    p.write_text(ini_text, encoding="utf-8", newline="")
    ok, issues = verify_webdynsun_ini(p)
    assert ok, issues


def test_default_mode_retains_fc3_fc4_bits_u8_and_endianness(tmp_path):
    rows = [
        ["1", "3", "100_3_2", "BITS", "", "StatusBits", "", "1", "0", "", "4"],
        ["2", "4", "200_1", "U8", "", "ByteHi", "", "1", "0", "", "4"],
        ["3", "3", "300", "U32_WB", "", "WordByteSwap", "", "1", "0", "", "4"],
    ]
    ini_text, skipped = render_webdynsun_ini_from_rows(rows, split_64bit=False)
    assert skipped == []
    p = tmp_path / "compat.ini"
    p.write_text(ini_text, encoding="utf-8", newline="")
    ok, issues = verify_webdynsun_ini(p)
    assert ok, issues


def test_read_split_metadata_rejects_duplicate_split64_entries():
    from DefFileGenerator.webdynsun_ini import read_split_metadata

    note1 = (
        '# SPLIT64 {"index":"1","type":"U64","name":"Energy","high":"Energy_HI","low":"Energy_LO",'
        '"factor":"1","offset":"0","request":"1","fc":"3","address":100,"action":"4","unit":"Wh"}'
    )
    note2 = (
        '# SPLIT64 {"index":"2","type":"U64","name":"Energy","high":"Energy_HI","low":"Energy_LO",'
        '"factor":"1","offset":"0","request":"1","fc":"3","address":100,"action":"4","unit":"Wh"}'
    )
    ini_text = "\r\n".join(
        [
            note1,
            note2,
            "Modbus_RequestsTables={",
            "1;Req1;3;0;100;4;1;2;0;0",
            "}",
            "Modbus_VariablesTables={",
            "1;1;Energy_HI;5;2;1;;;1;0;;4",
            "2;1;Energy_LO;5;2;3;;;1;0;;4",
            "}",
        ]
    )
    parsed = read_split_metadata(ini_text)
    assert len(parsed) == 1
    assert parsed[0]["index"] == "1"


def test_split_64bit_disambiguates_duplicate_register_names(tmp_path):
    from DefFileGenerator.webdynsun_ini import (
        convert_sunpm_csv_to_webdynsun_ini,
        read_split_metadata,
        verify_webdynsun_ini,
    )

    src = tmp_path / "dup64.csv"
    dst = tmp_path / "dup64.ini"
    src.write_bytes(
        b"Modbus;Inverter;Lab;Model;;;;;;;\r\n"
        b"1;3;100;U64;;Energy;E_TOT;1;0;Wh;4\r\n"
        b"2;3;104;U64;;Energy;;1;0;Wh;4\r\n"
    )
    ok, skipped = convert_sunpm_csv_to_webdynsun_ini(src, dst, split_64bit=True)
    assert ok and not skipped
    valid, issues = verify_webdynsun_ini(dst)
    assert valid, issues
    meta = read_split_metadata(dst.read_text(encoding="utf-8"))
    assert [m["name"] for m in meta] == ["Energy", "Energy_2"]
    assert [m["high"] for m in meta] == ["Energy_HI", "Energy_2_HI"]


def test_ini_optimizer_coalesces_gapped_and_unsorted_registers(tmp_path):
    import pytest

    from DefFileGenerator.webdynsun_ini import (
        analyze_webdynsun_ini,
        convert_sunpm_csv_to_webdynsun_ini,
        render_webdynsun_ini_from_rows,
        verify_webdynsun_ini,
    )

    src = tmp_path / "sparse.csv"
    src.write_bytes(
        b"Modbus;Inverter;Lab;OptModel;;;;;;;\r\n"
        b"1;3;105;U16;;Temp;;0.1;0;degC;4\r\n"
        b"2;3;100;U16;;Voltage;;0.1;0;V;4\r\n"
        b"3;3;102;U16;;Current;;0.01;0;A;4\r\n"
        b"4;3;101;U16;;Freq;;0.01;0;Hz;4\r\n"
        b"5;3;200;U16;;Setpoint;CMD_PLIM;1;0;%;1\r\n"
    )
    unopt_ini = tmp_path / "unopt.ini"
    opt_ini = tmp_path / "opt.ini"
    unopt_stats: dict[str, object] = {}
    opt_stats: dict[str, object] = {}

    convert_sunpm_csv_to_webdynsun_ini(src, unopt_ini, optimize=False, stats=unopt_stats)
    convert_sunpm_csv_to_webdynsun_ini(src, opt_ini, optimize=True, stats=opt_stats)

    assert unopt_stats["request_count"] == 4
    assert opt_stats["request_count"] == 2  # 1 coalesced read req (100..105) + 1 write req (200)
    assert opt_stats["read_requests"] == 1
    assert opt_stats["write_requests"] == 1
    assert opt_stats["total_words_polled"] == 7
    assert opt_stats["used_words"] == 5
    assert opt_stats["packing_efficiency_pct"] == pytest.approx(71.4, abs=0.1)

    valid, issues = verify_webdynsun_ini(opt_ini)
    assert valid, issues
    assert analyze_webdynsun_ini(opt_ini.read_text(encoding="utf-8")) == opt_stats

    with pytest.raises(ValueError, match="max_gap"):
        render_webdynsun_ini_from_rows([], max_gap=-1)
    with pytest.raises(ValueError, match="max_read_regs"):
        render_webdynsun_ini_from_rows([], max_read_regs=126)


def test_split_names_avoid_physical_variables_and_reserved_suffixes(tmp_path):
    from DefFileGenerator.webdynsun_ini import read_split_metadata

    rows = [
        ["1", "3", "100", "U64", "", "Energy", "", "1", "0", "Wh", "4"],
        ["2", "3", "104", "U16", "", "Energy", "", "1", "0", "Wh", "4"],
        ["3", "3", "105", "U16", "", "Energy_1_HI", "", "1", "0", "Wh", "4"],
    ]
    content, skipped = render_webdynsun_ini_from_rows(rows, split_64bit=True)
    assert not skipped
    (pair,) = read_split_metadata(content)
    assert pair["name"] != "Energy"
    assert pair["high"] != "Energy_1_HI"
    path = tmp_path / "pairs.ini"
    path.write_bytes(content.encode())
    assert verify_webdynsun_ini(path) == (True, [])


@pytest.mark.parametrize("key", ["factor", "offset"])
def test_split_metadata_rejects_whitespace_coefficients(key):
    from DefFileGenerator.webdynsun_ini import read_split_metadata

    rows = [["1", "3", "100", "U64", "", "Energy", "", "1", "1", "Wh", "4"]]
    content, _ = render_webdynsun_ini_from_rows(rows, split_64bit=True)
    corrupted = content.replace(f'"{key}":"1"', f'"{key}":" "')
    assert not read_split_metadata(corrupted)


def test_classic_cdab_matches_ee210_manual() -> None:
    from DefFileGenerator.webdynsun_ini import render_webdynsun_ini_from_rows

    row = "1;3;25;F32;CDAB;Temperature;TEMP_AMB;1;0;degC;0".split(";")
    text, skipped = render_webdynsun_ini_from_rows([row])
    assert not skipped
    assert "1;1;Temperature;8;1;1;" in text
    # EE210 user manual, page 18, tables 6-8.
    wire = bytes.fromhex("29 00 41 C2")
    assert struct.unpack(">f", wire[2:] + wire[:2])[0] == pytest.approx(24.270019)


def test_dynamic_scale_is_diagnosed_in_legacy_and_blocks_complete_conversion(tmp_path):
    rows = [
        ["1", "3", "100", "U16", "A_SF", "Voltage", "", "1", "0", "V", "4"],
        ["2", "3", "101", "I16", "", "A_SF", "", "1", "0", "", "4"],
    ]
    events = []
    content, skipped = render_webdynsun_ini_from_rows(rows, diagnostics=events)
    assert not skipped
    assert "1;1;Voltage;3;2;1;;;1;0;V;4" in content
    warning = next(event for event in events if event["code"] == "INI_UNSUPPORTED_INFO4")
    assert warning["severity"] == "WARNING" and warning["line"] == 2
    assert "A_SF" in warning["message"]
    source, target = tmp_path / "input.csv", tmp_path / "out.ini"
    source.write_bytes(
        ("Modbus;Meter;Lab;Model;;;;;;;\r\n" + "".join(";".join(r) + "\r\n" for r in rows)).encode()
    )
    target.write_bytes(b"previous")
    with pytest.raises(ValueError, match="incomplete"):
        convert_sunpm_csv_to_webdynsun_ini(source, target, split_64bit=True)
    assert target.read_bytes() == b"previous"


@pytest.mark.parametrize(
    ("order", "suffix"), [("ABCD", ""), ("CDAB", "_W"), ("BADC", "_B"), ("DCBA", "_WB")]
)
def test_split_info4_and_info3_orders_are_equivalent(order, suffix):
    row = ["1", "4", "65532", "I64", order, "Energy", "", "0.001", "-40", "Wh", "4"]
    expected = [*row[:3], "I64" + suffix, "", *row[5:]]
    content, skipped = render_webdynsun_ini_from_rows([row], split_64bit=True)
    assert not skipped
    assert (content, skipped) == render_webdynsun_ini_from_rows([expected], split_64bit=True)


@pytest.mark.parametrize(
    ("dtype", "order"), [("U64_B", "CDAB"), ("F32_W", "ABCD"), ("U32", "BADC"), ("F32", "DCBA")]
)
def test_incompatible_info4_orders_never_silently_change_measurements(dtype, order):
    row = ["1", "3", "1", dtype, order, "Energy", "", "1", "0", "", "4"]
    for strict in (False, True):
        content, skipped = render_webdynsun_ini_from_rows([row], split_64bit=strict)
        assert len(skipped) == 1 and "Info4" in skipped[0]
        assert "1;Req1;" not in content


@pytest.mark.parametrize("dtype", ["F32", "F32_W"])
def test_cdab_info4_preserves_classic_word_swap_once(dtype):
    row = ["1", "3", "25", dtype, "CDAB", "Temperature", "", "1", "0", "degC", "0"]
    events = []
    content, skipped = render_webdynsun_ini_from_rows([row], diagnostics=events)
    assert not skipped and all(e["code"] == "CONVERTED" for e in events)
    assert "1;1;Temperature;8;1;1;;;1;0;degC;0" in content
