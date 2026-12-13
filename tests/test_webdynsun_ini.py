#!/usr/bin/env python3
"""
Tests for WebdynSun Classic (.ini) conversion, validation, and FoxESS
<Manufacturer>/<Range>/ repository layout.
"""

from __future__ import annotations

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

    def test_verify_rejects_empty_lf_and_noncontiguous_tables(self) -> None:
        """Malformed hand-edited INI files must not certify as gateway-ready."""
        with tempfile.TemporaryDirectory() as tmp:
            bad = Path(tmp) / "strict_bad.ini"
            bad.write_bytes(
                b"Modbus_RequestsTables={\n"
                b"2;Req2;3;0;100;1;1;2;;\n"
                b"}\n"
                b"Modbus_VariablesTables={\n"
                b"2;2;Var;3;2;1;;;1;0;;4\n"
                b"}\n"
            )
            ok, issues = verify_webdynsun_ini(bad)

        self.assertFalse(ok)
        self.assertTrue(any("bare LF" in issue for issue in issues))
        self.assertTrue(any("contiguous" in issue for issue in issues))

    def test_convert_rejects_csv_with_no_classic_representable_rows(self) -> None:
        """A CSV containing only unsupported types must not produce an empty successful INI."""
        with tempfile.TemporaryDirectory() as tmp:
            source = Path(tmp) / "unsupported.csv"
            target = Path(tmp) / "unsupported.ini"
            source.write_text(
                "Modbus;Inverter;Vendor;Model;;;;;;;\r\n1;3;100;U64;;Energy;;;;;4\r\n",
                encoding="utf-8",
                newline="",
            )
            target.write_bytes(b"previous")
            with pytest.raises(ValueError, match="no WebdynSun-compatible registers"):
                convert_sunpm_csv_to_webdynsun_ini(source, target)
            self.assertEqual(target.read_bytes(), b"previous")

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
