import csv
import logging
import os
import tempfile
import unittest
from unittest.mock import MagicMock, patch

import pytest

from DefFileGenerator.def_gen import Generator, GeneratorConfig, run_generator


@pytest.mark.parametrize("unit", ["% VRef", "%/min", "%/s"])
def test_percent_units_survive_rebuild_without_relaxing_formula_guards(unit):
    import io

    def render(value):
        stream = io.StringIO(newline="")
        row = dict(
            Info1="4",
            Info2="0",
            Info3="U16",
            Info4="",
            Name=value,
            Tag="",
            CoefA="1",
            CoefB="0",
            Unit=value,
            Action="4",
        )
        assert Generator.write_output_csv(stream, [row])
        return list(csv.reader(io.StringIO(stream.getvalue()), delimiter=";"))[1]

    assert render(unit)[9] == unit
    assert render(unit)[5] == "'" + unit
    assert render(unit + "=1")[9] == "'" + unit + "=1"


def test_generation_records_diagnostics_and_filters_placeholders(tmp_path):
    rows = [
        {"Name": "Reserved 12", "Address": 100, "Type": "U32"},
        {"Name": "Reserve power", "Address": 1, "Type": "IEEE754", "Action": "R"},
        {"Name": "Dummy", "Address": 4, "Type": "U16"},
        {"Name": "Gap", "Address": 5, "Type": "pad"},
        {"Address": 0},
        {"Name": "Invalid", "Address": 65535, "Type": "U32"},
        {"Name": "Unsupported", "Address": 2, "Type": "garbage"},
        {"Name": "Pad", "Address": 3, "Type": "U16"},
    ]
    events = []
    path = tmp_path / "definition.csv"
    assert run_generator(GeneratorConfig(output=str(path), diagnostics=events), rows)
    with path.open(encoding="utf-8") as stream:
        _, reserve, zero = csv.reader(stream, delimiter=";")
    assert reserve[5] == "Reserve power" and reserve[3] == "F32"
    assert zero[2] == "0"
    assert {(e["line"], e["code"]) for e in events} >= {
        (2, "RESERVED"),
        (3, "NORMALIZED"),
        (4, "RESERVED"),
        (5, "RESERVED"),
        (6, "NORMALIZED"),
        (7, "INVALID_ADDRESS"),
        (8, "INVALID_TYPE"),
        (9, "RESERVED"),
    }


def test_generation_keeps_diagnostics_for_duplicate_names_and_addresses():
    events = []
    rows = [{"Address": 100, "Type": "U32", "Name": "Énergie", "Tag": "1;invalid"}] * 3
    result = list(Generator(diagnostics=events).process_rows(rows))
    assert len({row["Tag"] for row in result}) == 3
    for row in result:
        assert row["Tag"].isidentifier() and row["Tag"].isascii()
    assert [event["line"] for event in events if event["code"] == "ADDRESS_OVERLAP"] == [3, 4]
    assert [event["line"] for event in events if event["code"] == "DUPLICATE_NAME"] == [3, 4]


def test_overlap_retains_one_witness_per_conflicting_row():
    usage, warned = {}, set()
    gen = Generator()
    for i in range(500):
        assert gen._check_address_overlap(
            "3", "100", "U32", "Value", i, usage, warned, log_warnings=False
        ) == (i > 0)
    assert len(warned) == 499
    assert gen._check_address_overlap(
        "3", "101", "U16", "Next", 501, usage, warned, log_warnings=False
    )


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("Factor", "nan"),
        ("Offset", float("inf")),
        ("ScaleFactor", 1.25),
        ("ScaleFactor", "1e-9999"),
        ("Factor", "1/0"),
        ("Factor", "1e-9999"),
        ("Factor", True),
        ("Type", "STR" + "1" * 5000),
    ],
)
def test_malformed_scaling_and_extreme_lengths_never_authorize_output(tmp_path, field, value):
    path = tmp_path / "definition.csv"
    path.write_bytes(b"previous")
    events = []
    assert not run_generator(
        GeneratorConfig(output=str(path), strict_validation=True, diagnostics=events),
        [{"Name": "Value", "Address": 0, "Type": "U16", field: value}],
    )
    assert events and events[0]["code"] in {"INVALID_SCALING", "INVALID_TYPE"}
    assert path.read_bytes() == b"previous"


@pytest.mark.parametrize(
    ("raw", "expected"),
    [
        ("0,001", "0.001000"),
        ("-0,125", "-0.125000"),
        ("+0,010", "0.010000"),
        ("1,000", "1000.000000"),
        ("1.234,56", "1234.560000"),
        ("1,234.56", "1234.560000"),
    ],
)
def test_decimal_comma_scaling_preserves_fractional_units(raw, expected):
    row = {"Address": 0, "Type": "U16", "Factor": raw, "Offset": raw}
    (processed,) = Generator(strict=True).process_rows([row])
    assert processed["CoefA"] == processed["CoefB"] == expected


@pytest.mark.parametrize("raw", ["1/inf", "0/1e9999", "1.2.3,4", "1,23.4", "1_2", "1e-9999"])
def test_invalid_scaling_never_normalizes_to_a_number(raw):
    assert Generator._parse_numeric(raw, default=-99.0) == -99.0
    with pytest.raises(ValueError):
        list(Generator(strict=True).process_rows([{"Address": 0, "Factor": raw}]))


def test_sub_micro_scaling_survives_and_cmd_disable_wins():
    row = {
        "Name": "Setpoint",
        "Address": 0,
        "Type": "U16",
        "Tag": "CMD_TEST",
        "Action": 0,
        "Factor": "0.0000001",
        "Offset": "-0.0000002",
    }
    (processed,) = Generator().process_rows([row])
    assert processed["Action"] == "0"
    assert float(processed["CoefA"]) == 1e-7
    assert float(processed["CoefB"]) == -2e-7


def test_strict_index_and_header_integrity(tmp_path):
    path = tmp_path / "definition.csv"
    path.write_bytes(b"Modbus;Meter;Lab;Device;;;;;;;\r\n2;3;0;U16;;Value;v;1;0;V;4\r\n")
    report = Generator().validate_csv_detailed(str(path), strict=True)
    assert not report.is_valid and report.issues[0].code == "INVALID_INDEX"
    path.write_bytes(b"Modbus;Meter;Lab;Device;;;;;;;;\r\n1;3;0;U16;;Value;v;1;0;V;4\r\n")
    report = Generator().validate_csv_detailed(str(path), strict=True)
    assert not report.is_valid and report.issues[0].code == "INVALID_HEADER"


@pytest.mark.parametrize(
    ("header", "row", "error"),
    [
        ("Other;Meter;Lab;Device;;;;;;;", "1;3;0;U16;;V;v;1;0;V;4", "INVALID_HEADER"),
        ("Modbus;Meter;Lab;Device;;x;;;;;", "1;3;0;U16;;V;v;1;0;V;4", "INVALID_HEADER"),
        ("Modbus;Meter;Lab;Device;;;;;;;", "1;3;65535_1;STR20;;V;v;1;0;V;4", "INVALID_ADDRESS"),
        ("Modbus;Meter;Lab;Device;;;;;;;", "1;3;0;U16;;V;v;1e-9999;0;V;4", "INVALID_COEF"),
        ("Modbus;Meter;Lab;Device;;;;;;;", "1;3;0;U16;;V;v;1;1_2;V;4", "INVALID_COEF"),
        ("Modbus;Meter;Lab;Device;;;;;;;", "1;3;0;U16;;V;v;;0;V;4", "INVALID_COEF"),
        ("Modbus;Meter;Lab;Device;;;;;;;", "1;3;0;U16;;V;v;1;0;V;", "INVALID_ACTION"),
        ("Modbus;Meter;Lab;Device;;;;;;;", "1;3;0;U16;;V;CMD_ON;1;0;V;4", "INVALID_ACTION"),
    ],
)
def test_strict_validation_rejects_malformed_serialized_fields(tmp_path, header, row, error):
    dest = tmp_path / "test.csv"
    dest.write_bytes(f"{header}\r\n{row}\r\n".encode())
    report = Generator().validate_csv_detailed(str(dest), strict=True)
    assert not report.is_valid
    assert report.issues[0].code == error


def test_leading_unicode_line_break_does_not_split_field():
    for prefix in "\r\n\x85\u2028\u2029":
        clean = Generator.sanitize_csv_field(prefix + "=SUM(A1)")
        assert clean.startswith("'") and len(clean.splitlines()) == 1


def test_offset_event_preserves_source_address_and_reports_rejected_result():
    events = []
    rows = [{"Address": "1_5_3", "Type": "BITS"}, {"Address": 0, "Type": "U16"}]
    (normalized,) = Generator(diagnostics=events).process_rows(rows, address_offset=-1)
    assert normalized["Info2"] == "0_5_3"
    assert [
        (e["line"], e["source"], e["offset"], e["address"])
        for e in events
        if e["code"] == "ADDRESS_OFFSET"
    ] == [(2, "1_5_3", -1, "0_5_3"), (3, "0", -1, "-1")]
    assert events[-1]["code"] == "INVALID_ADDRESS"


@pytest.mark.parametrize("offset", [True, False, None, 1.0, float("nan"), 2**64])
def test_invalid_offset_cannot_shift_records_into_an_output(tmp_path, offset):
    dest = tmp_path / "previous.csv"
    dest.write_bytes(b"previous")
    events = []
    config = GeneratorConfig(output=str(dest), address_offset=offset, diagnostics=events)
    assert not run_generator(config, [{"Address": 0, "Name": "Frequency"}])
    assert dest.read_bytes() == b"previous"
    assert events[0]["code"] == "INVALID_OFFSET"


@pytest.mark.parametrize(
    "invalid",
    [
        {"RegisterType": "unknown"},
        {"RegisterType": "fc030"},
        {"Action": "invalid"},
        {"Action": True},
        {"Address": "8_2", "Type": "STR20"},
        {"Factor": "0/inf"},
        {"Factor": "NAN"},
    ],
)
def test_strict_invalid_input_never_replaces_destination_with_partial_rows(tmp_path, invalid):
    dest = tmp_path / "existing.csv"
    dest.write_bytes(b"previous")
    events = []
    config = GeneratorConfig(output=str(dest), diagnostics=events, strict_validation=True)
    assert not run_generator(config, [{"Address": 0}, {"Address": 8, **invalid}])
    assert dest.read_bytes() == b"previous"
    assert events[-1]["line"] == 3
    assert events[-1]["code"] in {
        "INVALID_ACTION",
        "UNKNOWN_REGISTER_TYPE",
        "INVALID_ADDRESS",
        "INVALID_SCALING",
    }


@pytest.mark.parametrize(
    ("tag", "action"), [("CMD_ON", True), ("CMD_ON", "R"), ("CMD_ON", "4"), ("ALARM_1", "bad")]
)
def test_tag_inference_cannot_override_rejected_access(tmp_path, tag, action):
    dest = tmp_path / "previous.csv"
    dest.write_bytes(b"previous")
    row = {"Address": 12, "RegisterType": "3", "Tag": tag, "Action": action}
    events = []
    config = GeneratorConfig(output=str(dest), diagnostics=events, strict_validation=True)
    assert not run_generator(config, [{"Address": 0}, row])
    assert events[-1]["code"] == "INVALID_ACTION"
    assert dest.read_bytes() == b"previous"
    assert list(Generator().process_rows([row])) == []


@pytest.mark.parametrize("rows", [[], [{"Address": 100, "Factor": "1/0"}]])
def test_default_generation_preserves_output_when_no_valid_rows_remain(tmp_path, rows):
    dest = tmp_path / "previous.csv"
    dest.write_bytes(b"previous")
    assert not run_generator(GeneratorConfig(output=str(dest)), rows)
    assert dest.read_bytes() == b"previous"


def test_preprocessed_row_keeps_register_identity_and_scaling(tmp_path):
    dest = tmp_path / "roundtrip.csv"
    row = {
        "Info1": "4",
        "Info2": "100",
        "Info3": "I32_W",
        "Info4": "1",
        "Name": "Power",
        "Tag": "P_AC",
        "CoefA": "0.001",
        "CoefB": "-1",
        "Unit": "kW",
        "Action": "4",
    }
    assert run_generator(GeneratorConfig(output=str(dest)), [row])
    assert dest.read_bytes().endswith(b"1;4;100;I32_W;1;Power;P_AC;0.001000;-1.000000;kW;4\r\n")


def test_staged_stream_copy_reports_a_short_write():
    class ShortWriter:
        def write(self, text):
            return len(text) - 1

    rows = Generator().process_rows([{"Address": 12}])
    assert not Generator.write_output_csv(ShortWriter(), rows, validation_strict=True)


def test_partial_word_conflicts_still_reserve_uncovered_bits():
    gen = Generator()
    usage, warned = {}, set()
    slices = [
        ("10_0_2", "BITS"),
        ("10_1_10", "BITS"),
        ("10_9_1", "BITS"),
        ("10_11_1", "BITS"),
        ("9", "F32"),
    ]
    assert [
        gen._check_address_overlap(
            "3", address, dtype, "Value", i, usage, warned, log_warnings=False
        )
        for i, (address, dtype) in enumerate(slices)
    ] == [False, True, True, False, True]
    assert len(warned) == 3


class TestGenerator(unittest.TestCase):
    def setUp(self):
        self.generator = Generator()
        # Suppress logging during tests unless checking for logs
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        logging.disable(logging.NOTSET)

    def test_calculate_coefficients(self):
        # Default conditions
        self.assertEqual(
            self.generator._calculate_coefficients("", "", ""), ("1.000000", "0.000000")
        )
        self.assertEqual(
            self.generator._calculate_coefficients(None, None, None), ("1.000000", "0.000000")
        )

        # Valid standard inputs
        self.assertEqual(
            self.generator._calculate_coefficients("2", "10", "0"), ("2.000000", "10.000000")
        )

        # With scale factor
        self.assertEqual(
            self.generator._calculate_coefficients("1", "0", "2"), ("100.000000", "0.000000")
        )
        self.assertEqual(
            self.generator._calculate_coefficients("1.5", "0", "1"), ("15.000000", "0.000000")
        )
        self.assertEqual(
            self.generator._calculate_coefficients("1", "5", "-1"), ("0.100000", "5.000000")
        )

        # With scale factor formatted as float string
        self.assertEqual(
            self.generator._calculate_coefficients("2", "0", "2.0"), ("200.000000", "0.000000")
        )
        self.assertEqual(
            self.generator._calculate_coefficients("2", "0", "-2.0"), ("0.020000", "0.000000")
        )

        # Invalid scale factors fallback to 0
        self.assertEqual(
            self.generator._calculate_coefficients("2", "1", "invalid"), ("2.000000", "1.000000")
        )

        # Precision/Format up to 6 decimal places
        self.assertEqual(
            self.generator._calculate_coefficients("0.1234567", "0.9876543", "0"),
            ("0.123457", "0.987654"),
        )
        self.assertEqual(
            self.generator._calculate_coefficients("1", "0", "-3"), ("0.001000", "0.000000")
        )

    def test_intelligent_defaulting(self):
        rows = [
            {"Name": "Holding", "RegisterType": "Holding", "Address": "100", "Type": "U16"},
            {"Name": "Input", "RegisterType": "Input", "Address": "101", "Type": "U16"},
            {"Name": "Coil", "RegisterType": "Coil", "Address": "1", "Type": "U16"},
            {"Name": "Discrete", "RegisterType": "Discrete", "Address": "2", "Type": "U16"},
        ]
        processed = list(self.generator.process_rows(rows))
        self.assertEqual(processed[0]["Action"], "1")  # Holding -> Read/Write
        self.assertEqual(processed[1]["Action"], "4")  # Input -> Read Only
        self.assertEqual(processed[2]["Action"], "1")  # Coil -> Read/Write
        self.assertEqual(processed[3]["Action"], "4")  # Discrete -> Read Only

    def test_validate_address_range(self):
        self.assertTrue(self.generator.validate_address("0", "U16"))
        self.assertTrue(self.generator.validate_address("65535", "U16"))

        logging.disable(logging.NOTSET)
        with self.assertLogs(level="WARNING") as log:
            self.assertFalse(self.generator.validate_address("65536", "U16"))
            self.assertTrue(any("out of Modbus range" in m for m in log.output))
        logging.disable(logging.CRITICAL)

    def test_normalize_address_val(self):
        self.assertEqual(self.generator.normalize_address_val("0x10"), "16")
        self.assertEqual(self.generator.normalize_address_val("10h"), "16")
        self.assertEqual(self.generator.normalize_address_val("10"), "10")
        self.assertEqual(self.generator.normalize_address_val("A0"), "160")
        self.assertEqual(self.generator.normalize_address_val("1,234"), "1234")
        # Range notation
        self.assertEqual(self.generator.normalize_address_val("31657~31658"), "31657")
        self.assertEqual(self.generator.normalize_address_val("0x8232 ~ 0x82FE"), "33330")
        self.assertEqual(self.generator.normalize_address_val("40001-40002"), "40001")
        self.assertEqual(self.generator.normalize_address_val("30001..30002"), "30001")

    def test_validate_address_invalid(self):
        self.assertFalse(self.generator.validate_address("30001_10", "U16"))  # U16 expects int
        self.assertFalse(self.generator.validate_address("xyz", "U16"))  # Not hex

    def test_get_register_count(self):
        self.assertEqual(self.generator.get_register_count("U16", "30000"), 1)
        self.assertEqual(self.generator.get_register_count("U32", "30000"), 2)
        self.assertEqual(self.generator.get_register_count("U64", "30000"), 4)
        self.assertEqual(self.generator.get_register_count("MAC", "30000"), 3)
        self.assertEqual(self.generator.get_register_count("IPV6", "30000"), 8)
        self.assertEqual(self.generator.get_register_count("STRING", "30000_10"), 5)  # ceil(10/2)
        self.assertEqual(self.generator.get_register_count("STRING", "30000_11"), 6)  # ceil(11/2)

    def test_apply_address_offset(self):
        # Empty input
        self.assertEqual(Generator.apply_address_offset("", 10), "")
        self.assertEqual(Generator.apply_address_offset(None, 10), "")

        # Simple address
        self.assertEqual(Generator.apply_address_offset("30000", 10), "30010")

        # Compound address
        self.assertEqual(Generator.apply_address_offset("40000_20", -5), "39995_20")

        # Hex addresses (normalized internally to decimal before offset)
        self.assertEqual(Generator.apply_address_offset("0x10", 5), "21")  # 16 + 5 = 21
        self.assertEqual(Generator.apply_address_offset("0x10_20", 5), "21_20")

        # Value Error handling (caught silently)
        self.assertEqual(Generator.apply_address_offset("invalid", 10), "invalid")
        self.assertEqual(Generator.apply_address_offset("invalid_20", 10), "invalid_20")

        # Negative address warning (with log assertions)
        logging.disable(logging.NOTSET)

        with self.assertLogs(level="WARNING") as log1:
            res1 = Generator.apply_address_offset("10", -15)
            self.assertEqual(res1, "-5")
            self.assertTrue(
                any("Address offset -15 results in negative address -5" in m for m in log1.output)
            )
            self.assertFalse(any("for '" in m for m in log1.output))
            self.assertFalse(any("Line" in m for m in log1.output))

        with self.assertLogs(level="WARNING") as log2:
            res2 = Generator.apply_address_offset("10", -15, line_num=42, name="TestReg")
            self.assertEqual(res2, "-5")
            self.assertTrue(
                any(
                    "Line 42: Address offset -15 results in negative address -5 for 'TestReg'" in m
                    for m in log2.output
                )
            )

        logging.disable(logging.CRITICAL)

    def test_process_rows_basic(self):
        rows = [
            {
                "Name": "Test Var",
                "Tag": "test_tag",
                "RegisterType": "Holding Register",
                "Address": "30000",
                "Type": "U16",
                "Factor": "1",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
                "ScaleFactor": "0",
            }
        ]
        processed = list(self.generator.process_rows(rows))
        self.assertEqual(len(processed), 1)
        self.assertEqual(processed[0]["Info1"], "3")
        self.assertEqual(processed[0]["Info3"], "U16")
        self.assertEqual(processed[0]["CoefA"], "1.000000")

    def test_automatic_tag_generation(self):
        rows = [
            {
                "Name": "Test Variable",
                "Tag": "",
                "RegisterType": "3",
                "Address": "100",
                "Type": "U16",
            },
            {
                "Name": "Test Variable",
                "Tag": "",
                "RegisterType": "3",
                "Address": "101",
                "Type": "U16",
            },
        ]
        processed = list(self.generator.process_rows(rows))
        self.assertEqual(processed[0]["Tag"], "test_variable")
        self.assertEqual(processed[1]["Tag"], "test_variable_1")

    def test_action_normalization(self):
        rows = [
            {
                "Name": "Var1",
                "Tag": "t1",
                "RegisterType": "3",
                "Address": "100",
                "Type": "U16",
                "Action": "R",
                "Factor": "",
                "Offset": "",
                "Unit": "",
                "ScaleFactor": "",
            },
            {
                "Name": "Var2",
                "Tag": "t2",
                "RegisterType": "3",
                "Address": "101",
                "Type": "U16",
                "Action": "RW",
                "Factor": "",
                "Offset": "",
                "Unit": "",
                "ScaleFactor": "",
            },
            {
                "Name": "Var3",
                "Tag": "t3",
                "RegisterType": "3",
                "Address": "102",
                "Type": "U16",
                "Action": "write",
                "Factor": "",
                "Offset": "",
                "Unit": "",
                "ScaleFactor": "",
            },
        ]
        processed = list(self.generator.process_rows(rows))
        self.assertEqual(processed[0]["Action"], "4")  # R -> 4
        self.assertEqual(processed[1]["Action"], "1")  # RW -> 1
        self.assertEqual(processed[2]["Action"], "1")  # write -> 1

    def test_generate_template_modes(self):
        from DefFileGenerator.def_gen import generate_template

        with tempfile.TemporaryDirectory() as tmpdir:
            # Test input mode
            out_input = os.path.join(tmpdir, "template_input.csv")
            generate_template(out_input, mode="input")
            with open(out_input, encoding="utf-8") as f:
                content = f.read()
                self.assertIn("Name,Tag,RegisterType", content)

            # Test definition mode
            out_def = os.path.join(tmpdir, "template_def.csv")
            generate_template(out_def, mode="definition")
            with open(out_def, encoding="utf-8") as f:
                content = f.read()
                self.assertIn("Modbus;Inverter", content)

    def test_sanitize_csv_field(self):
        # Numeric values should be preserved without prepended apostrophe
        self.assertEqual(self.generator.sanitize_csv_field("-40.0"), "-40.0")
        self.assertEqual(self.generator.sanitize_csv_field("+1.23"), "+1.23")
        self.assertEqual(self.generator.sanitize_csv_field("-100"), "-100")
        self.assertEqual(self.generator.sanitize_csv_field("123"), "123")
        self.assertEqual(self.generator.sanitize_csv_field(None), "")

        # Formulas and injection attempts should have apostrophe prepended
        self.assertEqual(self.generator.sanitize_csv_field("=SUM(A1:A5)"), "'=SUM(A1:A5)")
        self.assertEqual(self.generator.sanitize_csv_field("+1+1"), "'+1+1")
        self.assertEqual(self.generator.sanitize_csv_field("-some_var"), "'-some_var")
        self.assertEqual(self.generator.sanitize_csv_field("@SUM"), "'@SUM")
        self.assertEqual(self.generator.sanitize_csv_field("-10.5"), "-10.5")
        self.assertEqual(self.generator.sanitize_csv_field("+25"), "+25")
        self.assertEqual(self.generator.sanitize_csv_field("-text"), "'-text")
        # Padded CSV injection test cases
        self.assertEqual(self.generator.sanitize_csv_field("   =1+1"), "'   =1+1")
        self.assertEqual(self.generator.sanitize_csv_field("  @SUM"), "'  @SUM")
        self.assertEqual(self.generator.sanitize_csv_field("\t+cmd"), "'\t+cmd")
        self.assertEqual(self.generator.sanitize_csv_field("   -text"), "'   -text")
        self.assertEqual(self.generator.sanitize_csv_field("   -10.5"), "   -10.5")
        self.assertEqual(self.generator.sanitize_csv_field("  +25"), "  +25")

    def test_write_output_csv_os_error_on_open(self):
        logging.disable(logging.NOTSET)
        with tempfile.TemporaryDirectory() as tmpdir:
            out_path = os.path.join(tmpdir, "invalid_path.csv")
            with patch(
                "DefFileGenerator.def_gen.tempfile.mkstemp",
                side_effect=OSError("Permission denied"),
            ):
                with self.assertLogs(level="ERROR") as log:
                    Generator.write_output_csv(out_path, [], "Mfg", "Model")
                    self.assertTrue(
                        any("Error writing output CSV: Permission denied" in m for m in log.output)
                    )

    def test_write_output_csv_error_during_write_and_cleanup(self):
        logging.disable(logging.NOTSET)
        with tempfile.TemporaryDirectory() as tmpdir:
            output_path = os.path.join(tmpdir, "dummy.csv")
            with patch("csv.writer") as mock_writer_cls:
                mock_writer = MagicMock()
                mock_writer.writerow.side_effect = csv.Error("CSV write error")
                mock_writer_cls.return_value = mock_writer

                with self.assertLogs(level="ERROR") as log:
                    Generator.write_output_csv(output_path, [], "Mfg", "Model")
                    self.assertTrue(
                        any("Error writing output CSV: CSV write error" in m for m in log.output)
                    )

            self.assertFalse(os.path.exists(output_path))
            self.assertEqual(os.listdir(tmpdir), [])


if __name__ == "__main__":
    unittest.main()


class TestGeneratorUncoveredEdgeCases(unittest.TestCase):
    def test_validate_csv_nonexistent_file(self):
        generator = Generator()
        logging.disable(logging.NOTSET)
        with self.assertLogs(level="ERROR") as log:
            res = generator.validate_csv("nonexistent_def_file.csv")
            self.assertFalse(res)
            self.assertTrue(
                any("File not found: nonexistent_def_file.csv" in m for m in log.output)
            )

    def test_validate_csv_malformed_lines(self):
        generator = Generator()
        with tempfile.NamedTemporaryFile("w+", delete=False, suffix=".csv") as f:
            f.write("modbusRTU;Inverter\n")
            f.write("1;3;100;U16;1;Name;tag1;1.000000;0.000000;V;4\n")
            temp_path = f.name

        try:
            logging.disable(logging.NOTSET)
            res = generator.validate_csv(temp_path, strict=True)
            self.assertTrue(res)
        finally:
            if os.path.exists(temp_path):
                os.remove(temp_path)

    def test_signed_and_extended_type_normalization(self):
        generator = Generator()
        # Signed integers
        self.assertEqual(generator.normalize_type("S16"), "I16")
        self.assertEqual(generator.normalize_type("s32"), "I32")
        self.assertEqual(generator.normalize_type("S8"), "I8")
        self.assertEqual(generator.normalize_type("S64"), "I64")
        self.assertEqual(generator.normalize_type("SINT16"), "I16")
        self.assertEqual(generator.normalize_type("SINT32"), "I32")
        # INTxxU / INTxxS manufacturer variants
        self.assertEqual(generator.normalize_type("INT16U"), "U16")
        self.assertEqual(generator.normalize_type("INT32U"), "U32")
        self.assertEqual(generator.normalize_type("INT64U"), "U64")
        self.assertEqual(generator.normalize_type("INT8U"), "U8")
        self.assertEqual(generator.normalize_type("INT16S"), "I16")
        self.assertEqual(generator.normalize_type("INT32S"), "I32")
        self.assertEqual(generator.normalize_type("INT64S"), "I64")
        self.assertEqual(generator.normalize_type("INT8S"), "I8")
        # IEEE 754 floating point
        self.assertEqual(generator.normalize_type("32-bit IEEE 754"), "F32")
        self.assertEqual(generator.normalize_type("32BIT IEEE-754"), "F32")
        self.assertEqual(generator.normalize_type("IEEE 754"), "F32")
        self.assertEqual(generator.normalize_type("64-bit IEEE 754"), "F64")
        # Bare unsigned / signed integers
        self.assertEqual(generator.normalize_type("unsigned integer"), "U16")
        self.assertEqual(generator.normalize_type("unsigned int"), "U16")
        self.assertEqual(generator.normalize_type("uint"), "U16")
        self.assertEqual(generator.normalize_type("signed integer"), "I16")
        self.assertEqual(generator.normalize_type("int"), "I16")
        # DateTime
        self.assertEqual(generator.normalize_type("datetime"), "U32")
        self.assertEqual(generator.normalize_type("DateTime"), "U32")
        # IP representations
        self.assertEqual(generator.normalize_type("IP4"), "IP")
        self.assertEqual(generator.normalize_type("IPv4"), "IP")
        self.assertEqual(generator.normalize_type("IPv6"), "IPV6")
        # Hexadecimal
        self.assertEqual(generator.normalize_type("HEX"), "U16")
        self.assertEqual(generator.normalize_type("16-bit hex"), "U16")
        # Strings with length
        self.assertEqual(generator.normalize_type("STR30"), "STR30")
        self.assertEqual(generator.normalize_type("STRING_32"), "STR32")
        self.assertEqual(generator.normalize_type("STRING_16"), "STR16")
        self.assertEqual(generator.normalize_type("STR20"), "STR20")
        # Bitmaps
        self.assertEqual(generator.normalize_type("BIT16"), "BITS")
        self.assertEqual(generator.normalize_type("BIT32"), "BITS")
        self.assertEqual(generator.normalize_type("BITMAP16"), "BITS")
        self.assertEqual(generator.normalize_type("BITMAP32"), "BITS")

    def test_address_normalization_bits_and_strings(self):
        from DefFileGenerator.extractor import Extractor

        extractor = Extractor()
        # BITS address without bit offset gets default _0_16
        cleaned_bits = list(
            extractor.map_and_clean([[{"Address": "40001", "Type": "BITS", "Name": "Status"}]])
        )
        self.assertEqual(cleaned_bits[0]["Address"], "40001_0_16")

        # BITS address with bit offset preserved
        cleaned_bits2 = list(
            extractor.map_and_clean([[{"Address": "40001_3_1", "Type": "BITS", "Name": "Status"}]])
        )
        self.assertEqual(cleaned_bits2[0]["Address"], "40001_3_1")

    def test_sanitize_csv_field_neutralizes_unicode_and_c1_line_separators(self):
        for sep in ("\x85", "\u2028", "\u2029", "\x0b", "\x0c"):
            cleaned = Generator.sanitize_csv_field(f"Voltage{sep}Phase1")
            self.assertEqual(cleaned, "Voltage Phase1")
            self.assertEqual(len(cleaned.splitlines()), 1)

            prefixed = Generator.sanitize_csv_field(f"=CMD{sep}()")
            self.assertEqual(prefixed, "'=CMD ()")
            self.assertEqual(len(prefixed.splitlines()), 1)

            leading = Generator.sanitize_csv_field(f"{sep}=CMD{sep}()")
            self.assertTrue(leading.startswith("'"))
            self.assertIn("=CMD ()", leading)

        # Standalone C1 controls (not line separators) are stripped cleanly
        self.assertEqual(Generator.sanitize_csv_field("Temp\x80\x9fSensor"), "TempSensor")


def test_generator_rejects_source_as_implicit_ledger(tmp_path):
    source = tmp_path / "VERSIONS.json"
    source.write_bytes(b'{"source":true}')
    target = tmp_path / "WebdynSunPM" / "INV_A_B.csv"
    target.parent.mkdir()
    target.write_bytes(b"previous")
    config = GeneratorConfig(input_file=str(source), output=str(target))
    assert not run_generator(config, [{"Address": 1, "Name": "Power", "Type": "U16"}])
    assert source.read_bytes() == b'{"source":true}'
    assert target.read_bytes() == b"previous"


def test_normalize_type_handles_32bit_fp_and_ascii_bytes():
    assert Generator.normalize_type("32 bit FP") == "F32"
    assert Generator.normalize_type("64 bit FP") == "F64"
    assert Generator.normalize_type("ASCII (8 bytes)") == "STR8"


def test_placeholder_units_strip_before_csv_sanitization():
    gen = Generator()
    rows = list(
        gen.process_rows(
            [
                {"Address": "100", "Name": "Reg1", "Type": "U16", "Unit": "-"},
                {"Address": "101", "Name": "Reg2", "Type": "U16", "Unit": "N/A"},
                {"Address": "102", "Name": "Reg3", "Type": "U16", "Unit": "--"},
                {"Address": "103", "Name": "Reg4", "Type": "U16", "Unit": "N / A"},
                {"Address": "104", "Name": "Reg5", "Type": "U16", "Unit": " - "},
            ]
        )
    )
    assert [r["Unit"] for r in rows] == ["", "", "", "", ""]


def test_process_rows_accepts_function_code_aliases():
    gen = Generator()
    rows = list(
        gen.process_rows(
            [
                {"Address": "100", "Name": "R1", "Type": "U16", "function": "4"},
                {"Address": "101", "Name": "R2", "Type": "U16", "functioncode": "Input Register"},
                {"Address": "102", "Name": "R3", "Type": "U16", "fc": "2"},
            ]
        )
    )
    assert [r["Info1"] for r in rows] == ["4", "4", "2"]


def test_normalize_type_width_bit_integers_and_endianness_guard():
    assert Generator.normalize_type("32-bit signed") == "I32"
    assert Generator.normalize_type("32-bit unsigned") == "U32"
    assert Generator.normalize_type("64-bit unsigned") == "U64"
    assert Generator.normalize_type("16-bit signed") == "I16"
    assert Generator.normalize_type("8-bit unsigned int") == "U8"
    assert Generator.normalize_type("32-bit integer") == "I32"
    assert Generator.normalize_type("32-bit signed big endian") == "I32_WB"
    # BIT32/BITMAP32 guardrail
    assert Generator.normalize_type("BIT32") == "BITS"
    assert Generator.normalize_type("BITMAP32") == "BITS"
    # Non-numeric types must not get endianness suffixes
    assert Generator.normalize_type("string 16 big endian") == "STR16"
    assert Generator.normalize_type("bitmap16 big endian") == "BITS"
    assert Generator.normalize_type("ipv4 big endian") == "IP"
    assert Generator.normalize_type("string big endian") == "STRING"


def test_apply_address_offset_keeps_subfields_base10():
    assert Generator.apply_address_offset("40001_08", 0) == "40001_8"
    assert Generator.apply_address_offset("40001_010", 0) == "40001_10"
    assert Generator.apply_address_offset("0x10_012", 1) == "17_12"
    assert Generator.apply_address_offset("40001_0_016", -1) == "40000_0_16"
    assert Generator.apply_address_offset("40001_A", 0) == "40001_A"


def test_check_address_overlap_strips_info2_and_info3():
    gen = Generator()
    usage: dict = {}
    warned: set = set()
    assert not gen._check_address_overlap(" 3 ", " 40001_0_8 ", " BITS ", "Low", 2, usage, warned)
    assert not gen._check_address_overlap(" 3 ", " 40001_8_8 ", " BITS ", "High", 3, usage, warned)
    assert gen._check_address_overlap(" 3 ", " 40001_0_4 ", " BITS ", "Dup", 4, usage, warned)


def test_validate_csv_text_detailed_matches_file_and_allows_ro_cmd(tmp_path):
    text = (
        "Modbus;Inverter;Vendor;Model;;;;;;;\r\n"
        "1;4;100;U16;;ReadOnlyCmd;CMD_TEST;1.0;0.0;;1\r\n"
        "2;3;101;U16;;Power;P_AC;1.0;0.0;W;4\r\n"
    )
    csv_path = tmp_path / "test_mem.csv"
    csv_path.write_bytes(text.encode("utf-8"))

    gen = Generator()
    rep_text = gen.validate_csv_text_detailed(text, filename="test_mem.csv", strict=True)
    rep_file = gen.validate_csv_detailed(str(csv_path), strict=True)
    assert rep_text.is_valid is True
    assert rep_file.is_valid is True
    assert rep_text.register_count == rep_file.register_count == 2

    dup_text = (
        "Modbus;Inverter;Vendor;Model;;;;;;;\r\n"
        "1;3;100;U16;;P1;P_AC;1.0;0.0;W;4\r\n"
        "2;3;100;U16;;P2;P_AC;1.0;0.0;W;4\r\n"
    )
    rep_dup = gen.validate_csv_text_detailed(dup_text, strict=True, strict_overlap=True)
    assert rep_dup.is_valid is False
    codes = {issue.code for issue in rep_dup.issues}
    assert "DUPLICATE_TAG" in codes
    assert "ADDRESS_OVERLAP" in codes


def test_normalize_type_supports_finder_t_float_and_t_str():
    assert Generator.normalize_type("T_float") == "F32"
    assert Generator.normalize_type("T_ float") == "F32"
    assert Generator.normalize_type("T_STR16") == "STR16"
    assert Generator.normalize_type("T_Str6") == "STR6"


def test_canonical_type_and_validate_row_type_strict_vs_non_strict():
    assert Generator.is_canonical_type("U16")
    assert Generator.is_canonical_type("F32_WB")
    assert Generator.is_canonical_type("STR16")
    assert Generator.is_canonical_type("BITS")
    for non_canon in ("FLOAT", "FLOAT32", "UINT16", "INT16", "S32", "STR0", "", "  "):
        assert not Generator.is_canonical_type(non_canon)

    gen = Generator()
    issues_strict = []
    assert not gen._validate_row_type("FLOAT32", 1, issues_strict, strict=True)
    assert any(i.code == "INVALID_TYPE" and i.severity == "ERROR" for i in issues_strict)

    issues_lenient = []
    assert gen._validate_row_type("", 2, issues_lenient, strict=False)
    assert any(i.code == "EMPTY_TYPE" and i.severity == "WARNING" for i in issues_lenient)


def test_bom_handling_utf8_and_utf16_in_extract_and_validate(tmp_path):
    gen = Generator()
    csv_body = "Modbus;Meter;Mfg;Mod;;;;;;;\r\n1;3;0;U16;;Volt;U_AC;1.0;0.0;V;4\r\n"

    # UTF-8 BOM rejected by validate_csv_text_detailed when passed as BOM-prefixed text
    rep_bom = gen.validate_csv_text_detailed("\ufeff" + csv_body, strict=True)
    assert not rep_bom.is_valid

    # UTF-16LE BOM file extracted via run_generator
    utf16_path = tmp_path / "utf16_regs.csv"
    utf16_path.write_bytes("Address;Name;Type;Unit\n0;Voltage;U16;V\n".encode("utf-16"))
    out_csv = tmp_path / "INV_Utf16_Test.csv"
    assert run_generator(GeneratorConfig(input_file=str(utf16_path), output=str(out_csv)))
    parsed = list(csv.reader(out_csv.open(encoding="utf-8"), delimiter=";"))
    assert parsed[1][5] == "Voltage"


def test_write_output_csv_pathlike_and_atomic_replace_on_failure(tmp_path):
    from pathlib import Path

    gen = Generator()
    out_path = Path(tmp_path) / "INV_Mfg_Model.csv"
    good_rows = gen.process_rows([{"Name": "Power", "Address": 0, "Type": "U16", "Tag": "P_AC"}])
    assert gen.write_output_csv(out_path, good_rows, "Mfg", "Model", validation_strict=True)
    golden = out_path.read_bytes()

    bad_rows = [
        {
            "Info1": "99",
            "Info2": "70000",
            "Info3": "FLOAT32",
            "Info4": "",
            "Name": "Bad",
            "Tag": "",
            "CoefA": "1.0",
            "CoefB": "0.0",
            "Unit": "W",
            "Action": "4",
        }
    ]
    assert not gen.write_output_csv(out_path, bad_rows, "Mfg", "Model", validation_strict=True)
    assert out_path.read_bytes() == golden


def test_run_generator_nul_and_offset_bounds(tmp_path):
    bad_offset = GeneratorConfig(output=str(tmp_path / "out.csv"), address_offset=65536)
    assert not run_generator(bad_offset, [{"Name": "V", "Address": 0, "Type": "U16"}])

    bad_nul = GeneratorConfig(output=str(tmp_path / "bad\x00.csv"))
    assert not run_generator(bad_nul, [{"Name": "V", "Address": 0, "Type": "U16"}])


def test_production_governor_bare_cr_header_reserved_and_non_canonical(tmp_path):
    from pathlib import Path

    from DefFileGenerator.production_governor import verify_file_pillars

    p_bare = Path(tmp_path) / "MET_Mfg_Model.csv"
    p_bare.write_bytes(b"Modbus;Meter;Mfg;Model;;EXTRA;;;;;\r\n1;3;0;U16;;Volt\rX;;1.0;0.0;V;4\r\n")
    ok, issues = verify_file_pillars(p_bare, strict_crlf=True)
    joined = " | ".join(issues)
    assert not ok
    assert "bare CR or LF" in joined
    assert "non-empty reserved columns" in joined

    p_noncanon = Path(tmp_path) / "MET_Mfg_Model2.csv"
    p_noncanon.write_bytes(b"Modbus;Meter;Mfg;Model;;;;;;;\r\n1;3;0;FLOAT32;;Volt;;1.0;0.0;V;4\r\n")
    ok2, issues2 = verify_file_pillars(p_noncanon, strict_crlf=True)
    assert not ok2
    assert "invalid Webdyn data type" in " | ".join(issues2)


def test_modbus_boundary_values_and_nan_inf(tmp_path):
    valid_rows = [
        {"Name": "Zero", "Address": 0, "Type": "U16"},
        {"Name": "One", "Address": 1, "Type": "U16"},
        {"Name": "Max16", "Address": 65535, "Type": "U16"},
        {"Name": "NanScale", "Address": 10, "Type": "U16", "CoefA": float("nan")},
        {"Name": "InfOffset", "Address": 11, "Type": "U16", "CoefB": float("inf")},
    ]
    out = tmp_path / "INV_Bound_Test.csv"
    assert run_generator(GeneratorConfig(output=str(out), strict_validation=True), valid_rows)
    parsed = list(csv.reader(out.open(encoding="utf-8"), delimiter=";"))[1:]
    names = [r[5] for r in parsed]
    assert "Zero" in names and "One" in names and "Max16" in names
    for r in parsed:
        if r[5] in ("NanScale", "InfOffset"):
            assert r[7] != "nan" and r[8] != "inf"

    # Strict validation rejects out-of-range 65536 and negative addresses
    assert not run_generator(
        GeneratorConfig(output=str(tmp_path / "INV_Overflow.csv"), strict_validation=True),
        [{"Name": "Overflow16", "Address": 65536, "Type": "U16"}],
    )
    assert not run_generator(
        GeneratorConfig(output=str(tmp_path / "INV_Neg.csv"), strict_validation=True),
        [{"Name": "NegAddr", "Address": -1, "Type": "U16"}],
    )


def test_parallel_16_thread_generation_stress(tmp_path):
    from concurrent.futures import ThreadPoolExecutor

    def _worker(idx: int) -> bool:
        out = tmp_path / f"INV_Thread_M{idx}.csv"
        rows = [
            {"Name": f"Power_{idx}", "Address": idx * 2, "Type": "U32", "Tag": "P_AC"},
            {"Name": f"Volt_{idx}", "Address": idx * 2 + 100, "Type": "U16", "Unit": "V"},
        ]
        cfg = GeneratorConfig(
            output=str(out), manufacturer="Thread", model=f"M{idx}", strict_validation=True
        )
        return run_generator(cfg, rows) and out.is_file()

    with ThreadPoolExecutor(max_workers=16) as pool:
        results = list(pool.map(_worker, range(16)))
    assert all(results)
