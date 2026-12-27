"""Batch 3: def_gen.py edge-case tests."""

import logging
import os
import tempfile
import unittest

from DefFileGenerator.def_gen import (
    Generator,
    GeneratorConfig,
    generate_template,
    peek_generator,
    run_generator,
)


class TestParseNumeric(unittest.TestCase):
    """_parse_numeric handles all special numeric forms."""

    def _parse(self, val, default=0.0):
        return Generator._parse_numeric(val, default)

    def test_fraction(self):
        self.assertAlmostEqual(self._parse("1/10"), 0.1)

    def test_fraction_zero_denominator(self):
        self.assertEqual(self._parse("1/0"), 0.0)

    def test_comma_as_decimal_separator(self):
        self.assertAlmostEqual(self._parse("1,5"), 1.5)

    def test_thousands_separator_comma(self):
        self.assertAlmostEqual(self._parse("1,000"), 1000.0)

    def test_comma_and_dot_european(self):
        # European: 1.234,56 -> 1234.56
        self.assertAlmostEqual(self._parse("1.234,56"), 1234.56)

    def test_comma_and_dot_us(self):
        # US: 1,234.56 -> 1234.56
        self.assertAlmostEqual(self._parse("1,234.56"), 1234.56)

    def test_empty_string_returns_default(self):
        self.assertEqual(self._parse("", default=42.0), 42.0)

    def test_none_returns_default(self):
        self.assertEqual(self._parse(None, default=7.0), 7.0)

    def test_whitespace_only_returns_default(self):
        self.assertEqual(self._parse("   ", default=3.0), 3.0)

    def test_non_numeric_returns_default(self):
        self.assertEqual(self._parse("abc", default=-1.0), -1.0)

    def test_integer(self):
        self.assertEqual(self._parse("42"), 42.0)

    def test_negative_float(self):
        self.assertAlmostEqual(self._parse("-3.14"), -3.14)


class TestCalculateCoefficients(unittest.TestCase):
    """_calculate_coefficients applies scale factors correctly."""

    def test_no_scale(self):
        a, b = Generator._calculate_coefficients("2", "5", "")
        self.assertEqual(a, "2.000000")
        self.assertEqual(b, "5.000000")

    def test_scale_1(self):
        a, b = Generator._calculate_coefficients("1", "0", "1")
        self.assertAlmostEqual(float(a), 10.0)

    def test_scale_2(self):
        a, b = Generator._calculate_coefficients("0.5", "0", "2")
        self.assertAlmostEqual(float(a), 50.0)

    def test_invalid_scale_treated_as_zero(self):
        a, b = Generator._calculate_coefficients("1", "0", "invalid")
        self.assertAlmostEqual(float(a), 1.0)

    def test_none_inputs(self):
        a, b = Generator._calculate_coefficients(None, None, None)
        self.assertAlmostEqual(float(a), 1.0)
        self.assertAlmostEqual(float(b), 0.0)

    def test_extreme_overflow_scale_factor(self):
        a, b = Generator._calculate_coefficients("1.0", "0.0", "1000000000")
        self.assertEqual(a, "1.000000")
        self.assertEqual(b, "0.000000")

    def test_nan_or_inf_coefficients(self):
        a, b = Generator._calculate_coefficients("nan", "inf", "0")
        self.assertEqual(a, "1.000000")
        self.assertEqual(b, "0.000000")


class TestApplyAddressOffset(unittest.TestCase):
    """apply_address_offset handles edge cases."""

    def test_simple_offset(self):
        self.assertEqual(Generator.apply_address_offset("100", 10), "110")

    def test_zero_offset(self):
        self.assertEqual(Generator.apply_address_offset("100", 0), "100")

    def test_compound_string_address(self):
        self.assertEqual(Generator.apply_address_offset("100_20", 5), "105_20")

    def test_compound_bits_address(self):
        self.assertEqual(Generator.apply_address_offset("100_3_1", 5), "105_3_1")

    def test_hex_base(self):
        result = Generator.apply_address_offset("0x10", 10)
        self.assertEqual(result, "26")

    def test_empty_address(self):
        self.assertEqual(Generator.apply_address_offset("", 10), "")

    def test_negative_result_is_valid_str(self):
        result = Generator.apply_address_offset("5", -10)
        self.assertIn("-5", result)

    def test_none_address(self):
        self.assertEqual(Generator.apply_address_offset(None, 10), "")

    def test_non_numeric_address_offset(self):
        self.assertEqual(Generator.apply_address_offset("INVALID_ADDR", 5), "INVALID_ADDR")


class TestSanitizeCsvFieldEdge(unittest.TestCase):
    """sanitize_csv_field handles security and numeric edge cases."""

    def test_sanitize_leading_space_negative_number(self):
        res = Generator.sanitize_csv_field(" -123")
        self.assertEqual(res, "' -123")

    def test_sanitize_valid_negative_number(self):
        res = Generator.sanitize_csv_field("-123.45")
        self.assertEqual(res, "-123.45")

    def test_sanitize_control_characters_only(self):
        res = Generator.sanitize_csv_field("\x01\x02\x03")
        self.assertEqual(res, "")


class TestNormalizeTypeExtended(unittest.TestCase):
    """normalize_type edge cases beyond the precedence test."""

    def test_ip_type(self):
        self.assertEqual(Generator.normalize_type("IP"), "IP")

    def test_ipv6_type(self):
        self.assertEqual(Generator.normalize_type("IPV6"), "IPV6")

    def test_mac_type(self):
        self.assertEqual(Generator.normalize_type("MAC"), "MAC")

    def test_bits_type(self):
        self.assertEqual(Generator.normalize_type("BITS"), "BITS")

    def test_type_with_spaces_stripped(self):
        self.assertEqual(Generator.normalize_type("  u16  "), "U16")

    def test_none_type(self):
        self.assertEqual(Generator.normalize_type(None), "U16")

    def test_empty_type(self):
        self.assertEqual(Generator.normalize_type(""), "U16")

    def test_uint32_wb_suffix(self):
        self.assertEqual(Generator.normalize_type("uint32_wb"), "U32_WB")

    def test_int16_b_suffix(self):
        self.assertEqual(Generator.normalize_type("int16 big"), "I16_B")

    def test_float32_word_suffix(self):
        self.assertEqual(Generator.normalize_type("float32 word"), "F32_W")

    def test_bare_str_maps_to_string(self):
        # Some manufacturer documentation (e.g. Huawei) uses a bare "STR" type
        # code with the actual length supplied via a separate column, rather
        # than "STRING" or a digit-suffixed "STR<n>".
        self.assertEqual(Generator.normalize_type("STR"), "STRING")
        self.assertEqual(Generator.normalize_type("str"), "STRING")

    def test_bitfield16_maps_to_u16(self):
        # A full-register status/alarm bitmask is transported as a plain
        # unsigned integer of matching width, not the discrete "BITS" type.
        self.assertEqual(Generator.normalize_type("Bitfield16"), "U16")
        self.assertEqual(Generator.normalize_type("bitfield32"), "U32")
        self.assertEqual(Generator.normalize_type("BITFIELD8"), "U8")

    def test_bitfield16_split_across_pdf_linewrap(self):
        # A table cell PDF-wrapped as "Bitfield1" + "6" collapses to
        # "bitfield1 6" once newlines are turned into spaces.
        self.assertEqual(Generator.normalize_type("Bitfield1 6"), "U16")


class TestValidateTypeExtended(unittest.TestCase):
    def test_ip_valid(self):
        self.assertTrue(Generator.validate_type("IP"))

    def test_ipv6_valid(self):
        self.assertTrue(Generator.validate_type("IPV6"))

    def test_mac_valid(self):
        self.assertTrue(Generator.validate_type("MAC"))

    def test_bits_valid(self):
        self.assertTrue(Generator.validate_type("BITS"))

    def test_string_valid(self):
        self.assertTrue(Generator.validate_type("STRING"))

    def test_str_n_valid(self):
        self.assertTrue(Generator.validate_type("STR10"))
        self.assertTrue(Generator.validate_type("STR100"))

    def test_u16_with_suffix_valid(self):
        self.assertTrue(Generator.validate_type("U16_WB"))
        self.assertTrue(Generator.validate_type("U16_B"))
        self.assertTrue(Generator.validate_type("U16_W"))

    def test_f32_valid(self):
        self.assertTrue(Generator.validate_type("F32"))

    def test_f64_valid(self):
        self.assertTrue(Generator.validate_type("F64"))

    def test_invalid_type(self):
        self.assertFalse(Generator.validate_type("GARBAGE"))

    def test_integer_string_invalid(self):
        self.assertFalse(Generator.validate_type("123"))


class TestProcessRowsEdgeCases(unittest.TestCase):
    def setUp(self):
        self.g = Generator()
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        logging.disable(logging.NOTSET)

    def test_skips_row_with_both_name_and_address_empty(self):
        rows = [{"Name": "", "Address": "", "Type": "U16"}]
        result = list(self.g.process_rows(rows))
        self.assertEqual(result, [])

    def test_skips_row_with_invalid_type(self):
        rows = [{"Name": "X", "Address": "1", "Type": "GARBAGE"}]
        result = list(self.g.process_rows(rows))
        self.assertEqual(result, [])

    def test_skips_row_with_invalid_address(self):
        rows = [{"Name": "X", "Address": "70000", "Type": "U16"}]
        result = list(self.g.process_rows(rows))
        self.assertEqual(result, [])

    def test_str_type_becomes_string_with_compound_address(self):
        rows = [{"Name": "S", "Address": "100", "Type": "STR20"}]
        result = list(self.g.process_rows(rows))
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]["Info3"], "STRING")
        self.assertIn("_", result[0]["Info2"])

    def test_str_type_with_existing_underscore_not_doubled(self):
        rows = [{"Name": "S", "Address": "100_20", "Type": "STR20"}]
        result = list(self.g.process_rows(rows))
        self.assertEqual(result[0]["Info2"], "100_20")

    def test_all_empty_row_skipped_silently(self):
        rows = [{"Name": "", "Address": "", "Type": "", "Unit": ""}]
        result = list(self.g.process_rows(rows))
        self.assertEqual(result, [])

    def test_address_offset_applied_in_process_rows(self):
        rows = [{"Name": "V", "Address": "100", "Type": "U16"}]
        result = list(self.g.process_rows(rows, address_offset=50))
        self.assertEqual(result[0]["Info2"], "150")

    def test_coef_a_and_b_defaults_when_empty(self):
        rows = [
            {
                "Name": "V",
                "Address": "100",
                "Type": "U16",
                "Factor": "",
                "Offset": "",
                "ScaleFactor": "",
            }
        ]
        result = list(self.g.process_rows(rows))
        self.assertEqual(result[0]["CoefA"], "1.000000")
        self.assertEqual(result[0]["CoefB"], "0.000000")

    def test_unit_preserved(self):
        rows = [{"Name": "V", "Address": "100", "Type": "U16", "Unit": "kWh"}]
        result = list(self.g.process_rows(rows))
        self.assertEqual(result[0]["Unit"], "kWh")

    def test_tag_auto_generated_numeric_prefix_fixed(self):
        rows = [{"Name": "123 Var", "Address": "100", "Type": "U16"}]
        result = list(self.g.process_rows(rows))
        tag = result[0]["Tag"]
        self.assertTrue(tag[0].isalpha() or tag.startswith("v_"), f"Bad tag: {tag}")


class TestDetermineInfo1Extended(unittest.TestCase):
    def setUp(self):
        self.g = Generator()

    def test_numeric_code_3(self):
        self.assertEqual(self.g._determine_info1("3"), "3")

    def test_numeric_code_1(self):
        self.assertEqual(self.g._determine_info1("1"), "1")

    def test_empty_string_returns_3(self):
        self.assertEqual(self.g._determine_info1(""), "3")

    def test_none_returns_3(self):
        self.assertEqual(self.g._determine_info1(None), "3")

    def test_unknown_string_returns_3(self):
        logging.disable(logging.CRITICAL)
        self.assertEqual(self.g._determine_info1("bogus"), "3")
        logging.disable(logging.NOTSET)


class TestGenerateTemplate(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmpdir.cleanup()

    def test_input_mode_creates_file(self):
        out = os.path.join(self.tmpdir.name, "tmpl_in.csv")
        generate_template(out, mode="input")
        with open(out) as f:
            content = f.read()
        self.assertIn("Name", content)
        self.assertIn("RegisterType", content)

    def test_definition_mode_creates_file(self):
        out = os.path.join(self.tmpdir.name, "tmpl_def.csv")
        generate_template(out, mode="definition")
        with open(out, encoding="utf-8-sig") as f:
            content = f.read()
        self.assertIn("Modbus", content)

    def test_stdout_mode_no_crash(self):
        import io
        from unittest.mock import patch

        buf = io.StringIO()
        with patch("sys.stdout", buf):
            generate_template(None, mode="input")
        self.assertIn("Name", buf.getvalue())


class TestRunGenerator(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        self.tmpdir.cleanup()
        logging.disable(logging.NOTSET)

    def _csv(self, content="Name,Address,Type\nVar1,100,U16\n"):
        p = os.path.join(self.tmpdir.name, "in.csv")
        with open(p, "w", encoding="utf-8") as f:
            f.write(content)
        return p

    def test_run_generator_with_input_file(self):
        src = self._csv()
        out = os.path.join(self.tmpdir.name, "out.csv")
        config = GeneratorConfig(
            input_file=src,
            output=out,
            manufacturer="ACME",
            model="X1",
        )
        run_generator(config)
        self.assertTrue(os.path.exists(out))

    def test_run_generator_with_input_data(self):
        out = os.path.join(self.tmpdir.name, "out2.csv")
        config = GeneratorConfig(output=out, manufacturer="M", model="Y")
        rows = [{"Name": "V", "Address": "10", "Type": "U16"}]
        run_generator(config, input_data=rows)
        self.assertTrue(os.path.exists(out))

    def test_run_generator_template(self):
        out = os.path.join(self.tmpdir.name, "tmpl.csv")
        config = GeneratorConfig(template=True, output=out)
        run_generator(config)
        self.assertTrue(os.path.exists(out))

    def test_run_generator_no_input_file_logs_error(self):
        config = GeneratorConfig(manufacturer="M", model="X")
        self.assertFalse(run_generator(config))

    def test_run_generator_nonexistent_file_logs_error(self):
        config = GeneratorConfig(input_file="/no/such.csv", manufacturer="M", model="X")
        self.assertFalse(run_generator(config))

    def test_run_generator_semicolon_delimited_input(self):
        p = os.path.join(self.tmpdir.name, "semi.csv")
        with open(p, "w", encoding="utf-8") as f:
            f.write("Name;Address;Type\nVar1;100;U16\n")
        out = os.path.join(self.tmpdir.name, "out_semi.csv")
        config = GeneratorConfig(input_file=p, output=out, manufacturer="M", model="X")
        run_generator(config)
        self.assertTrue(os.path.exists(out))


class TestPeekGenerator(unittest.TestCase):
    def test_non_empty(self):
        has, it = peek_generator([1, 2, 3])
        self.assertTrue(has)
        self.assertEqual(list(it), [1, 2, 3])

    def test_empty_iterable(self):
        has, it = peek_generator([])
        self.assertFalse(has)
        self.assertEqual(list(it), [])

    def test_none_input(self):
        has, it = peek_generator(None)
        self.assertFalse(has)
        self.assertEqual(list(it), [])

    def test_generator_input(self):
        has, it = peek_generator(x for x in range(3))
        self.assertTrue(has)
        self.assertEqual(list(it), [0, 1, 2])

    def test_error_generator_restored(self):
        def error_gen():
            yield 10
            raise ValueError("Generator fault")

        has_data_err, restored_err = peek_generator(error_gen())
        self.assertTrue(has_data_err)
        items = []
        try:
            for item in restored_err:
                items.append(item)
        except ValueError as e:
            self.assertIn("Generator fault", str(e))
        self.assertEqual(items, [10])


class TestDefGenValidationAndEdgeBranches(unittest.TestCase):
    """Consolidated def_gen edge-case tests for validation, normalization, offsets, and CLI."""

    def setUp(self) -> None:
        self.generator = Generator()
        self.tmpdir = tempfile.TemporaryDirectory()
        logging.disable(logging.CRITICAL)

    def tearDown(self) -> None:
        self.tmpdir.cleanup()
        logging.disable(logging.NOTSET)

    def _write(self, name: str, content: str, encoding: str = "utf-8") -> str:
        path = os.path.join(self.tmpdir.name, name)
        with open(path, "w", encoding=encoding, newline="") as f:
            f.write(content)
        return path

    def _make_def_csv(self, rows: list[list[str]]) -> str:
        lines = ["Modbus;Inverter;TestMfr;TestModel;;;;;;;"]
        for row in rows:
            lines.append(";".join(str(x) for x in row))
        return "\n".join(lines) + "\n"

    def test_parse_numeric_variants(self) -> None:
        pn = Generator._parse_numeric
        self.assertAlmostEqual(pn("1/3"), 1 / 3, places=9)
        self.assertAlmostEqual(pn("5/0"), 0.0)
        self.assertAlmostEqual(pn("a/b"), 0.0)
        self.assertAlmostEqual(pn("1/2/3"), 0.0)
        self.assertAlmostEqual(pn("abc/def"), 0.0)
        self.assertAlmostEqual(pn("1,000,000"), 1_000_000.0)
        self.assertAlmostEqual(pn("3,14"), 3.14)
        self.assertAlmostEqual(pn("N/A"), 0.0)

    def test_normalize_address_val_ranges_and_hex(self) -> None:
        self.assertEqual(Generator.normalize_address_val("31657~31658"), "31657")
        self.assertEqual(Generator.normalize_address_val("0x8232 .. 0x82FE"), "33330")
        self.assertEqual(Generator.normalize_address_val("40001 - 40002"), "40001")
        self.assertEqual(Generator.normalize_address_val("30001..30005"), "30001")
        self.assertEqual(Generator.normalize_address_val("0x1F40"), "8000")
        self.assertEqual(Generator.normalize_address_val("1F40h"), "8000")
        self.assertEqual(Generator.normalize_address_val("30,001"), "30001")
        self.assertEqual(Generator.normalize_address_val("-0x10"), "-16")
        self.assertEqual(Generator.normalize_address_val("-10h"), "-16")
        self.assertEqual(Generator.normalize_address_val(100), "100")
        self.assertEqual(Generator.normalize_address_val(None), "None")
        self.assertEqual(Generator.normalize_address_val(""), "")
        self.assertEqual(Generator.normalize_address_val("   "), "")
        self.assertEqual(Generator.normalize_address_val("0xZZ"), "0xZZ")
        self.assertEqual(Generator.normalize_address_val("ZZh"), "ZZh")

        from DefFileGenerator.def_gen import _normalize_address_cached

        self.assertEqual(_normalize_address_cached("0xGHIJK"), "0xGHIJK")

    def test_apply_address_offset_compound_and_warnings(self) -> None:
        logging.disable(logging.NOTSET)
        with self.assertLogs(level="WARNING") as cm:
            res = Generator.apply_address_offset("10", -20, line_num=5, name="test_var")
            self.assertEqual(res, "-10")
            self.assertTrue(
                any(
                    "Line 5: Address offset -20 results in negative address -10 for 'test_var'"
                    in msg
                    for msg in cm.output
                )
            )
        self.assertEqual(Generator.apply_address_offset("0x10_0x20", 5), "21_32")
        self.assertEqual(Generator.apply_address_offset("xyz_qrs", 10), "xyz_qrs")

    def test_calculate_coefficients_extremes(self) -> None:
        self.assertEqual(
            Generator._calculate_coefficients("1/10", "5.5", "2"), ("10.000000", "5.500000")
        )
        self.assertEqual(
            Generator._calculate_coefficients("1", "0", "-1"), ("0.100000", "0.000000")
        )
        self.assertEqual(
            Generator._calculate_coefficients("NaN", "0", "1"), ("10.000000", "0.000000")
        )
        self.assertEqual(
            Generator._calculate_coefficients("inf", "0", "1"), ("10.000000", "0.000000")
        )
        self.assertEqual(
            Generator._calculate_coefficients("1.0", "0.0", "500"), ("1.000000", "0.000000")
        )
        self.assertEqual(
            Generator._calculate_coefficients("1.0", "0.0", "1000"), ("1.000000", "0.000000")
        )
        self.assertEqual(
            Generator._calculate_coefficients("1e308", "0", "100"), ("1.000000", "0.000000")
        )
        a2, b2 = Generator._calculate_coefficients(1e308, -1e308, None)
        self.assertIsInstance(a2, str)
        self.assertIsInstance(b2, str)

    def test_sanitize_csv_field_formulas_and_unicode(self) -> None:
        s = Generator.sanitize_csv_field
        self.assertEqual(s(None), "")
        self.assertEqual(s(123), "123")
        self.assertEqual(s(45.67), "45.67")
        self.assertEqual(s(""), "")
        self.assertEqual(s("hello"), "hello")
        self.assertEqual(s("=SUM(A1)"), "'=SUM(A1)")
        self.assertEqual(s("@EXEC"), "'@EXEC")
        self.assertFalse(s("+42.5").startswith("'"))
        self.assertFalse(s("-3.14").startswith("'"))
        self.assertEqual(s("|cmd"), "'|cmd")
        self.assertEqual(s("\tcmd"), "'\tcmd")
        self.assertEqual(s("\uff1d=trick"), "'\uff1d=trick")
        self.assertEqual(s("  =cmd"), "'  =cmd")
        self.assertEqual(s("\u200b=1+1"), "'\u200b=1+1")
        self.assertEqual(s("\x01Normal Text"), "Normal Text")
        self.assertEqual(s("\x00\x01\x02"), "")
        self.assertEqual(s("\ud800\udfff"), "")
        self.assertEqual(s("=ABC"), "'=ABC")
        self.assertEqual(s("=inf"), "'=inf")
        self.assertEqual(s("+nan"), "'+nan")

    def test_normalize_and_validate_type_variants(self) -> None:
        self.assertEqual(Generator.normalize_type("string"), "STRING")
        self.assertEqual(Generator.normalize_type("string_wb"), "STRING_WB")
        self.assertEqual(Generator.normalize_type("s16"), "I16")
        self.assertEqual(Generator.normalize_type("uint 32"), "U32")
        self.assertEqual(Generator.normalize_type("float32 swap"), "F32_WB")
        self.assertEqual(Generator.normalize_type("string 10"), "STR10")
        self.assertEqual(Generator.normalize_type("str20"), "STR20")
        self.assertEqual(Generator.normalize_type("str100"), "STR100")

    def test_validate_address_and_register_count_edges(self) -> None:
        self.assertFalse(Generator.validate_address("", "INT16"))
        self.assertFalse(Generator.validate_address("INVALID_ADDR", "U16", True))
        self.assertFalse(Generator.validate_address("-10", "U16", True))
        self.assertFalse(Generator.validate_address("invalid_address_parts_x_y_z", "U16"))
        self.assertFalse(
            Generator.validate_address("invalid_address_format_parts_str_xyz", "STRING")
        )
        self.assertFalse(Generator.validate_address("30001_abc", "STRING", strict=True))
        self.assertTrue(Generator.validate_address("30001_16", "STRING"))
        self.assertFalse(Generator.validate_address("30001_0", "STRING"))
        self.assertFalse(Generator.validate_address("30001_-5", "STRING", strict=True))
        self.assertFalse(Generator.validate_address("40001_0", "RAW"))
        self.assertFalse(Generator.validate_address("40001_-4", "RAW"))
        self.assertFalse(Generator.validate_address("40001_3", "RAW"))
        self.assertFalse(Generator.validate_address("40001_-1_8", "BITS"))
        self.assertFalse(Generator.validate_address("40001_0_0", "BITS"))
        self.assertFalse(Generator.validate_address("40001_10_10", "BITS"))
        self.assertFalse(Generator.validate_address("30001_0_def", "BITS", strict=True))
        self.assertFalse(Generator.validate_address("abc_def_ghi", "BITS", strict=True))
        self.assertFalse(Generator.validate_address("30001_1_20", "BITS", strict=True))
        self.assertFalse(Generator.validate_address("70000", "U16", strict=True))
        self.assertTrue(Generator.validate_address("70000", "U16", strict=False))

        self.assertEqual(Generator.get_register_count("STRING", "30001_abc"), 0)
        self.assertEqual(Generator.get_register_count("STR_INVALID", "30001"), 0)
        self.assertEqual(Generator.get_register_count("STRabc", "30001"), 0)

    def test_determine_info1_and_row_helpers(self) -> None:
        from DefFileGenerator.def_gen import RegisterEntry, ValidationIssue

        self.assertEqual(self.generator._determine_info1("2"), "2")
        self.assertEqual(self.generator._determine_info1("4"), "4")
        self.assertEqual(self.generator._determine_info1("holding register"), "3")
        self.assertEqual(self.generator._determine_info1("input register"), "4")
        self.assertEqual(self.generator._determine_info1("read discrete input 0x02"), "2")
        self.assertEqual(self.generator._determine_info1("read input register 0x04"), "4")
        self.assertEqual(self.generator._determine_info1("read coil 0x01"), "1")
        self.assertEqual(self.generator._determine_info1("read holding register 0x03"), "3")

        issues: list[ValidationIssue] = []
        counts: dict[str, int] = {}
        code, ok = self.generator._validate_row_info1(
            "3", line_num=2, strict=True, issues=issues, type_counts=counts
        )
        self.assertTrue(ok)
        self.assertEqual(code, "3")
        self.assertEqual(counts.get("3"), 1)
        self.assertEqual(len(issues), 0)

        code_len, ok_len = self.generator._validate_row_info1(
            "99", line_num=3, strict=False, issues=issues, type_counts=counts
        )
        self.assertTrue(ok_len)
        self.assertEqual(code_len, "99")
        self.assertEqual(issues[-1].severity, "WARNING")

        issues_strict: list[ValidationIssue] = []
        _, ok_strict = self.generator._validate_row_info1(
            "99", line_num=4, strict=True, issues=issues_strict, type_counts=counts
        )
        self.assertFalse(ok_strict)
        self.assertEqual(issues_strict[0].severity, "ERROR")

        tag_issues: list[ValidationIssue] = []
        self.assertFalse(
            self.generator._validate_row_tag(
                "v_test", line_num=5, seen_tags={"v_test": 2}, issues=tag_issues
            )
        )
        self.assertEqual(tag_issues[0].code, "DUPLICATE_TAG")

        type_issues: list[ValidationIssue] = []
        self.assertFalse(
            self.generator._validate_row_type("INVALID_TYPE_XYZ", line_num=6, issues=type_issues)
        )
        self.assertEqual(type_issues[0].code, "INVALID_TYPE")

        addr_issues: list[ValidationIssue] = []
        self.assertFalse(
            self.generator._validate_row_address(
                "70000", "U16", line_num=7, strict=True, issues=addr_issues
            )
        )
        self.assertEqual(addr_issues[0].code, "INVALID_ADDRESS")

        act_issues: list[ValidationIssue] = []
        self.assertFalse(
            self.generator._validate_row_action("99", line_num=8, strict=True, issues=act_issues)
        )
        self.assertEqual(act_issues[0].severity, "ERROR")

        coef_issues: list[ValidationIssue] = []
        row = ["1", "3", "40001", "U16", "", "Test", "test", "nan", "0.0", "V", "4"]
        self.assertFalse(
            self.generator._validate_row_coefs(row, line_num=9, strict=True, issues=coef_issues)
        )
        self.assertEqual(coef_issues[0].code, "INVALID_COEF")

        # Overlap & RegisterEntry & u8/i8 disjoint slices
        entry1 = RegisterEntry(info1="3", address="40001", dtype="U16", name="var1", line_num=2)
        entry2 = RegisterEntry(info1="3", address="40001", dtype="U16", name="var2", line_num=3)
        usage: dict[str, dict[str, object]] = {}
        warned: set[tuple[int, int]] = set()
        self.assertFalse(
            self.generator._check_address_overlap(entry1, address_usage=usage, warned_lines=warned)
        )
        self.assertTrue(
            self.generator._check_address_overlap(entry2, address_usage=usage, warned_lines=warned)
        )
        self.assertFalse(
            self.generator._check_address_overlap("3", "30001", "U16", "Var1", 10, None, None)
        )
        self.assertFalse(
            self.generator._check_address_overlap("3", "30002_0_-1", "BITS", "Var2", 11)
        )

        bits_usage: dict[str, dict[str, object]] = {}
        bits_warned: set[tuple[int, int]] = set()
        self.generator._check_address_overlap(
            "3", "100_0_8", "BITS", "var1", 2, bits_usage, bits_warned
        )
        self.assertFalse(
            self.generator._check_address_overlap(
                "3", "100_8_8", "BITS", "var2", 3, bits_usage, bits_warned
            )
        )
        self.assertTrue(
            self.generator._check_address_overlap(
                "3", "100_4_8", "BITS", "var3", 4, bits_usage, bits_warned
            )
        )

        # BITS without underscore defaults to _0_16
        bits_rows = list(
            self.generator.process_rows(
                [{"name": "BitsVar", "address": "30001", "type": "BITS", "registertype": "Holding"}]
            )
        )
        self.assertEqual(bits_rows[0]["Info2"], "30001_0_16")

        # Duplicate tag warning path
        dup_tag = self.generator._process_name_and_tag(
            "My Name", "custom_tag", 5, {}, {"custom_tag": 2}
        )
        self.assertEqual(dup_tag, "custom_tag")

        # U8 & I8 byte-slice disjoint vs same-slice overlap
        u8_rows = list(
            self.generator.process_rows(
                [
                    {
                        "Name": "RegByte0",
                        "Address": "200_0",
                        "Type": "U8",
                        "RegisterType": "Holding Register",
                    },
                    {
                        "Name": "RegByte1",
                        "Address": "200_1",
                        "Type": "U8",
                        "RegisterType": "Holding Register",
                    },
                ]
            )
        )
        self.assertEqual(len(u8_rows), 2)

        i8_rows = list(
            self.generator.process_rows(
                [
                    {
                        "Name": "RegI8_0",
                        "Address": "300_0",
                        "Type": "I8",
                        "RegisterType": "Holding Register",
                    },
                    {
                        "Name": "RegI8_1",
                        "Address": "300_1",
                        "Type": "I8",
                        "RegisterType": "Holding Register",
                    },
                ]
            )
        )
        self.assertEqual(len(i8_rows), 2)

        logging.disable(logging.NOTSET)
        with self.assertLogs(level="WARNING") as cm_u8:
            u8_dup = list(
                self.generator.process_rows(
                    [
                        {
                            "Name": "RegByte0_A",
                            "Address": "200_0",
                            "Type": "U8",
                            "RegisterType": "Holding Register",
                        },
                        {
                            "Name": "RegByte0_B",
                            "Address": "200_0",
                            "Type": "U8",
                            "RegisterType": "Holding Register",
                        },
                    ]
                )
            )
            self.assertEqual(len(u8_dup), 2)
            self.assertTrue(any("Address overlap detected" in msg for msg in cm_u8.output))

    def test_validate_csv_and_detailed_paths(self) -> None:
        logging.disable(logging.NOTSET)
        with self.assertLogs(level="ERROR"):
            self.assertFalse(self.generator.validate_csv("/no/such/file.csv"))

        bad_hdr = self._write("bad_hdr.csv", "\n")
        with self.assertLogs(level="ERROR"):
            self.assertFalse(self.generator.validate_csv(bad_hdr))

        rep_missing = self.generator.validate_csv_detailed("non_existent_file_path_12345.csv")
        self.assertFalse(rep_missing.is_valid)
        self.assertEqual(rep_missing.issues[0].code, "FILE_NOT_FOUND")

        rep_bad_hdr = self.generator.validate_csv_detailed(bad_hdr)
        self.assertFalse(rep_bad_hdr.is_valid)
        self.assertEqual(rep_bad_hdr.issues[0].code, "INVALID_HEADER")

        overlap_csv = self._write(
            "overlap.csv",
            self._make_def_csv(
                [
                    ["1", "3", "40001", "U32", "", "Var1", "tag1", "1.0", "0.0", "W", "4"],
                    ["2", "3", "40002", "U16", "", "Var2", "tag2", "1.0", "0.0", "W", "4"],
                ]
            ),
        )
        self.assertFalse(self.generator.validate_csv(overlap_csv, strict=True))
        self.assertTrue(self.generator.validate_csv(overlap_csv, strict=False))

        valid_csv = self._write(
            "valid.csv",
            self._make_def_csv(
                [["1", "3", "40001", "U16", "", "Var1", "tag1", "1.0", "0.0", "W", "4"]]
            ),
        )
        self.assertTrue(self.generator.validate_csv(valid_csv))

        empty_rows_csv = self._write(
            "empty_rows.csv",
            "modbusRTU;Inverter;Mfg;Model;;;;;;;\n\n\n1;3;30001;U16;;V1;v1;1;0;V;4\n",
        )
        self.assertTrue(self.generator.validate_csv_detailed(empty_rows_csv).is_valid)

        bad_type_csv = self._write(
            "bad_type.csv",
            self._make_def_csv(
                [["1", "3", "40001", "BADTYPE", "", "Var1", "tag1", "1.0", "0.0", "W", "4"]]
            ),
        )
        self.assertFalse(self.generator.validate_csv(bad_type_csv))

    def test_write_output_csv_streams_and_strict_failures(self) -> None:
        import io
        from unittest.mock import patch

        from DefFileGenerator.def_gen import CSVHeaderConfig

        rows = list(
            self.generator.process_rows(
                [{"Name": "TestVar", "Address": "100", "Type": "U16", "Unit": "V", "Action": "4"}]
            )
        )
        captured = io.StringIO()
        with patch("sys.stdout", captured):
            Generator.write_output_csv(None, iter(rows), "MFR", "MDL")
        self.assertIn("Modbus", captured.getvalue())

        s_io = io.StringIO()
        Generator.write_output_csv(s_io, rows, "ACME", "ModelX", "modbusTCP", "Inverter", "1")
        self.assertIn("ACME", s_io.getvalue())

        # Empty rows with validation_strict=True preserves existing file and returns False
        out_path = os.path.join(self.tmpdir.name, "preserve.csv")
        with open(out_path, "w", encoding="utf-8") as f:
            f.write("original content")
        self.assertFalse(
            self.generator.write_output_csv(
                out_path, [], config=GeneratorConfig(), validation_strict=True
            )
        )
        with open(out_path, encoding="utf-8") as f:
            self.assertEqual(f.read(), "original content")

        # Invalid rows on stream staging with validation_strict=True returns False
        invalid_rows = [
            {
                "Info1": "INVALID_INFO1",
                "Info2": "99999",
                "Info3": "INVALID_TYPE",
                "Info4": "",
                "Name": "test",
                "Tag": "test",
                "CoefA": "1.0",
                "CoefB": "0.0",
                "Unit": "",
                "Action": "4",
            }
        ]
        self.assertFalse(
            self.generator.write_output_csv(
                io.StringIO(),
                invalid_rows,
                config=CSVHeaderConfig(manufacturer="Mfg", model="Mod"),
                validation_strict=True,
            )
        )

        # Non-OSError exception is re-raised
        with patch("csv.writer", side_effect=RuntimeError("Unexpected internal error")):
            with self.assertRaisesRegex(RuntimeError, "Unexpected internal error"):
                self.generator.write_output_csv(
                    os.path.join(self.tmpdir.name, "fail.csv"), [], config=CSVHeaderConfig()
                )

    def test_generate_template_and_run_generator_edges(self) -> None:
        from unittest.mock import patch

        from DefFileGenerator.def_gen import WebdynDefConfig

        cfg_none = WebdynDefConfig(
            input_file=None, output_file=None, manufacturer="Mfg", model="Mod"
        )
        self.assertIsNone(cfg_none.input_file)
        cfg_empty = WebdynDefConfig(manufacturer="Mfg", model="Mod", input_file="", output_file="")
        self.assertEqual(cfg_empty.input_file, "")
        cfg_gen_empty = GeneratorConfig(input_file="", output="")
        self.assertEqual(cfg_gen_empty.output, "")

        # generate_template refuses creating missing dirs or overwriting non-dir parent
        missing = os.path.join(self.tmpdir.name, "missing")
        self.assertFalse(generate_template(os.path.join(missing, "test_template.csv")))
        self.assertFalse(os.path.exists(missing))
        parent = os.path.join(self.tmpdir.name, "file-not-directory")
        with open(parent, "xb") as stream:
            stream.write(b"preserve")
        self.assertFalse(generate_template(os.path.join(parent, "test_template.csv")))

        with patch("DefFileGenerator.def_gen.staged_text_output", side_effect=OSError("Disk full")):
            self.assertFalse(
                generate_template(os.path.join(self.tmpdir.name, "oserr.csv"), mode="input")
            )

        # Same input and output path
        same_file = self._write("same.csv", "Name,Address,Type\nV,100,U16\n")
        self.assertFalse(run_generator(GeneratorConfig(input_file=same_file, output=same_file)))

        # Template with input_data uses definition mode
        tmpl_out = os.path.join(self.tmpdir.name, "tmpl_def.csv")
        run_generator(
            GeneratorConfig(output=tmpl_out, template=True, template_mode="input"),
            input_data=iter([{"dummy": "row"}]),
        )
        with open(tmpl_out, encoding="utf-8") as f:
            self.assertIn("Modbus;Inverter;SampleManufacturer;SampleModel", f.read())

        # csv.Sniffer error fallback
        sniff_in = self._write("sniff_fail.csv", "Name,Tag,Address\nVar1,tag1,30001\n")
        sniff_out = os.path.join(self.tmpdir.name, "out_sniff.csv")
        import csv as _csv

        with patch("csv.Sniffer.sniff", side_effect=_csv.Error("Sniff failed")):
            self.assertTrue(run_generator(GeneratorConfig(input_file=sniff_in, output=sniff_out)))

        # run_generator handles OS error on bad output path
        with patch("logging.error") as mock_err:
            run_generator(
                GeneratorConfig(
                    input_file="invalid.csv",
                    output="/invalid/path/out.csv",
                    manufacturer="M",
                    model="X",
                ),
                input_data=iter([{"Name": "V", "Address": "100", "Type": "U16"}]),
            )
            mock_err.assert_called()

    def test_def_gen_main_cli_paths(self) -> None:
        import csv as _csv
        import sys
        from unittest.mock import patch

        from DefFileGenerator.def_gen import main as def_gen_main

        tmpl_out = os.path.join(self.tmpdir.name, "cli_tmpl.csv")
        with patch.object(
            sys,
            "argv",
            ["def_gen.py", "-o", tmpl_out, "--template", "--template-mode", "definition"],
        ):
            def_gen_main()
        with open(tmpl_out, encoding="utf-8") as f:
            self.assertIn("Modbus", f.read())

        inp = os.path.join(self.tmpdir.name, "cli_in.csv")
        out = os.path.join(self.tmpdir.name, "cli_out.csv")
        with open(inp, "w", encoding="utf-8", newline="") as f:
            writer = _csv.DictWriter(f, fieldnames=["Name", "Address", "Type"])
            writer.writeheader()
            writer.writerow({"Name": "V1", "Address": "100", "Type": "U16"})
        with patch.object(
            sys, "argv", ["def_gen.py", inp, "-o", out, "--manufacturer", "ACME", "--model", "M1"]
        ):
            def_gen_main()
        self.assertTrue(os.path.exists(out))

        with patch.object(sys, "argv", ["def_gen.py", "--help"]):
            with self.assertRaises(SystemExit) as cm_help:
                def_gen_main()
            self.assertEqual(cm_help.exception.code, 0)

        with patch.object(sys, "argv", ["def_gen.py"]):
            with self.assertRaises(SystemExit) as cm_fail:
                def_gen_main()
            self.assertEqual(cm_fail.exception.code, 1)


if __name__ == "__main__":
    unittest.main()
