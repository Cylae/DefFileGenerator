import json
import os
import tempfile
import unittest
from pathlib import Path
from typing import Any

import pytest

try:
    from openpyxl import Workbook

    HAS_OPENPYXL = True
except ImportError:
    HAS_OPENPYXL = False

try:
    from reportlab.lib.pagesizes import letter
    from reportlab.pdfgen import canvas  # noqa: F401
    from reportlab.platypus import SimpleDocTemplate, Table, TableStyle

    HAS_REPORTLAB = True
except ImportError:
    HAS_REPORTLAB = False

from DefFileGenerator.batch_parser import BatchModbusParser
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.extractor import ExtractionError, Extractor, peek_generator


class TestExtractor(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmpdir = self._tmp.name
        self.extractor = Extractor()
        self.excel_file = os.path.join(self.tmpdir, "test_registers.xlsx")
        self.pdf_file = os.path.join(self.tmpdir, "test_registers.pdf")
        self.mapping_file = os.path.join(self.tmpdir, "test_mapping.json")

        # Create dummy Excel
        if HAS_OPENPYXL:
            wb = Workbook()
            ws = wb.active
            ws.title = "Registers"
            ws.append(["Reg Addr", "Description", "Data Type", "Unit"])
            ws.append(["0x0001", "Voltage", "Uint16", "V"])
            ws.append(["0x0002", "Current", "Int32", "A"])
            ws.append(["40001", "Power", "Float32", "W"])
            wb.save(self.excel_file)

        # Create dummy PDF
        if HAS_REPORTLAB:
            doc = SimpleDocTemplate(self.pdf_file, pagesize=letter)
            data = [["Address", "Name", "Type"], ["1000", "Temp", "U16"], ["1001", "Humid", "U16"]]
            t = Table(data)
            t.setStyle(
                TableStyle(
                    [
                        ("GRID", (0, 0), (-1, -1), 1, (0, 0, 0)),
                    ]
                )
            )
            elements = [t]
            doc.build(elements)

    def tearDown(self):
        self._tmp.cleanup()

    def test_peek_generator(self):
        gen = (i for i in range(3))
        has_data, new_gen = peek_generator(gen)
        self.assertTrue(has_data)
        self.assertEqual(list(new_gen), [0, 1, 2])

        empty_gen = (i for i in range(0))
        has_data, new_gen = peek_generator(empty_gen)
        self.assertFalse(has_data)
        self.assertEqual(list(new_gen), [])

    def test_normalize_type(self):
        self.assertEqual(Extractor.normalize_type("Uint16"), "U16")
        self.assertEqual(Extractor.normalize_type("Int32"), "I32")
        self.assertEqual(Extractor.normalize_type("Float32"), "F32")
        self.assertEqual(Extractor.normalize_type("unsigned int 16"), "U16")
        self.assertEqual(Extractor.normalize_type("U32 swap"), "U32_WB")
        self.assertEqual(Extractor.normalize_type("I16_B"), "I16_B")
        self.assertEqual(Extractor.normalize_type("F64 big endian"), "F64_WB")

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_extract_from_excel(self):
        if not os.path.exists(self.excel_file):
            self.skipTest("Excel file not created")
        data = [list(table) for table in self.extractor.extract_from_excel(self.excel_file)]
        self.assertEqual(len(data), 1)
        self.assertEqual(len(data[0]), 3)
        self.assertEqual(str(data[0][0]["Reg Addr"]), "0x0001")

    @unittest.skipUnless(HAS_OPENPYXL, "openpyxl not installed")
    def test_map_and_clean_excel(self):
        if not os.path.exists(self.excel_file):
            self.skipTest("Excel file not created")
        raw_data = self.extractor.extract_from_excel(self.excel_file)
        self.extractor.mapping = {"Address": "Reg Addr", "Name": "Description", "Type": "Data Type"}
        mapped = list(self.extractor.map_and_clean(raw_data))
        self.assertEqual(len(mapped), 3)
        self.assertEqual(mapped[0]["Address"], "1")
        self.assertEqual(mapped[0]["Name"], "Voltage")
        self.assertEqual(mapped[0]["Type"], "U16")

    def test_fuzzy_mapping(self):
        raw_data = [[{"Register Address": "0x10", "Variable Name": "Test", "Data Type": "Uint16"}]]
        mapped = list(self.extractor.map_and_clean(raw_data))
        self.assertEqual(mapped[0]["Address"], "16")
        self.assertEqual(mapped[0]["Name"], "Test")
        self.assertEqual(mapped[0]["Type"], "U16")

    def test_pdf_page_validation(self):
        # Extractors return iterators; exhausting one for a missing PDF yields 0 tables.
        tables = list(self.extractor.extract_from_pdf("nonexistent.pdf", pages="1,2,3"))
        self.assertEqual(tables, [])

    def test_peek_generator_empty(self):
        from DefFileGenerator.def_gen import peek_generator

        has_data, it = peek_generator([])
        self.assertFalse(has_data)
        self.assertEqual(list(it), [])

    def test_peek_generator_with_data(self):
        from DefFileGenerator.def_gen import peek_generator

        has_data, it = peek_generator([1, 2, 3])
        self.assertTrue(has_data)
        self.assertEqual(list(it), [1, 2, 3])

    def test_process_row_edge_cases(self):
        # We test the internal `process_row` by passing edge-case rows through `map_and_clean`
        # Extractor.map_and_clean expects an iterable of iterables (tables)
        # We will create one table with various rows that trigger edge cases.
        raw_data = [
            [
                # 1. Missing Name and Address -> Skipped
                {"Data Type": "U16"},
                # 2. Missing Type -> Defaults to U16, missing RegisterType -> Holding Register
                {"Address": "100", "Name": "Default Type Test"},
                # 3. BITS type with StartBit and Length
                {
                    "Address": "101",
                    "Name": "Bits Test 1",
                    "Type": "BITS",
                    "StartBit": "2",
                    "Length": "4",
                },
                # 4. BITS type with StartBit only
                {"Address": "102", "Name": "Bits Test 2", "Type": "BITS", "StartBit": "3"},
                # 5. STRING type with Length
                {"Address": "103", "Name": "String Test", "Type": "STRING", "Length": "10"},
                # 6. Pre-existing underscore in Address -> No suffix appended
                {
                    "Address": "104_1_2",
                    "Name": "Underscore Bits Test",
                    "Type": "BITS",
                    "StartBit": "3",
                    "Length": "4",
                },
                {
                    "Address": "105_10",
                    "Name": "Underscore String Test",
                    "Type": "STRING",
                    "Length": "20",
                },
                # 7. Factor normalization
                {"Address": "106", "Name": "Factor Test", "Factor": "0.5"},
            ]
        ]

        # We need to set up Extractor mapping so it finds the columns properly
        # Or rely on standard column detection which is already good enough for Address, Name, Type, StartBit, Length, Factor
        extractor = Extractor()

        # We need an explicit mapping or standard columns:
        # The standard column mappings should pick up "Address", "Name", "Type", "StartBit", "Length", "Factor"
        mapped = list(extractor.map_and_clean(raw_data))

        # Check that row 1 (missing name/addr) was skipped
        # So we expect exactly 7 mapped rows in total
        self.assertEqual(len(mapped), 7)

        # 2. Default Type and Default RegisterType
        self.assertEqual(mapped[0]["Address"], "100")
        self.assertEqual(mapped[0]["Type"], "U16")
        self.assertEqual(mapped[0]["RegisterType"], "Holding Register")

        # 3. BITS type with StartBit and Length
        self.assertEqual(mapped[1]["Address"], "101_2_4")
        self.assertEqual(mapped[1]["Type"], "BITS")

        # 4. BITS type with StartBit only -> Length defaults to 1
        self.assertEqual(mapped[2]["Address"], "102_3_1")

        # 5. STRING type with Length
        self.assertEqual(mapped[3]["Address"], "103_10")
        self.assertEqual(mapped[3]["Type"], "STRING")

        # 6. Pre-existing underscore in Address
        self.assertEqual(mapped[4]["Address"], "104_1_2")
        self.assertEqual(mapped[5]["Address"], "105_10")

        # 7. Factor normalization -> 0.5 is parsed as float then string
        self.assertEqual(mapped[6]["Address"], "106")
        self.assertEqual(mapped[6]["Factor"], "0.5")

    def test_gain_column_is_inverted_into_factor(self):
        # Manufacturer tables (Huawei-style) express a divisor "Gain" rather than
        # a direct multiplier. Factor (CoefA) must be its reciprocal.
        raw_data = [
            [
                {"Address": "30073", "Name": "Rated power (Pn)", "Type": "U32", "Gain": "1000"},
            ]
        ]
        mapped = list(self.extractor.map_and_clean(raw_data))
        self.assertEqual(len(mapped), 1)
        self.assertAlmostEqual(float(mapped[0]["Factor"]), 0.001)

    def test_explicit_factor_column_takes_precedence_over_gain(self):
        raw_data = [
            [
                {"Address": "1", "Name": "Test", "Type": "U16", "Factor": "2", "Gain": "1000"},
            ]
        ]
        mapped = list(self.extractor.map_and_clean(raw_data))
        self.assertEqual(float(mapped[0]["Factor"]), 2.0)

    def test_read_write_column_maps_to_action(self):
        raw_data = [
            [
                {"Address": "30070", "Name": "Model ID", "Type": "U16", "Read/ Write": "RO"},
                {"Address": "47100", "Name": "Setting", "Type": "U16", "Read/ Write": "RW"},
            ]
        ]
        mapped = list(self.extractor.map_and_clean(raw_data))
        self.assertEqual(mapped[0]["Action"], "RO")
        self.assertEqual(mapped[1]["Action"], "RW")

    def test_string_quantity_column_is_doubled_to_byte_length(self):
        # A "Quantity" header expresses a register (16-bit word) count; the
        # WebdynSunPM STRING address suffix must be a byte length (2x).
        raw_data = [
            [
                {"Address": "30000", "Name": "Model", "Type": "STR", "Quantity": "15"},
            ]
        ]
        mapped = list(self.extractor.map_and_clean(raw_data))
        self.assertEqual(mapped[0]["Address"], "30000_30")
        self.assertEqual(mapped[0]["Type"], "STRING")

    def test_length_column_is_not_doubled(self):
        # A plain "Length" header is already assumed to be a byte length and
        # must NOT be doubled (distinct from "Quantity"/"Count").
        raw_data = [
            [
                {"Address": "103", "Name": "String Test", "Type": "STRING", "Length": "10"},
            ]
        ]
        mapped = list(self.extractor.map_and_clean(raw_data))
        self.assertEqual(mapped[0]["Address"], "103_10")


if __name__ == "__main__":
    unittest.main()


class TestExtractorUncoveredEdgeCases(unittest.TestCase):
    def test_extract_excel_missing_dependency(self):
        extractor = Extractor()
        import DefFileGenerator.extractor as ext_mod

        old_val = ext_mod.HAS_OPENPYXL
        try:
            ext_mod.HAS_OPENPYXL = False
            tables = list(extractor.extract_from_excel("dummy.xlsx"))
            self.assertEqual(len(tables), 0)
        finally:
            ext_mod.HAS_OPENPYXL = old_val

    def test_extract_pdf_missing_dependency(self):
        extractor = Extractor()
        import DefFileGenerator.extractor as ext_mod

        old_val = ext_mod.HAS_PDFPLUMBER
        try:
            ext_mod.HAS_PDFPLUMBER = False
            tables = list(extractor.extract_from_pdf("dummy.pdf"))
            self.assertEqual(len(tables), 0)
        finally:
            ext_mod.HAS_PDFPLUMBER = old_val

    def test_extract_xml_missing_dependency(self):
        extractor = Extractor()
        import DefFileGenerator.extractor as ext_mod

        old_val = ext_mod.HAS_DEFUSEDXML
        try:
            ext_mod.HAS_DEFUSEDXML = False
            tables = list(extractor.extract_from_xml("dummy.xml"))
            self.assertEqual(len(tables), 0)
        finally:
            ext_mod.HAS_DEFUSEDXML = old_val

    def test_infer_table_columns_continuation(self):
        """Verifies content-based column inference for headerless continuation tables."""
        raw_table = [
            ["29", "Subpackage 7 info", "RO", "U3 2", "", "30124", "2", "Notes"],
            ["30", "Subpackage 8 info", "RO", "U3 2", "", "30126", "2", "Notes"],
        ]
        inferred = Extractor._infer_table_columns(raw_table)
        self.assertIsNotNone(inferred)
        self.assertIn("Address", inferred)
        self.assertIn("Type", inferred)
        self.assertIn("Name", inferred)
        self.assertEqual(inferred[5], "Address")
        self.assertEqual(inferred[3], "Type")

    def test_normalize_type_kerning_and_variants(self):
        """Verifies normalization handles PDF kerning artifacts and signed/swap variants."""
        self.assertEqual(Extractor.normalize_type("u1 6"), "U16")
        self.assertEqual(Extractor.normalize_type("u 3 2"), "U32")
        self.assertEqual(Extractor.normalize_type("bitfield 16"), "U16")
        self.assertEqual(Extractor.normalize_type("Bitfield1 6"), "U16")
        self.assertEqual(Extractor.normalize_type("str*30"), "STR30")
        self.assertEqual(Extractor.normalize_type("s16"), "I16")
        self.assertEqual(Extractor.normalize_type("s32"), "I32")
        self.assertEqual(Extractor.normalize_type("u32 swap"), "U32_WB")
        self.assertEqual(Extractor.normalize_type("unsigned int 16"), "U16")


def test_modbus_address_is_a_field_and_not_a_protocol_header(tmp_path: Path) -> None:
    source = tmp_path / "registers.csv"
    source.write_text("Modbus Address;Name;Type;Factor\n0;Meter;FLOAT;1.0\n", encoding="utf-8")
    parser = Extractor()
    rows = list(parser.map_and_clean(parser.extract_from_csv(str(source))))
    assert [(r["Address"], r["Type"]) for r in rows] == [("0", "F32")]


@pytest.mark.parametrize(
    "content",
    [
        "Modbus;Meter;Virtual;Manual;;;;;;;\n1;4;0;U16;;V;;1;0;V;4\n2;4;1;U16;;A;;1;0;A\n",
        "Modbus;Meter;Virtual;Manual;;;;;;;\n1;4;0;U16;;V;;1;0;V;4;EXTRA\n",
        'Address,Name,Type\n0,First,U16\n1,"broken,U16\n2,Last,U16\n',
        "Address,Name,Type,Address\n0,First,U16,1\n",
    ],
)
def test_malformed_csv_records_fail_closed(tmp_path: Path, content: str) -> None:
    source = tmp_path / "registers.csv"
    source.write_text(content, encoding="utf-8")
    parser = Extractor()
    with pytest.raises(ExtractionError, match="CSV parsing failed"):
        list(parser.map_and_clean(parser.extract_from_csv(str(source))))


@pytest.mark.parametrize("section", [None, "registers", "input_registers"])
def test_mixed_json_aliases_keep_type_fc_and_scale(tmp_path: Path, section: str | None) -> None:
    source = tmp_path / "registers.json"
    records = [
        {
            "name": "First",
            "address": 0,
            "data_type": "I32",
            "function_code": 4,
            "scale_factor": 0.1,
        },
        {"Name": "Second", "Address": 2, "Type": "F32", "RegisterType": "4", "Factor": 3},
    ]
    source.write_text(json.dumps({section: records} if section else records), encoding="utf-8")
    parser = Extractor()
    rows = Generator().process_rows(parser.map_and_clean(parser.extract_from_json(str(source))))
    assert [(r["Info1"], r["Info2"], r["Info3"], r["CoefA"]) for r in rows] == [
        ("4", "0", "I32", "0.100000"),
        ("4", "2", "F32", "3.000000"),
    ]


@pytest.mark.parametrize(
    "item",
    [
        '{"address":1,"name":"A","Type":[]}',
        '{"address":1,"name":"A","scale_factor":NaN}',
        '{"address":1,"name":"A","factor":1e999}',
        '{"address":1,"name":"A","factor":true}',
        '{"address":1,"name":"A","address":2}',
        '{"address":1,"name":"A","Address":2}',
        '{"address":false,"name":"A"}',
        "null",
    ],
)
def test_json_invalid_values_abort_instead_of_defaulting(tmp_path: Path, item: str) -> None:
    source = tmp_path / "registers.json"
    source.write_text('[{"address":0,"name":"Good"},' + item + "]", encoding="utf-8")
    parser = Extractor()
    with pytest.raises(ExtractionError):
        list(parser.map_and_clean(parser.extract_from_json(str(source))))


@pytest.mark.parametrize(
    ("high", "low", "expected"), [(0, 0, "0"), ("FF", 0, "65280"), (0, "0A", "10")]
)
def test_address_octets_preserve_numeric_zero(high, low, expected):
    row = {"HighByte": high, "LowByte": low, "Name": "Meter", "Type": "U16"}
    assert [r["Address"] for r in Extractor().map_and_clean([[row]])] == [expected]


def test_excel_formula_pins_the_referenced_cell(tmp_path: Path) -> None:
    source = tmp_path / "references.xlsx"
    book = Workbook()
    book.active.append(["Address", "Name", "Type", "Base"])
    book.active.append([10, "A", "U16", 200])
    book.active.append(["=D2+1", "B", "U16", 300])
    book.active.append(["=A2+2", "C", "U16", 400])
    book.save(source)
    parser = Extractor()
    rows = parser.map_and_clean(parser.extract_from_excel(str(source)))
    assert [r["Address"] for r in rows] == ["10", "201", "12"]


def test_excel_formula_recovery_error_is_not_silently_discarded(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import openpyxl

    source = tmp_path / "uncached.xlsx"
    book = Workbook()
    book.active.append(["Address", "Name", "Type"])
    book.active.append([10, "A", "U16"])
    book.active.append(["=A2+1", "B", "U16"])
    book.save(source)
    load = openpyxl.load_workbook

    def fail_formulas(*args, **kwargs):
        if not kwargs.get("data_only"):
            raise OSError("read failure")
        return load(*args, **kwargs)

    monkeypatch.setattr(openpyxl, "load_workbook", fail_formulas)
    parser = Extractor()
    with pytest.raises(ExtractionError, match="formula"):
        list(parser.map_and_clean(parser.extract_from_excel(str(source))))


def test_batch_accepts_delimited_text_but_ignores_notes(tmp_path: Path) -> None:
    (tmp_path / "notes.txt").write_text("Notes only", encoding="utf-8")
    for suffix in (".txt", ".tsv"):
        (tmp_path / f"map{suffix}").write_text("Address\tName\tType\n0\tA\tU16", encoding="utf-16")
    assert [p.name for p in BatchModbusParser().discover_files(tmp_path)] == ["map.tsv", "map.txt"]


def test_diagnostics_cover_dropped_normalized_and_disabled_rows() -> None:
    parser = Extractor()
    parser.diagnostics = []
    records = [
        {"Address": "", "Name": "No address"},
        {"Address": "0x0001", "Name": "Battery", "Type": "FLOAT", "Gain": "10"},
        {"Address": "3", "Name": "Reserved", "Type": "U16"},
    ]
    assert [r["Address"] for r in parser.map_and_clean([records], address_offset=-1)] == ["0", "2"]
    codes = {(d["line"], d["code"], d["field"]) for d in parser.diagnostics}
    assert (2, "row_skipped", "Address") in codes
    assert (3, "normalized", "Type") in codes
    assert (3, "normalized", "Address") in codes
    assert (3, "ADDRESS_OFFSET", "Address") in codes
    assert (3, "normalized", "Factor") in codes
    assert (4, "reserved", "Action") in codes
    assert all(d["message"] for d in parser.diagnostics)


def test_json_optional_fields_after_header_sample_are_preserved(tmp_path: Path) -> None:
    source = tmp_path / "registers.json"
    records = [{"address": i, "name": f"Signal {i}"} for i in range(50)]
    records.append(
        {"address": 50, "name": "Last", "data_type": "I32", "scale_factor": 0.1, "function_code": 4}
    )
    source.write_text(json.dumps(records), encoding="utf-8")
    parser = Extractor()
    row = list(parser.map_and_clean(parser.extract_from_json(str(source))))[-1]
    assert (row["Address"], row["Type"], row["Factor"], row["RegisterType"]) == (
        "50",
        "I32",
        "0.1",
        4,
    )


def test_json_mixed_bank_and_flat_list_does_not_drop_registers(tmp_path: Path) -> None:
    source = tmp_path / "registers.json"
    source.write_text(
        '{"coils":[{"Address":0,"Name":"A"}],"registers":[{"Address":1,"Name":"B"}]}',
        encoding="utf-8",
    )
    parser = Extractor()
    with pytest.raises(ExtractionError, match="mix"):
        list(parser.map_and_clean(parser.extract_from_json(str(source))))


@pytest.mark.parametrize(
    ("field", "value"),
    [
        ("Gain", "NaN"),
        ("Gain", "0"),
        ("Gain", "1e-9999"),
        ("ScaleFactor", "Infinity"),
        ("Offset", "-inf"),
        ("Factor", "1e999"),
        ("Gain", "1e-320"),
        ("Factor", True),
    ],
)
def test_nonfinite_register_fields_cannot_default_to_unity(field, value):
    with pytest.raises(ExtractionError, match=field):
        list(Extractor().map_and_clean([[{"Address": 1, "Name": "Energy", field: value}]]))


@pytest.mark.parametrize("offset", [True, 1.5, None, 65536, -65536])
def test_extractor_rejects_invalid_address_offsets(offset):
    with pytest.raises(ExtractionError, match="offset"):
        list(Extractor().map_and_clean([[{"Address": 1, "Name": "Energy"}]], offset))


def test_unresolved_excel_formula_does_not_reuse_prior_row(tmp_path: Path) -> None:
    source = tmp_path / "unresolved.xlsx"
    book = Workbook()
    book.active.append(["Address", "Name", "Type"])
    book.active.append([10, "A", "U16"])
    book.active.append(["=D20+1", "B", "U16"])
    book.save(source)
    parser = Extractor()
    with pytest.raises(ExtractionError, match="reference"):
        list(parser.map_and_clean(parser.extract_from_excel(str(source))))


def test_json_sections_bind_function_codes():
    import pytest

    from DefFileGenerator.extractor import ExtractionError, _json_register

    for value in (None, "", 4, "FC04"):
        assert _json_register({"function_code": value}, "4")["RegisterType"] == "4"
    for value in (3, "FC06", "invalid"):
        with pytest.raises(ExtractionError):
            _json_register({"function_code": value}, "4")


def test_malformed_scaling_is_not_replaced_by_unity():
    import pytest

    from DefFileGenerator.extractor import ExtractionError, Extractor

    for factor in ("NaN", "1/0", "1e-9999", "oops"):
        with pytest.raises(ExtractionError):
            list(Extractor().map_and_clean([[{"Address": 1, "Name": "Meter", "Factor": factor}]]))


def test_explicit_not_applicable_gain_is_reported():
    parser = Extractor()
    parser.diagnostics = []
    [row] = parser.map_and_clean([[{"Address": 0, "Name": "Serial", "Type": "U16", "Gain": "N/A"}]])
    assert row["Address"] == "0"
    assert any(
        event["field"] == "Gain" and event["code"] == "NOT_APPLICABLE"
        for event in parser.diagnostics
    )


def test_register_data_never_changes_section_function_code() -> None:
    table = [
        {"Address": "", "Name": "Function Code 0x04"},
        {"Address": "0x0102", "Name": "Function state", "Type": "U16"},
        {"Address": 43, "Name": "Explicit", "RegisterType": "Holding Register"},
        {"Address": 44, "Name": "Last"},
    ]
    rows = Generator(strict=True).process_rows(Extractor().map_and_clean([table]))
    assert [(r["Info1"], r["Info2"]) for r in rows] == [("4", "258"), ("3", "43"), ("4", "44")]


@pytest.mark.parametrize("heading", ["FC", "Function Code", "Register Type"])
def test_excel_section_is_only_a_default_for_blank_codes(tmp_path: Path, heading: str) -> None:
    source = tmp_path / "section.xlsx"
    book = Workbook()
    book.active.append(["Function Code 0x04 - Input Registers"])
    book.active.append(["Address", "Name", "Type", heading])
    book.active.append([0, "First", "U16", 3])
    book.active.append([1, "Second", "U16", None])
    book.save(source)
    parser = Extractor()
    rows = parser.map_and_clean(parser.extract_from_excel(str(source)))
    assert [r["Info1"] for r in Generator(strict=True).process_rows(rows)] == ["3", "4"]


@pytest.mark.parametrize("code", [0, "0", False, True, 99, "FC00", "0x0400"])
def test_invalid_fc_cannot_inherit_a_register_bank(code) -> None:
    with pytest.raises(ExtractionError, match="function code"):
        list(Extractor().map_and_clean([[{"Address": 0, "Name": "A", "FC": code}]]))


@pytest.mark.parametrize("address", ["10,5", "1,2,3", "12,foo"])
def test_ambiguous_register_addresses_are_not_truncated(address: str) -> None:
    with pytest.raises(ExtractionError, match="address"):
        list(Extractor().map_and_clean([[{"Address": address, "Name": "A"}]]))


def test_decimal_comma_divisor_matches_decimal_point() -> None:
    table = [
        {"Address": n, "Name": f"M{n}", "ScaleFactor": s} for n, s in enumerate(["0,1", "0.1"])
    ]
    rows = Generator(strict=True).process_rows(Extractor().map_and_clean([table]))
    assert [r["CoefA"] for r in rows] == ["10.000000", "10.000000"]


@pytest.mark.parametrize("value", ["1e-9999", "1e-320", "1/Infinity"])
def test_invalid_scale_divisors_cannot_turn_into_unity(value: str) -> None:
    with pytest.raises(ExtractionError, match="ScaleFactor"):
        list(Extractor().map_and_clean([[{"Address": 0, "Name": "A", "ScaleFactor": value}]]))


def test_json_underflow_cannot_become_explicit_zero(tmp_path: Path) -> None:
    source = tmp_path / "underflow.json"
    source.write_text('[{"address":1,"name":"A","factor":1e-9999}]', encoding="utf-8")
    parser = Extractor()
    with pytest.raises(ExtractionError, match="numeric"):
        list(parser.map_and_clean(parser.extract_from_json(str(source))))


def test_oversized_sheet_does_not_discard_trailing_gain(tmp_path: Path, monkeypatch) -> None:
    source = tmp_path / "wide.xlsx"
    book = Workbook()
    book.active.append(["Address", "Name", "Type"] + [None] * 97 + ["Gain"])
    book.active.append([0, "First", "U16"] + [None] * 97 + [10])
    book.save(source)
    monkeypatch.setattr("DefFileGenerator.extractor.MAX_EXCEL_SHEET_CELLS", 200)
    parser = Extractor()
    with pytest.raises(ExtractionError, match="maximum expanded worksheet size"):
        list(parser.map_and_clean(parser.extract_from_excel(str(source))))


def test_failed_sheet_cannot_produce_a_partial_workbook(tmp_path: Path) -> None:
    from DefFileGenerator.excel_modbus_extractor import ExcelModbusExtractor

    source = tmp_path / "bad-gain.xlsx"
    book = Workbook()
    for sheet, gain in [(book.active, 10), (book.create_sheet(), 0)]:
        sheet.append(["Address", "Name", "Type", "Gain"])
        sheet.append([0, "First", "U16", gain])
    book.save(source)
    with pytest.raises(ExtractionError, match="Gain"):
        ExcelModbusExtractor().parse_workbook(source)


def test_failed_pdf_table_cannot_produce_a_partial_document(monkeypatch) -> None:
    from DefFileGenerator.pdf_parser import PDFModbusParser

    def broken():
        yield {"Address": "1", "Name": "Second"}
        raise ExtractionError("incomplete table")

    parser = PDFModbusParser()
    tables = [iter([{"Address": "0", "Name": "First"}]), broken()]
    monkeypatch.setattr(parser, "extract_from_pdf", lambda *args, **kwargs: iter(tables))
    with pytest.raises(ExtractionError, match="incomplete table"):
        parser.extract_tables("manual.pdf")


def test_extractor_disambiguates_format_datatype_from_access_type() -> None:
    ext = Extractor()
    rows = [
        {
            "MODBUS Register": "40100",
            "Parameter": "V1",
            "Description": "Phase 1 Voltage",
            "Format": "32 bit FP",
            "Type": "R",
            "Units": "V",
        },
        {
            "MODBUS Register": "40102",
            "Parameter": "P_Limit",
            "Description": "Power Limit",
            "Format": "Unsigned 16 bits",
            "Type": "R/W",
            "Units": "W",
        },
    ]
    mapped = list(ext.map_and_clean([rows]))
    assert len(mapped) == 2
    assert mapped[0]["Type"] == "F32"
    assert mapped[0]["Action"] == "R"
    assert mapped[1]["Type"] == "U16"
    assert mapped[1]["Action"] == "R/W"


def test_map_and_clean_bits_ignores_register_length_and_str_n_handles_word_length() -> None:
    ext = Extractor()
    # BITS without StartBit ignores register-count Length -> _0_16
    bits_rows = [[{"Address": "40001", "Name": "FaultWord", "Type": "BITS", "Length": "1"}]]
    assert list(ext.map_and_clean(bits_rows))[0]["Address"] == "40001_0_16"

    # BITS without StartBit but explicit Bit Length header honors bit count
    bits_explicit = [[{"Address": "40001", "Name": "Slice", "Type": "BITS", "Bit Length": "8"}]]
    assert list(ext.map_and_clean(bits_explicit))[0]["Address"] == "40001_0_8"

    # Explicit STR16 with Length=8 (register count = 16 // 2) emits 40010_16
    str_rows = [[{"Address": "40010", "Name": "Serial", "Type": "STR16", "Length": "8"}]]
    assert list(ext.map_and_clean(str_rows))[0]["Address"] == "40010_16"

    # Plain STRING + Length remains unchanged
    plain_str = [[{"Address": "103", "Name": "Model", "Type": "STRING", "Length": "10"}]]
    assert list(ext.map_and_clean(plain_str))[0]["Address"] == "103_10"


def test_evaluate_formula_cell_direct_ref_and_preserves_unsupported() -> None:
    evaluated = [
        ["Address", "Name", "Notes"],
        [100, "Voltage", "=SUM(A1:A2)"],
        ["=A2", "Copy", "=B10"],
        ["=$A$2", "AbsCopy", "=C2"],
    ]
    assert Extractor._evaluate_formula_cell("=A2", evaluated) == 100
    assert Extractor._evaluate_formula_cell("=$A$2", evaluated) == 100
    assert Extractor._evaluate_formula_cell("=SUM(A1:A2)", evaluated) == "=SUM(A1:A2)"
    # Unresolved prose/out-of-bounds cell reference preserves leading '=' and does not raise
    assert Extractor._evaluate_formula_cell("=B10", evaluated) == "=B10"


def test_extract_from_excel_formula_before_merge_lazy_raw_and_closes(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import openpyxl

    source = tmp_path / "merged_formula.xlsx"
    book = Workbook()
    ws1 = book.active
    ws1.title = "Sheet1"
    ws1.append(["Address", "Name", "Type"])
    ws1.append([100, "Base", "U16"])
    ws1.append(["=A2+1", "Merged1", "U16"])
    ws1.append([None, "Merged2", "U16"])
    ws1.merge_cells("A3:A4")
    ws2 = book.create_sheet("Sheet2")
    ws2.append(["Address", "Name", "Type"])
    ws2.append(["=A1", "HeaderRef", "U16"])
    ws2.append([200, "Second", "U16"])
    ws2.append(["=A3+1", "SecondNext", "U16"])
    book.save(source)

    real_load = openpyxl.load_workbook
    opened_books: list[tuple[bool, Any]] = []
    closed_count = 0

    class TrackedBook:
        def __init__(self, inner: Any) -> None:
            self._inner = inner

        def __getattr__(self, item: str) -> Any:
            return getattr(self._inner, item)

        def __getitem__(self, item: str) -> Any:
            return self._inner[item]

        def close(self) -> None:
            nonlocal closed_count
            closed_count += 1
            self._inner.close()

    def tracked_load(*args: Any, **kwargs: Any) -> Any:
        wb = TrackedBook(real_load(*args, **kwargs))
        opened_books.append((bool(kwargs.get("data_only")), wb))
        return wb

    monkeypatch.setattr(openpyxl, "load_workbook", tracked_load)

    ext = Extractor()
    cleaned = list(ext.map_and_clean(ext.extract_from_excel(str(source))))
    assert [r["Address"] for r in cleaned] == ["100", "101", "101", "200", "201"]
    # 1 data_only=True load + 1 lazy data_only=False load across 2 sheets
    assert len(opened_books) == 2
    assert closed_count == 2


def test_extract_from_pdf_does_not_synthesize_address_from_limits(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import DefFileGenerator.extractor as ext_mod

    class FakePage:
        def __init__(self, tables: list[list[list[str]]]) -> None:
            self._tables = tables

        def extract_tables(self) -> list[list[list[str]]]:
            return self._tables

    class FakePDF:
        def __init__(self, tables: list[list[list[str]]]) -> None:
            self.pages = [FakePage(tables)]

        def __enter__(self) -> "FakePDF":
            return self

        def __exit__(self, *args: Any) -> None:
            return None

    fake_pdf_path = tmp_path / "limits.pdf"
    fake_pdf_path.write_bytes(b"%PDF-1.4")

    tables = [
        [
            ["Register", "Name", "High Limit", "Low Limit"],
            ["", "Voltage", "10", "00"],
            ["40001", "Current", "20", "05"],
        ],
        [
            ["Name", "High Byte", "Low Byte", "Type"],
            ["Combined", "12", "34", "U16"],
        ],
    ]

    class FakePlumber:
        @staticmethod
        def open(_stream: Any) -> FakePDF:
            return FakePDF(tables)

    monkeypatch.setattr(ext_mod, "HAS_PDFPLUMBER", True)
    monkeypatch.setattr(ext_mod, "pdfplumber", FakePlumber)

    extracted = [list(t) for t in Extractor().extract_from_pdf(str(fake_pdf_path))]
    # Table 1 has Register (Address synonym) and Limit columns -> must NOT synthesize 0x1000
    assert "Address" not in extracted[0][0]
    # Table 2 has no Address header and genuine High Byte/Low Byte -> synthesizes 0x1234
    assert extracted[1][0]["Address"] == "0x1234"


def test_parse_workbook_opens_and_checks_archive_once(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    import DefFileGenerator.excel_modbus_extractor as eme_mod
    import DefFileGenerator.extractor as ext_mod
    from DefFileGenerator.excel_modbus_extractor import ExcelModbusExtractor

    source = tmp_path / "multisheet.xlsx"
    book = Workbook()
    for idx, name in enumerate(("S1", "S2", "S3"), start=1):
        ws = book.active if idx == 1 else book.create_sheet(name)
        ws.title = name
        ws.append(["Address", "Name", "Type"])
        ws.append([100 * idx, f"Reg{idx}", "U16"])
    book.save(source)

    check_calls = 0
    real_check = ext_mod._check_excel_archive

    def counted_check(data: bytes) -> None:
        nonlocal check_calls
        check_calls += 1
        real_check(data)

    monkeypatch.setattr(ext_mod, "_check_excel_archive", counted_check)
    monkeypatch.setattr(eme_mod, "_check_excel_archive", counted_check)

    parsed = ExcelModbusExtractor().parse_workbook(source)
    assert set(parsed.keys()) == {"S1", "S2", "S3"}
    assert check_calls == 1


def test_supported_extract_extensions_parity_and_dispatch(tmp_path: Path) -> None:
    from DefFileGenerator.batch_parser import ALLOWED_EXTENSIONS as BATCH_EXTS
    from DefFileGenerator.cli.metadata import ALLOWED_EXTENSIONS as CLI_EXTS
    from DefFileGenerator.extractor import SUPPORTED_EXTRACT_EXTENSIONS

    assert CLI_EXTS == SUPPORTED_EXTRACT_EXTENSIONS
    assert BATCH_EXTS == SUPPORTED_EXTRACT_EXTENSIONS
    assert {".md", ".html", ".htm", ".docx", ".yaml", ".yml"} <= SUPPORTED_EXTRACT_EXTENSIONS

    bad = tmp_path / "manual.bin"
    bad.write_bytes(b"binary")
    with pytest.raises(ExtractionError, match="Unsupported extraction extension"):
        list(Extractor().extract_file(bad))


def test_excel_archive_zip_bomb_member_count_guard(tmp_path):
    import zipfile

    import DefFileGenerator.extractor as ext_mod

    bomb = tmp_path / "many_members.xlsx"
    with zipfile.ZipFile(bomb, "w") as zf:
        zf.writestr("[Content_Types].xml", "<Types/>")
        for idx in range(ext_mod.MAX_EXCEL_ARCHIVE_MEMBERS + 1):
            zf.writestr(f"xl/junk/{idx}.txt", b"x")

    with pytest.raises(ext_mod.ExtractionError, match="maximum archive member count"):
        ext_mod._check_excel_archive(bomb.read_bytes())
