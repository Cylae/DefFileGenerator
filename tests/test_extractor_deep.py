"""Batch 1: Deep tests for Extractor."""

import logging
import os
import tempfile
import unittest


class TestExtractorColumnMapping(unittest.TestCase):
    def setUp(self):
        from DefFileGenerator.extractor import Extractor

        self.ex = Extractor()
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        logging.disable(logging.NOTSET)

    def test_map_and_clean_none_tables(self):
        result = list(self.ex.map_and_clean(None))
        self.assertEqual(result, [])

    def test_map_and_clean_empty_list(self):
        result = list(self.ex.map_and_clean([]))
        self.assertEqual(result, [])

    def test_map_and_clean_table_with_no_rows(self):
        result = list(self.ex.map_and_clean([iter([])]))
        self.assertEqual(result, [])

    def test_map_and_clean_rows_lacking_name_and_address(self):
        raw = [[{"Type": "U16", "Unit": "V"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result, [])

    def test_exact_header_match_address(self):
        raw = [[{"Address": "100", "Name": "Var", "Type": "U16"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Address"], "100")

    def test_synonym_header_description_maps_to_name(self):
        raw = [[{"description": "Output Voltage", "address": "300", "type": "U16"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Name"], "Output Voltage")

    def test_synonym_header_param_maps_to_name(self):
        raw = [[{"parameter": "Grid Freq", "addr": "50", "data type": "U16"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Name"], "Grid Freq")
        self.assertEqual(result[0]["Address"], "50")

    def test_synonym_datatype_maps_to_type(self):
        raw = [[{"Name": "Power", "Address": "500", "datatype": "U32"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Type"], "U32")

    def test_synonym_access_maps_to_action(self):
        raw = [[{"Name": "Param", "Address": "10", "Type": "U16", "access": "R"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Action"], "R")

    def test_synonym_scale_maps_to_factor(self):
        raw = [[{"Name": "Voltage", "Address": "10", "Type": "U16", "scale": "0.1"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Factor"], "0.1")

    def test_synonym_units_maps_to_unit(self):
        raw = [[{"Name": "Freq", "Address": "20", "Type": "U16", "units": "Hz"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Unit"], "Hz")

    def test_address_offset_applied(self):
        raw = [[{"Name": "Var", "Address": "100", "Type": "U16"}]]
        result = list(self.ex.map_and_clean(raw, address_offset=10))
        self.assertEqual(result[0]["Address"], "110")

    def test_address_offset_zero(self):
        raw = [[{"Name": "Var", "Address": "200", "Type": "U16"}]]
        result = list(self.ex.map_and_clean(raw, address_offset=0))
        self.assertEqual(result[0]["Address"], "200")

    def test_address_offset_negative_warns_but_still_works(self):
        logging.disable(logging.NOTSET)
        raw = [[{"Name": "Var", "Address": "5", "Type": "U16"}]]
        with self.assertLogs(level="WARNING"):
            result = list(self.ex.map_and_clean(raw, address_offset=-10))
        self.assertIn("-5", result[0]["Address"])

    def test_missing_register_type_defaults_to_holding(self):
        raw = [[{"Name": "Var", "Address": "100", "Type": "U16"}]]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["RegisterType"], "Holding Register")

    def test_explicit_register_type_preserved(self):
        raw = [
            [
                {
                    "Name": "Var",
                    "Address": "100",
                    "Type": "U16",
                    "Register Type": "Input Register",
                }
            ]
        ]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["RegisterType"], "Input Register")

    def test_bits_address_with_start_and_length(self):
        raw = [
            [
                {
                    "Name": "BitFlag",
                    "Address": "100",
                    "Type": "BITS",
                    "StartBit": "3",
                    "Length": "2",
                }
            ]
        ]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Address"], "100_3_2")

    def test_bits_address_default_length_is_one(self):
        raw = [
            [
                {
                    "Name": "BitFlag",
                    "Address": "100",
                    "Type": "BITS",
                    "StartBit": "7",
                }
            ]
        ]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Address"], "100_7_1")

    def test_bits_address_already_has_underscore_not_altered(self):
        raw = [
            [
                {
                    "Name": "BitFlag",
                    "Address": "100_7_1",
                    "Type": "BITS",
                    "StartBit": "7",
                    "Length": "2",
                }
            ]
        ]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Address"], "100_7_1")

    def test_string_address_with_length_appended(self):
        raw = [
            [
                {
                    "Name": "SerialNo",
                    "Address": "200",
                    "Type": "STRING",
                    "Length": "20",
                }
            ]
        ]
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(result[0]["Address"], "200_20")

    def test_explicit_mapping_overrides_auto(self):
        from DefFileGenerator.extractor import Extractor

        ex = Extractor(mapping={"Name": "VariableName", "Address": "RegAddr"})
        raw = [[{"VariableName": "Grid Voltage", "RegAddr": "1234", "datatype": "U16"}]]
        result = list(ex.map_and_clean(raw))
        self.assertEqual(result[0]["Name"], "Grid Voltage")
        self.assertEqual(result[0]["Address"], "1234")

    def test_multiple_tables_all_processed(self):
        table1 = [{"Name": "V1", "Address": "1", "Type": "U16"}]
        table2 = [{"Name": "V2", "Address": "2", "Type": "U32"}]
        result = list(self.ex.map_and_clean([iter(table1), iter(table2)]))
        self.assertEqual(len(result), 2)
        names = {r["Name"] for r in result}
        self.assertIn("V1", names)
        self.assertIn("V2", names)

    def test_empty_table_followed_by_data_table(self):
        result = list(
            self.ex.map_and_clean([iter([]), iter([{"Name": "X", "Address": "5", "Type": "U16"}])])
        )
        self.assertEqual(len(result), 1)
        self.assertEqual(result[0]["Name"], "X")


class TestExtractorCsvExtraction(unittest.TestCase):
    def setUp(self):
        from DefFileGenerator.extractor import Extractor

        self.ex = Extractor()
        self.tmpdir = tempfile.TemporaryDirectory()
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        self.tmpdir.cleanup()
        logging.disable(logging.NOTSET)

    def _write_csv(self, content, filename="test.csv", encoding="utf-8"):
        path = os.path.join(self.tmpdir.name, filename)
        with open(path, "w", encoding=encoding, newline="") as f:
            f.write(content)
        return path

    def test_extract_comma_delimited(self):
        path = self._write_csv("Address,Name,Type\n100,Voltage,U16\n")
        tables = list(self.ex.extract_from_csv(path))
        rows = list(tables[0])
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["Name"], "Voltage")

    def test_extract_semicolon_delimited(self):
        path = self._write_csv("Address;Name;Type\n100;Power;U32\n")
        tables = list(self.ex.extract_from_csv(path))
        rows = list(tables[0])
        self.assertEqual(len(rows), 1)
        self.assertEqual(rows[0]["Name"], "Power")

    def test_extract_csv_utf8_bom(self):
        path = os.path.join(self.tmpdir.name, "bom.csv")
        with open(path, "w", encoding="utf-8-sig", newline="") as f:
            f.write("Address,Name,Type\n100,BomTest,U16\n")
        tables = list(self.ex.extract_from_csv(path))
        rows = list(tables[0])
        self.assertEqual(rows[0]["Name"], "BomTest")

    def test_extract_csv_skips_blank_rows(self):
        path = self._write_csv("Address,Name,Type\n100,V,U16\n   ,   ,   \n200,I,U16\n")
        tables = list(self.ex.extract_from_csv(path))
        rows = list(tables[0])
        self.assertEqual(len(rows), 2)

    def test_extract_csv_missing_file_logs_error(self):
        logging.disable(logging.NOTSET)
        tables = list(self.ex.extract_from_csv("/nonexistent/path.csv"))
        rows = list(tables[0])
        self.assertEqual(rows, [])

    def test_extract_csv_empty_file(self):
        path = self._write_csv("")
        tables = list(self.ex.extract_from_csv(path))
        rows = list(tables[0])
        self.assertEqual(rows, [])

    def test_extract_csv_header_only(self):
        path = self._write_csv("Address,Name,Type\n")
        tables = list(self.ex.extract_from_csv(path))
        rows = list(tables[0])
        self.assertEqual(rows, [])

    def test_extract_csv_and_map_end_to_end(self):
        path = self._write_csv("Address,Name,Type\n100,FreqVar,U16\n101,PowerVar,U32\n")
        raw = self.ex.extract_from_csv(path)
        result = list(self.ex.map_and_clean(raw))
        self.assertEqual(len(result), 2)
        self.assertEqual(result[0]["Name"], "FreqVar")
        self.assertEqual(result[1]["Name"], "PowerVar")


class TestExtractorNormalizeType(unittest.TestCase):
    def test_normalize_type_via_extractor(self):
        from DefFileGenerator.extractor import Extractor

        ex = Extractor()
        self.assertEqual(ex.normalize_type("float32"), "F32")
        self.assertEqual(ex.normalize_type("uint16"), "U16")
        self.assertEqual(ex.normalize_type(None), "U16")
        self.assertEqual(ex.normalize_type(""), "U16")
        self.assertEqual(ex.normalize_type("string 10"), "STR10")


class TestExtractorErrorHandlingEdgeCases(unittest.TestCase):
    def setUp(self):
        from DefFileGenerator.extractor import Extractor

        self.ex = Extractor()
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        logging.disable(logging.NOTSET)

    def test_excel_missing_file_generator(self):
        gen = self.ex.extract_from_excel("/nonexistent/file.xlsx")
        sheet_gen = next(iter(gen))
        rows = list(sheet_gen)
        self.assertEqual(rows, [])

    def test_xml_missing_file_generator(self):
        gen = self.ex.extract_from_xml("/nonexistent/file.xml")
        xml_gen = next(iter(gen))
        rows = list(xml_gen)
        self.assertEqual(rows, [])

    def test_pdf_invalid_page_reference(self):
        # Passing an invalid page reference like "abc"
        gen = self.ex.extract_from_pdf("/nonexistent/file.pdf", pages="abc")
        self.assertEqual(list(gen), [])

    def test_pdf_invalid_page_logs_error(self):
        from unittest.mock import patch

        logging.disable(logging.NOTSET)
        with patch("logging.error") as mock_err:
            res = list(self.ex.extract_from_pdf("dummy.pdf", pages="invalid"))
            self.assertEqual(res, [])
            mock_err.assert_called()

    def test_csv_utf16_file(self):
        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "utf16.csv")
            with open(path, "w", encoding="utf-16", newline="") as f:
                f.write("Address,Name,Type\n300,Speed,U16\n")
            tables = self.ex.extract_from_csv(path)
            rows = list(self.ex.map_and_clean(tables))
            self.assertGreaterEqual(len(rows), 1)
            self.assertEqual(rows[0]["Address"], "300")

    def test_valid_xml_extraction_and_dedup(self):
        xml = (
            '<?xml version="1.0"?>\n<registers>\n'
            "  <register><Address>1000</Address><Name>Temperature</Name>"
            "<Type>U16</Type></register>\n"
            "  <register><Address>1000</Address><Name>Temperature</Name>"
            "<Type>U16</Type></register>\n"
            "  <register><Address>1001</Address><Name>Humidity</Name>"
            "<Type>U16</Type></register>\n</registers>"
        )
        with tempfile.TemporaryDirectory() as tmpdir:
            path = os.path.join(tmpdir, "regs.xml")
            with open(path, "w", encoding="utf-8") as f:
                f.write(xml)
            tables = self.ex.extract_from_xml(path)
            rows = list(self.ex.map_and_clean(tables))
            self.assertEqual(len(rows), 2)
            names = [r.get("Name") for r in rows]
            self.assertIn("Temperature", names)

    def test_infer_table_columns_edge_cases(self):
        from DefFileGenerator.extractor import Extractor

        table = [
            ["0x1000", "U16", "RO", "Test Reg 1", "1", "V", "1"],
            ["0x1001", "I32", "RW", "Test Reg 2", "2", "A", "10"],
        ]
        headers = Extractor._infer_table_columns(table)
        self.assertIsNotNone(headers)
        self.assertIn("Address", headers)
        self.assertIn("Type", headers)

        self.assertIsNone(Extractor._infer_table_columns([]))
        self.assertIsNone(Extractor._infer_table_columns([["val1"]]))
        self.assertIsNone(Extractor._infer_table_columns([["1", "2", "3"], ["4", "5", "6"]]))

    def test_corrupted_excel_zip(self):
        with tempfile.NamedTemporaryFile(suffix=".xlsx", delete=False) as tmp:
            tmp.write(b"NOT A ZIP OR EXCEL FILE")
            tmp_path = tmp.name
        try:
            gen_list_corrupt = list(self.ex.extract_from_excel(tmp_path))
            self.assertEqual(len(gen_list_corrupt), 1)
            self.assertEqual(list(gen_list_corrupt[0]), [])
        finally:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)

    def test_extractor_main_cli_csv_with_mapping(self):
        import csv
        import json
        import sys
        from unittest.mock import patch

        from DefFileGenerator import extractor

        with tempfile.TemporaryDirectory() as tmpdir:
            input_csv = os.path.join(tmpdir, "input_map.csv")
            output_csv = os.path.join(tmpdir, "output_map.csv")
            mapping_json = os.path.join(tmpdir, "mapping.json")

            with open(input_csv, "w", encoding="utf-8") as f:
                f.write("Reg,VarName,DType\n")
                f.write("100,Volt,uint16\n")

            with open(mapping_json, "w", encoding="utf-8") as f:
                json.dump({"Address": "Reg", "Name": "VarName", "Type": "DType"}, f)

            test_argv = [
                "extractor.py",
                input_csv,
                "-o",
                output_csv,
                "--mapping",
                mapping_json,
                "--address-offset",
                "10",
            ]
            with patch.object(sys, "argv", test_argv):
                extractor.main()

            self.assertTrue(os.path.exists(output_csv))
            with open(output_csv, encoding="utf-8") as f:
                rows = list(csv.DictReader(f))
                self.assertEqual(len(rows), 1)
                self.assertEqual(rows[0]["Address"], "110")

    def test_fuzzy_header_score_and_matching(self):
        from DefFileGenerator.extractor import Extractor

        self.assertEqual(Extractor._fuzzy_header_score("", ["Address"]), 0.0)
        self.assertEqual(Extractor._fuzzy_header_score("abc", ["Address"]), 0.0)
        self.assertLess(
            Extractor._fuzzy_header_score("xyz_random_column", ["Register Address"]), 0.5
        )
        score = Extractor._fuzzy_header_score("s s e r d d a", ["Address"])
        self.assertGreaterEqual(score, 0.75)
        self.assertTrue(Extractor._fuzzy_header_matches("s s e r d d a", ["Address"]))

    def test_extract_from_csv_nul_bytes_raises(self):
        from DefFileGenerator.extractor import ExtractionError

        with tempfile.NamedTemporaryFile("wb", suffix=".csv", delete=False) as f:
            f.write(b"Address,Name\x00,Type\n30001,Test,U16")
            tmp_path = f.name
        try:
            tables = list(self.ex.extract_from_csv(tmp_path))
            self.assertEqual(len(tables), 1)
            with self.assertRaisesRegex(ExtractionError, "NUL characters"):
                list(tables[0])
        finally:
            if os.path.exists(tmp_path):
                os.unlink(tmp_path)

    def test_map_and_clean_gain_inversion_and_byte_length(self):
        raw_tables = [
            [
                {
                    "Register": "30001",
                    "Description": "Active Power",
                    "Data Type": "STRING",
                    "Qty": "10",
                    "Gain": "100",
                }
            ]
        ]
        mapped = list(self.ex.map_and_clean(raw_tables, address_offset=0))
        self.assertEqual(len(mapped), 1)
        row = mapped[0]
        self.assertEqual(row["Address"], "30001_20")
        self.assertEqual(row["Factor"], "0.01")


def test_extractor_deep_excel_zip_and_pdf_edges(tmp_path) -> None:
    import sys
    import zipfile
    from unittest.mock import MagicMock, patch

    import pytest

    from DefFileGenerator.extractor import ExtractionError, Extractor
    from DefFileGenerator.extractor import main as extractor_main

    ext = Extractor()

    excel_file = tmp_path / "huge.xlsx"
    with zipfile.ZipFile(excel_file, "w") as zf:
        zf.writestr("xl/worksheets/sheet1.xml", b"x" * 100)

    with patch("zipfile.ZipFile") as mock_zip:
        mock_archive = MagicMock()
        mock_member = MagicMock()
        mock_member.file_size = 100 * 1024 * 1024
        mock_archive.infolist.return_value = [mock_member]
        mock_zip.return_value.__enter__.return_value = mock_archive
        with pytest.raises(ExtractionError, match="archive member size"):
            list(ext.extract_from_excel(str(excel_file)))

    with patch("zipfile.ZipFile") as mock_zip:
        mock_archive = MagicMock()
        mock_archive.infolist.return_value = [
            MagicMock(file_size=50 * 1024 * 1024) for _ in range(3)
        ]
        mock_zip.return_value.__enter__.return_value = mock_archive
        with pytest.raises(ExtractionError, match="maximum expanded archive size"):
            list(ext.extract_from_excel(str(excel_file)))

    fake_xls = tmp_path / "legacy.xls"
    fake_xls.write_bytes(b"not a zip file")
    with patch("DefFileGenerator.extractor.xlrd") as mock_xlrd:
        mock_wb = MagicMock()
        mock_wb.sheet_names.return_value = ["Sheet1"]
        mock_ws = MagicMock()
        mock_ws.nrows = 2
        mock_ws.ncols = 2
        mock_ws.cell_value.side_effect = lambda r, c: f"val_{r}_{c}"
        mock_wb.sheet_by_name.return_value = mock_ws
        mock_xlrd.open_workbook.return_value = mock_wb
        sheets = list(ext.extract_from_excel(str(fake_xls)))
        assert len(sheets) == 1
        assert len(list(sheets[0])) > 0

    pdf_path = tmp_path / "dummy.pdf"
    pdf_path.write_bytes(b"%PDF-1.4 dummy")
    with patch("pdfplumber.open") as mock_pdf_open:
        mock_pdf = MagicMock()
        pages_mock = [MagicMock() for _ in range(10)]
        for p in pages_mock:
            p.extract_tables.return_value = [[["Address", "Type"], ["100", "U16"]]]
        mock_pdf.pages = pages_mock
        mock_pdf_open.return_value.__enter__.return_value = mock_pdf
        tables = list(ext.extract_from_pdf(str(pdf_path), pages="5-3"))
        assert len(tables) == 3

        res_list = list(ext.extract_from_pdf(str(pdf_path), pages=[1, 2]))
        assert len(res_list) == 2

    text_pdf = tmp_path / "text.pdf"
    text_pdf.write_bytes(b"%PDF-1.4 text")
    with patch("pdfplumber.open") as mock_pdf_open:
        mock_pdf = MagicMock()
        page_mock = MagicMock()
        page_mock.extract_tables.return_value = []
        page_mock.extract_text.return_value = "40001 2 U16 ActivePower\n40003 1 U16 ReactivePower"
        mock_pdf.pages = [page_mock]
        mock_pdf_open.return_value.__enter__.return_value = mock_pdf
        tables = list(ext.extract_from_pdf(str(text_pdf)))
        assert len(tables) == 1
        rows = list(tables[0])
        assert len(rows) == 2
        assert rows[0]["Address"] == "40001"
        assert rows[0]["Type"] == "U16"
        assert rows[0]["Name"] == "ActivePower"

    bad_csv = tmp_path / "bad.csv"
    bad_csv.write_text("a,b,c\n1,2,3\n", encoding="utf-8")
    with patch(
        "DefFileGenerator.extractor.csv.DictReader", side_effect=AttributeError("Unexpected")
    ):
        with pytest.raises(ExtractionError):
            for t in ext.extract_from_csv(str(bad_csv)):
                list(t)

    bad_xml = tmp_path / "bad.xml"
    bad_xml.write_text("<root><row><name>A</name></row></root>", encoding="utf-8")
    with patch("defusedxml.ElementTree.parse", side_effect=ValueError("XML Error")):
        tables = list(ext.extract_from_xml(str(bad_xml)))
        assert len(tables) > 0
        assert list(tables[0]) == []

    mapped_hi_lo = list(
        ext.map_and_clean(
            [[{"HighByte": "12", "LowByte": "34", "Name": "CombinedVar", "Type": "U16"}]]
        )
    )
    assert len(mapped_hi_lo) == 1
    assert mapped_hi_lo[0]["Address"] == "4660"
    assert mapped_hi_lo[0]["Name"] == "CombinedVar"

    empty_hi_lo = list(
        ext.map_and_clean(
            [iter([{"High Byte": "", "Low Byte": "", "Name": "Dummy", "Type": "U16"}])]
        )
    )
    for reg in empty_hi_lo:
        assert reg.get("Address") != "0x0000"

    mapped_sf = list(
        ext.map_and_clean(
            [
                [
                    {"Address": "40001", "Name": "ScaledVar", "Type": "U16", "ScaleFactor": "2"},
                    {
                        "Address": "40002",
                        "Name": "InvertedGainVar",
                        "Type": "U16",
                        "ScaleFactor": "0.1",
                    },
                ]
            ]
        )
    )
    assert len(mapped_sf) == 2
    assert mapped_sf[0]["Factor"] == "100.0"
    assert mapped_sf[1]["Factor"] == "10.0"

    csv_input = tmp_path / "registers_input.csv"
    csv_input.write_text("Address,Name,Type\n100,TestReg,U16\n", encoding="utf-8")
    out_file = tmp_path / "output_registers.csv"
    with patch.object(sys, "argv", ["extractor.py", str(csv_input), "-o", str(out_file)]):
        extractor_main()
    assert out_file.is_file()
    contents = out_file.read_text(encoding="utf-8")
    assert "TestReg" in contents
    assert "100" in contents

    excel_dummy = tmp_path / "test_cli.xlsx"
    excel_dummy.write_bytes(b"dummy")
    with patch(
        "DefFileGenerator.extractor.Extractor.extract_from_excel",
        return_value=[iter([{"Name": "A", "Address": "10"}])],
    ):
        with patch.object(sys, "argv", ["extractor.py", str(excel_dummy)]):
            extractor_main()


if __name__ == "__main__":
    unittest.main()
