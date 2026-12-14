import csv
import logging
import os
import sys
import tempfile
import unittest
from unittest.mock import patch


class TestCliEntryPoints(unittest.TestCase):
    def setUp(self):
        self._tmp = tempfile.TemporaryDirectory()
        self.tmpdir = self._tmp.name
        self.orig_cwd = os.getcwd()
        os.chdir(self.tmpdir)

        self.csv_file = os.path.join(self.tmpdir, "test_cli_input.csv")
        with open(self.csv_file, "w", encoding="utf-8") as f:
            f.write("Address,Name,Type\n100,Test1,U16\n")
        # Suppress logging during tests
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        try:
            os.chdir(self.orig_cwd)
        finally:
            self._tmp.cleanup()
            logging.disable(logging.NOTSET)

    def test_generate_webdyn_def_success(self):
        from generate_webdyn_def import main

        test_args = [
            "generate_webdyn_def.py",
            self.csv_file,
            "test_gen_out.csv",
            "--manufacturer",
            "TestMfg",
            "--model",
            "TestModel",
        ]
        with patch.object(sys, "argv", test_args):
            try:
                main()
            except SystemExit:
                pass
            self.assertTrue(os.path.exists("test_gen_out.csv"))

    def test_doc_to_webdyn_success(self):
        from doc_to_webdyn import main

        test_args = [
            "doc_to_webdyn.py",
            self.csv_file,
            "--manufacturer",
            "Test Mfg",
            "--model",
            "Test Model",
        ]
        with patch.object(sys, "argv", test_args):
            main()
            self.assertTrue(os.path.exists("test_mfg_test_model_definition.csv"))

    def test_def_file_gen_main_validate_success(self):
        from DefFileGenerator.main import main

        # Create a valid definition file
        def_file = os.path.join(self.tmpdir, "valid_def.csv")
        with open(def_file, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["Modbus", "Inverter", "MFG", "MODEL", "", "", "", "", "", "", ""])
            writer.writerow(["1", "3", "100", "U16", "", "Var1", "tag1", "1.0", "0.0", "V", "4"])

        test_args = ["main.py", "validate", def_file]
        with patch.object(sys, "argv", test_args):
            # validate exits normally (returns None or raises SystemExit(0)) on valid CSV
            try:
                main()
            except SystemExit as cm:
                self.assertEqual(cm.code, 0)

    def test_def_file_gen_main_validate_failure(self):
        from DefFileGenerator.main import main

        # Create an invalid definition file
        def_file = "invalid_def.csv"
        with open(def_file, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["Modbus", "Inverter", "MFG", "MODEL", "", "", "", "", "", "", ""])
            writer.writerow(
                ["1", "3", "70000", "U16", "", "Var1", "tag1", "1.0", "0.0", "V", "4"]
            )  # Invalid address

        test_args = ["main.py", "validate", def_file]
        try:
            with patch.object(sys, "argv", test_args):
                with self.assertRaises(SystemExit) as cm:
                    main()
                self.assertEqual(cm.exception.code, 1)
        finally:
            if os.path.exists(def_file):
                os.remove(def_file)

    def test_def_file_gen_main_generate_template(self):
        from DefFileGenerator.main import main

        test_args = ["main.py", "generate", "-o", "test_out.csv", "--template"]
        with patch.object(sys, "argv", test_args):
            main()
            self.assertTrue(os.path.exists("test_out.csv"))
            with open("test_out.csv") as f:
                content = f.read()
                self.assertIn("Name,Tag,RegisterType", content)

    def test_def_file_gen_main_generate_template_definition(self):
        from DefFileGenerator.main import main

        test_args = [
            "main.py",
            "generate",
            "-o",
            "test_out.csv",
            "--template",
            "--template-mode",
            "definition",
        ]
        with patch.object(sys, "argv", test_args):
            main()
            self.assertTrue(os.path.exists("test_out.csv"))
            with open("test_out.csv") as f:
                content = f.read()
                self.assertIn("Modbus;Inverter;SampleManufacturer;SampleModel", content)

    def test_def_file_gen_main_extract(self):
        from DefFileGenerator.main import main

        test_args = ["main.py", "extract", self.csv_file, "-o", "test_out.csv"]
        with patch.object(sys, "argv", test_args):
            main()
            self.assertTrue(os.path.exists("test_out.csv"))

    def test_def_file_gen_main_run(self):
        from DefFileGenerator.main import main

        test_args = [
            "main.py",
            "run",
            self.csv_file,
            "--manufacturer",
            "Test",
            "--model",
            "Test",
            "-o",
            "test_out.csv",
        ]
        with patch.object(sys, "argv", test_args):
            main()
            self.assertTrue(os.path.exists("test_out.csv"))

    def test_def_file_gen_main_generate(self):
        from DefFileGenerator.main import main

        test_args = [
            "main.py",
            "generate",
            self.csv_file,
            "--manufacturer",
            "Test",
            "--model",
            "Test",
            "-o",
            "test_out.csv",
        ]
        with patch.object(sys, "argv", test_args):
            main()
            self.assertTrue(os.path.exists("test_out.csv"))

    def test_main_pages_ignored(self):
        from DefFileGenerator.main import main

        test_args = ["main.py", "extract", self.csv_file, "--pages", "1, 2, 3"]
        with patch.object(sys, "argv", test_args):
            main()

    def test_def_file_gen_main_run_empty_extraction(self):
        from DefFileGenerator.main import main

        test_args = ["main.py", "run", self.csv_file, "--manufacturer", "Test", "--model", "Test"]
        with patch("DefFileGenerator.main._perform_extraction", return_value=[]):
            with patch.object(sys, "argv", test_args):
                with self.assertRaises(SystemExit) as cm:
                    main()
                self.assertEqual(cm.exception.code, 1)


if __name__ == "__main__":
    unittest.main()


class TestCliEdgeCases(unittest.TestCase):
    def test_main_no_subcommand(self):
        from DefFileGenerator.main import main

        test_args = ["main.py"]
        with patch.object(sys, "argv", test_args):
            with self.assertRaises(SystemExit) as cm:
                main()
            self.assertEqual(cm.exception.code, 2)

    def test_main_keyboard_interrupt(self):
        from DefFileGenerator.main import main

        with patch("DefFileGenerator.main._run_cli", side_effect=KeyboardInterrupt):
            with self.assertRaises(SystemExit) as cm:
                main([])
            self.assertEqual(cm.exception.code, 130)

    def test_main_unexpected_exception(self):
        import logging

        from DefFileGenerator.main import main

        logging.disable(logging.NOTSET)
        with patch("DefFileGenerator.main._run_cli", side_effect=RuntimeError("Unexpected error")):
            with self.assertLogs(level="ERROR") as log:
                with self.assertRaises(SystemExit) as cm:
                    main([])
                self.assertEqual(cm.exception.code, 1)
                self.assertTrue(any("Unexpected error" in m for m in log.output))

    def test_main_sheet_ignored_for_non_excel(self):
        from DefFileGenerator.main import main

        test_args = ["main.py", "extract", "test.csv", "--sheet", "Sheet1"]
        with patch("DefFileGenerator.main.extract_command"):
            with patch.object(sys, "argv", test_args):
                with patch("logging.warning") as mock_warn:
                    main()
                    mock_warn.assert_called_once_with(
                        "--sheet is only applicable for Excel files. Ignoring."
                    )


def test_diagnostics_offset_and_failed_conversion(tmp_path):
    import json

    import pytest

    from DefFileGenerator.main import main

    source = tmp_path / "table.tsv"
    dest = tmp_path / "meter.csv"
    log = tmp_path / "events.json"
    source.write_text("Address\tName\tType\n1\tSensor\tU16\n", encoding="utf-8")
    cmd = [
        "run",
        str(source),
        "--manufacturer",
        "Lab",
        "--model",
        "Meter",
        "-o",
        str(dest),
        "--address-offset",
        "-1",
        "--force",
        "--diagnostics",
    ]
    main([*cmd, str(log)])
    data = json.loads(log.read_bytes())
    assert data["success"] and {"ADDRESS_OFFSET", "NORMALIZED"} <= {
        e["code"] for e in data["events"]
    }
    original = dest.read_bytes()
    assert b";0;U16;" in original
    for target in (source, dest):
        with pytest.raises(SystemExit):
            main([*cmd, str(target)])
    source.write_bytes(b"")
    with pytest.raises(SystemExit):
        main([*cmd, str(log)])
    assert not json.loads(log.read_bytes())["success"]
    assert dest.read_bytes() == original
