"""Batch 2: Deep CLI (main.py) tests – uncovered paths."""

import csv
import io
import logging
import os
import sys
import tempfile
import unittest
from unittest.mock import patch

REPO_ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))


class TestCliDeep(unittest.TestCase):
    def setUp(self):
        self.tmpdir = tempfile.TemporaryDirectory()
        logging.disable(logging.CRITICAL)

    def tearDown(self):
        self.tmpdir.cleanup()
        logging.disable(logging.NOTSET)

    def _csv_path(self, content="Address,Name,Type\n100,Var1,U16\n", name="input.csv"):
        p = os.path.join(self.tmpdir.name, name)
        with open(p, "w", encoding="utf-8") as f:
            f.write(content)
        return p

    def _def_path(self, name="def.csv"):
        p = os.path.join(self.tmpdir.name, name)
        with open(p, "w", newline="", encoding="utf-8") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(["Modbus", "Inverter", "MFG", "MODEL", "", "", "", "", "", "", ""])
            writer.writerow(["1", "3", "100", "U16", "", "Var1", "tag1", "1.0", "0.0", "V", "4"])
        return p

    # ------------------------------------------------------------------
    # no subcommand
    # ------------------------------------------------------------------
    def test_no_subcommand_exits_2(self):
        from DefFileGenerator.main import main

        with self.assertRaises(SystemExit) as cm:
            main([])
        self.assertEqual(cm.exception.code, 2)

    # ------------------------------------------------------------------
    # validate
    # ------------------------------------------------------------------
    def test_validate_missing_file_exits_1(self):
        from DefFileGenerator.main import main

        with self.assertRaises(SystemExit) as cm:
            main(["validate", "/no/such/file.csv"])
        self.assertEqual(cm.exception.code, 1)

    def test_validate_valid_file_succeeds(self):
        from DefFileGenerator.main import main

        p = self._def_path()
        self.assertIsNone(main(["validate", p]))
        self.assertTrue(os.path.exists(p))

    def test_validate_lenient_flag(self):
        """--lenient should not cause a crash even if no overlaps exist."""
        from DefFileGenerator.main import main

        p = self._def_path()
        self.assertIsNone(main(["validate", p, "--lenient"]))
        self.assertTrue(os.path.exists(p))

    # ------------------------------------------------------------------
    # extract
    # ------------------------------------------------------------------
    def test_extract_to_file(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "out.csv")
        main(["extract", src, "-o", out])
        self.assertTrue(os.path.exists(out))

    def test_extract_missing_input_exits_1(self):
        from DefFileGenerator.main import main

        with self.assertRaises(SystemExit) as cm:
            main(["extract", "/no/such/file.csv"])
        self.assertEqual(cm.exception.code, 1)

    def test_extract_unsupported_extension_exits_1(self):
        p = os.path.join(self.tmpdir.name, "data.docx")
        with open(p, "w") as f:
            f.write("dummy")
        from DefFileGenerator.main import main

        with self.assertRaises(SystemExit) as cm:
            main(["extract", p])
        self.assertEqual(cm.exception.code, 1)

    def test_extract_guard_output_prevents_overwrite(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "existing.csv")
        with open(out, "w") as f:
            f.write("SENTINEL\n")
        with self.assertRaises(SystemExit) as cm:
            main(["extract", src, "-o", out])
        self.assertEqual(cm.exception.code, 1)
        with open(out) as f:
            self.assertIn("SENTINEL", f.read())

    def test_extract_force_overwrites(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "existing.csv")
        with open(out, "w") as f:
            f.write("OLD\n")
        main(["extract", src, "-o", out, "--force"])
        with open(out) as f:
            content = f.read()
        self.assertNotEqual(content.strip(), "OLD")

    def test_extract_with_address_offset(self):
        from DefFileGenerator.main import main

        src = self._csv_path("Address,Name,Type\n100,Var1,U16\n")
        out = os.path.join(self.tmpdir.name, "out_offset.csv")
        main(["extract", src, "-o", out, "--address-offset", "10"])
        with open(out) as f:
            content = f.read()
        self.assertIn("110", content)

    def test_extract_stdout(self):
        """extract with no -o writes to stdout."""
        from DefFileGenerator.main import main

        src = self._csv_path()
        captured = io.StringIO()
        with patch("sys.stdout", captured):
            main(["extract", src])
        self.assertIn("Name", captured.getvalue())

    def test_extract_empty_csv_no_data_exits_1(self):
        """Extracting a file with no register data should exit(1)."""
        from DefFileGenerator.main import main

        src = self._csv_path("Address,Name,Type\n")  # header only, no rows
        with self.assertRaises(SystemExit) as cm:
            main(["extract", src])
        self.assertEqual(cm.exception.code, 1)

    # ------------------------------------------------------------------
    # generate
    # ------------------------------------------------------------------
    def test_generate_missing_manufacturer_exits_1(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        with self.assertRaises(SystemExit) as cm:
            main(["generate", src, "--model", "X"])
        self.assertEqual(cm.exception.code, 1)

    def test_generate_missing_model_exits_1(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        with self.assertRaises(SystemExit) as cm:
            main(["generate", src, "--manufacturer", "Acme"])
        self.assertEqual(cm.exception.code, 1)

    def test_generate_missing_input_file_exits_1(self):
        from DefFileGenerator.main import main

        with self.assertRaises(SystemExit) as cm:
            main(["generate", "--manufacturer", "X", "--model", "Y"])
        self.assertEqual(cm.exception.code, 1)

    def test_generate_nonexistent_input_exits_1(self):
        from DefFileGenerator.main import main

        with self.assertRaises(SystemExit) as cm:
            main(["generate", "/no/such/file.csv", "--manufacturer", "X", "--model", "Y"])
        self.assertEqual(cm.exception.code, 1)

    def test_generate_template_input_mode(self):
        from DefFileGenerator.main import main

        out = os.path.join(self.tmpdir.name, "tmpl.csv")
        main(["generate", "--template", "-o", out])
        self.assertTrue(os.path.exists(out))
        with open(out) as f:
            self.assertIn("Name", f.read())

    def test_generate_template_definition_mode(self):
        from DefFileGenerator.main import main

        out = os.path.join(self.tmpdir.name, "tmpl_def.csv")
        main(["generate", "--template", "--template-mode", "definition", "-o", out])
        self.assertTrue(os.path.exists(out))
        with open(out) as f:
            self.assertIn("Modbus", f.read())

    def test_generate_with_protocol_and_category(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "out.csv")
        main(
            [
                "generate",
                src,
                "--manufacturer",
                "M",
                "--model",
                "X",
                "--protocol",
                "modbustcp",
                "--category",
                "Battery",
                "-o",
                out,
            ]
        )
        with open(out, encoding="utf-8-sig") as f:
            content = f.read()
        self.assertIn("Modbus", content)
        self.assertIn("Battery", content)

    def test_generate_guard_output_prevents_overwrite(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "existing.csv")
        with open(out, "w") as f:
            f.write("SENTINEL\n")
        with self.assertRaises(SystemExit) as cm:
            main(["generate", src, "--manufacturer", "M", "--model", "X", "-o", out])
        self.assertEqual(cm.exception.code, 1)

    # ------------------------------------------------------------------
    # run
    # ------------------------------------------------------------------
    def test_run_missing_manufacturer_exits_1(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        with self.assertRaises(SystemExit) as cm:
            main(["run", src, "--model", "Y"])
        self.assertEqual(cm.exception.code, 1)

    def test_run_template_mode(self):
        from DefFileGenerator.main import main

        out = os.path.join(self.tmpdir.name, "tmpl.csv")
        main(["run", "--template", "-o", out])
        self.assertTrue(os.path.exists(out))

    def test_run_no_validate_flag(self):
        from DefFileGenerator.main import main

        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "out.csv")
        main(["run", src, "--manufacturer", "M", "--model", "X", "-o", out, "--no-validate"])
        self.assertTrue(os.path.exists(out))

    def test_run_sheet_on_non_excel_warns(self):
        """--sheet on a CSV file should warn but still succeed."""
        import subprocess

        env = dict(os.environ, PYTHONPATH=REPO_ROOT)
        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "out.csv")
        result = subprocess.run(
            [
                sys.executable,
                "-m",
                "DefFileGenerator.main",
                "run",
                src,
                "--manufacturer",
                "M",
                "--model",
                "X",
                "-o",
                out,
                "--sheet",
                "Sheet1",
            ],
            capture_output=True,
            text=True,
            env=env,
            cwd=REPO_ROOT,
        )
        # Should succeed
        self.assertEqual(result.returncode, 0)
        # Warning must be in stderr
        self.assertIn("sheet", result.stderr.lower())

    # ------------------------------------------------------------------
    # _get_default_output
    # ------------------------------------------------------------------
    def test_get_default_output_standard(self):
        from DefFileGenerator.main import _get_default_output

        res = _get_default_output("Huawei", "SUN2000")
        self.assertEqual(res, "huawei_sun2000_definition.csv")

    def test_get_default_output_special_characters(self):
        from DefFileGenerator.main import _get_default_output

        res = _get_default_output("Test Mfg!", "Model-X 100#")
        self.assertEqual(res, "test_mfg__model_x_100__definition.csv")

    def test_get_default_output_already_slugified(self):
        from DefFileGenerator.main import _get_default_output

        res = _get_default_output("sma", "stp5000")
        self.assertEqual(res, "sma_stp5000_definition.csv")

    def test_get_default_output_dots_and_dashes(self):
        from DefFileGenerator.main import _get_default_output

        res = _get_default_output("A.B.C", "123-456")
        self.assertEqual(res, "a_b_c_123_456_definition.csv")

    # ------------------------------------------------------------------
    # setup_logging
    # ------------------------------------------------------------------
    def test_setup_logging_verbose(self):
        from DefFileGenerator.main import setup_logging

        setup_logging(verbose=True)
        self.assertEqual(logging.getLogger().level, logging.DEBUG)

    def test_setup_logging_quiet(self):
        from DefFileGenerator.main import setup_logging

        setup_logging(quiet=True)
        self.assertEqual(logging.getLogger().level, logging.WARNING)

    def test_setup_logging_default(self):
        from DefFileGenerator.main import setup_logging

        setup_logging()
        self.assertEqual(logging.getLogger().level, logging.INFO)

    # ------------------------------------------------------------------
    # KeyboardInterrupt -> exit 130
    # ------------------------------------------------------------------
    def test_keyboard_interrupt_exits_130(self):
        from DefFileGenerator.main import main

        with patch("DefFileGenerator.main._run_cli", side_effect=KeyboardInterrupt):
            with self.assertRaises(SystemExit) as cm:
                main([])
        self.assertEqual(cm.exception.code, 130)

    # ------------------------------------------------------------------
    # Unexpected exception -> exit 1
    # ------------------------------------------------------------------
    def test_unexpected_exception_exits_1(self):
        from DefFileGenerator.main import main

        with patch("DefFileGenerator.main._run_cli", side_effect=RuntimeError("boom")):
            with self.assertRaises(SystemExit) as cm:
                main([])
        self.assertEqual(cm.exception.code, 1)

    def test_pages_on_csv_warns_subprocess(self):
        import subprocess

        src = self._csv_path()
        out = os.path.join(self.tmpdir.name, "out.csv")
        env = dict(os.environ, PYTHONPATH=REPO_ROOT)
        result = subprocess.run(
            [
                sys.executable,
                "-m",
                "DefFileGenerator.main",
                "run",
                src,
                "--manufacturer",
                "M",
                "--model",
                "X",
                "-o",
                out,
                "--pages",
                "1,2",
            ],
            capture_output=True,
            text=True,
            env=env,
            cwd=REPO_ROOT,
        )
        self.assertIn("pages", result.stderr.lower())

    def test_validate_bad_file_duplicate_tag_exits_1(self):
        from DefFileGenerator.main import main

        path = os.path.join(self.tmpdir.name, "bad.csv")
        with open(path, "w", encoding="utf-8", newline="") as f:
            writer = csv.writer(f, delimiter=";")
            writer.writerow(
                ["Modbus", "Inverter", "TestMfr", "TestModel", "", "", "", "", "", "", ""]
            )
            writer.writerow(
                ["1", "3", "40001", "U16", "", "Var1", "dup_tag", "1.0", "0.0", "V", "4"]
            )
            writer.writerow(
                ["2", "3", "40003", "U16", "", "Var2", "dup_tag", "1.0", "0.0", "V", "4"]
            )
        logging.disable(logging.NOTSET)
        with self.assertRaises(SystemExit) as cm:
            main(["validate", path])
        self.assertEqual(cm.exception.code, 1)

    def test_cli_main_generate_subcommand_force(self):
        from DefFileGenerator.main import main as cli_main

        inp = os.path.join(self.tmpdir.name, "in_force.csv")
        out = os.path.join(self.tmpdir.name, "out_force.csv")
        with open(inp, "w", encoding="utf-8", newline="") as f:
            writer = csv.DictWriter(f, fieldnames=["Name", "Address", "Type"])
            writer.writeheader()
            writer.writerow({"Name": "V1", "Address": "100", "Type": "U16"})
        cli_main(["generate", inp, "-o", out, "--manufacturer", "ACME", "--model", "M1", "--force"])
        self.assertTrue(os.path.exists(out))

    def test_cli_version_and_help_flags(self):
        from DefFileGenerator.main import main as cli_main

        with patch("sys.argv", ["deffilegen", "--version"]):
            with self.assertRaises(SystemExit) as cm:
                cli_main()
            self.assertEqual(cm.exception.code, 0)

        with self.assertRaises(SystemExit) as cm_help:
            cli_main(["--help"])
        self.assertEqual(cm_help.exception.code, 0)

        with self.assertRaises(SystemExit) as cm_bad:
            cli_main(["extract", "--non-existent-flag"])
        self.assertNotEqual(cm_bad.exception.code, 0)

    def test_perform_extraction_corrupted_mapping_json(self):
        import argparse

        from DefFileGenerator.main import _perform_extraction

        input_csv = self._csv_path("Name,Address\nVoltage,30001\n", name="in_map.csv")
        bad_mapping = os.path.join(self.tmpdir.name, "bad_mapping.json")
        with open(bad_mapping, "w", encoding="utf-8") as f:
            f.write("{invalid json syntax")

        args = argparse.Namespace(
            input_file=input_csv,
            mapping=bad_mapping,
            address_offset=0,
            pages=None,
            sheet=None,
        )
        with self.assertRaises(SystemExit) as ctx:
            _perform_extraction(args)
        self.assertEqual(ctx.exception.code, 1)

    def test_cli_pages_and_sheet_warnings_for_mismatched_filetypes(self):
        from DefFileGenerator.main import _run_cli

        input_csv = self._csv_path("Name,Address\nVoltage,30001\n", name="warn.csv")
        out_csv = os.path.join(self.tmpdir.name, "warn_out.csv")

        logging.disable(logging.NOTSET)
        with patch("logging.warning") as mock_warn:
            try:
                _run_cli(
                    [
                        "extract",
                        input_csv,
                        "-o",
                        out_csv,
                        "--pages",
                        "1-2",
                        "--sheet",
                        "Sheet1",
                        "--force",
                    ]
                )
            except SystemExit:
                pass
            warn_messages = [call.args[0] for call in mock_warn.call_args_list if call.args]
            self.assertTrue(any("--pages is only applicable" in msg for msg in warn_messages))
            self.assertTrue(any("--sheet is only applicable" in msg for msg in warn_messages))

    def test_run_pages_warning_on_csv(self):
        from DefFileGenerator.main import main as cli_main

        csv_path = os.path.join(self.tmpdir.name, "pages_run.csv")
        with open(csv_path, "w", encoding="utf-8") as f:
            f.write("Name,Tag,RegisterType,Address,Type,Factor,Offset,Unit,Action,ScaleFactor\n")
            f.write("Voltage,v,Holding,30001,U16,1,0,V,4,0\n")

        logging.disable(logging.NOTSET)
        with patch("logging.warning") as mock_warn:
            try:
                cli_main(
                    [
                        "run",
                        csv_path,
                        "--pages",
                        "1-5",
                        "--output",
                        csv_path + ".out",
                        "--manufacturer",
                        "M",
                        "--model",
                        "Mod",
                    ]
                )
            except SystemExit:
                pass
            warn_calls = [call.args[0] for call in mock_warn.call_args_list if call.args]
            self.assertTrue(any("--pages is only applicable" in msg for msg in warn_calls))


def test_main_cli_extraction_and_error_paths(tmp_path) -> None:
    import argparse

    import pytest

    from DefFileGenerator.main import _perform_extraction
    from DefFileGenerator.main import main as main_cli

    xml_file = tmp_path / "input.xml"
    xml_file.write_text(
        "<root><row><name>V1</name><address>30001</address></row></root>", encoding="utf-8"
    )
    ns_xml = argparse.Namespace(input_file=str(xml_file), sheet=None, pages=None)
    ext_res = list(_perform_extraction(ns_xml))
    assert len(ext_res) > 0

    xlsx_file = tmp_path / "input.xlsx"
    xlsx_file.write_bytes(b"dummy")
    ns_xlsx = argparse.Namespace(input_file=str(xlsx_file), sheet=None, pages=None)
    with patch(
        "DefFileGenerator.extractor.Extractor.extract_from_excel",
        return_value=[iter([{"Name": "V2", "Address": "30002"}])],
    ):
        ext_xlsx = list(_perform_extraction(ns_xlsx))
        assert len(ext_xlsx) > 0

    empty_csv = tmp_path / "empty.csv"
    empty_csv.write_text("Col1,Col2\nVal1,Val2\n", encoding="utf-8")
    ns_empty = argparse.Namespace(input_file=str(empty_csv), sheet=None, pages=None)
    with patch("DefFileGenerator.extractor.Extractor.extract_from_csv", return_value=[]):
        with pytest.raises(SystemExit):
            list(_perform_extraction(ns_empty))

    with patch("sys.argv", ["deffilegen", "run"]):
        with pytest.raises(SystemExit) as exc1:
            main_cli()
        assert exc1.value.code == 1

    non_exist = str(tmp_path / "non_existent.csv")
    with patch("sys.argv", ["deffilegen", "run", non_exist]):
        with pytest.raises(SystemExit) as exc2:
            main_cli()
        assert exc2.value.code == 1

    valid_csv = tmp_path / "valid_in.csv"
    valid_csv.write_text(
        "Name,Tag,Address,Type,RegisterType\nV1,t1,30001,U16,Holding\n", encoding="utf-8"
    )
    out_csv = tmp_path / "out_val_fail.csv"
    with patch("DefFileGenerator.def_gen.Generator.validate_csv", return_value=False):
        with patch("sys.argv", ["deffilegen", "run", str(valid_csv), "-o", str(out_csv)]):
            with pytest.raises(SystemExit) as exc3:
                main_cli()
            assert exc3.value.code == 1


def test_audit_command_nonexistent_and_modes(tmp_path, capsys) -> None:
    import argparse
    import json

    import pytest

    from DefFileGenerator.main import audit_command

    args_bad = argparse.Namespace(target="nonexistent_file_or_dir_12345.csv")
    with pytest.raises(SystemExit) as exc:
        audit_command(args_bad)
    assert exc.value.code == 1

    csv_file = tmp_path / "modbus_test.csv"
    csv_file.write_text(
        "modbusRTU;Inverter;Vendor;Model;;;;;;;\n"
        "1;3;100;U16;;Active Power;ACTIVE_POWER;1;0;W;4\n"
        "1;3;100;U16;;Active Power;ACTIVE_POWER;1;0;W;4\n",
        encoding="utf-8",
    )
    output_fixed = tmp_path / "fixed_output.csv"
    args_fix = argparse.Namespace(
        target=str(csv_file),
        output=str(output_fixed),
        fix=True,
        json=True,
        strict=False,
        strict_overlap=True,
        verbose=True,
    )
    audit_command(args_fix)
    data = json.loads(capsys.readouterr().out)
    assert "is_valid" in data
    assert "fix_applied" in data
    assert data["fix_applied"]["duplicates_removed"] == 1
    assert output_fixed.exists()

    bad_csv = tmp_path / "modbus_bad.csv"
    bad_csv.write_text(
        "modbusRTU;Inverter;Vendor;Model;;;;;;;\n1;3;NOT_AN_INT;U16;;Bad Reg;P_AC;1;0;W;4\n",
        encoding="utf-8",
    )
    with pytest.raises(SystemExit) as exc_human:
        audit_command(
            argparse.Namespace(
                target=str(bad_csv),
                fix=False,
                json=False,
                strict=True,
                strict_overlap=True,
                verbose=True,
            )
        )
    assert exc_human.value.code == 1

    sub_dir = tmp_path / "defs"
    sub_dir.mkdir()
    (sub_dir / "valid_def.csv").write_text(
        "modbusRTU;Inverter;Vendor;M1;;;;;;;\n1;3;100;U16;;Active Power;P_AC;1;0;W;4\n",
        encoding="utf-8",
    )
    (sub_dir / "dup_def.csv").write_text(
        "modbusRTU;Inverter;Vendor;M2;;;;;;;\n"
        "1;3;200;U16;;Voltage;U_AC_1;1;0;V;4\n"
        "1;3;200;U16;;Voltage;U_AC_1;1;0;V;4\n",
        encoding="utf-8",
    )
    audit_command(
        argparse.Namespace(
            target=str(sub_dir),
            fix=True,
            json=True,
            strict=False,
            strict_overlap=False,
        )
    )
    payload = json.loads(capsys.readouterr().out)
    assert payload["summary"]["total_files"] == 2
    assert "fix_applied" in payload
    assert payload["fix_applied"]["duplicates_removed"] == 1

    err_dir = tmp_path / "defs_err"
    err_dir.mkdir()
    (err_dir / "broken.csv").write_text(
        "modbusRTU;Inverter;Vendor;M1;;;;;;;\n1;3;INVALID;U16;;Bad;P_AC;1;0;W;4\n",
        encoding="utf-8",
    )
    with pytest.raises(SystemExit) as exc_dir:
        audit_command(
            argparse.Namespace(
                target=str(err_dir),
                fix=False,
                json=False,
                strict=True,
                strict_overlap=True,
            )
        )
    assert exc_dir.value.code == 1


def test_generate_run_and_report_commands_cli(tmp_path) -> None:
    import argparse
    import json

    import pytest

    from DefFileGenerator.main import generate_command, report_command, run_command

    input_csv = tmp_path / "clean_registers.csv"
    input_csv.write_text(
        "Address,Name,Type,Factor,Offset,Unit\n"
        "100,Active Power,U16,1,0,W\n"
        "101,Reactive Power,S16,1,0,VAr\n",
        encoding="utf-8",
    )
    output_def = tmp_path / "generated_definition.csv"
    report_file = tmp_path / "tech_report.md"

    generate_command(
        argparse.Namespace(
            input_file=str(input_csv),
            output=str(output_def),
            manufacturer="TestMfg",
            model="TestModel",
            protocol="modbusRTU",
            category="Inverter",
            forced_write="",
            offset=0,
            report=str(report_file),
            template=False,
        )
    )
    assert output_def.exists()
    assert report_file.exists()
    assert "TestMfg" in report_file.read_text(encoding="utf-8")

    with pytest.raises(SystemExit) as exc_m:
        run_command(
            argparse.Namespace(template=False, manufacturer=None, model=None, input_file=None)
        )
    assert exc_m.value.code == 1

    with pytest.raises(SystemExit) as exc_i:
        run_command(
            argparse.Namespace(template=False, manufacturer="M", model="X", input_file=None)
        )
    assert exc_i.value.code == 1

    with pytest.raises(SystemExit) as exc_missing:
        run_command(
            argparse.Namespace(
                template=False, manufacturer="M", model="X", input_file="missing_path.csv"
            )
        )
    assert exc_missing.value.code == 1

    raw_csv = tmp_path / "valid_raw.csv"
    raw_csv.write_text(
        "Address,Name,Type,Factor,Offset,Unit\n500,Energy Total,U32,1,0,kWh\n",
        encoding="utf-8",
    )
    out_csv = tmp_path / "run_out.csv"
    rep_md = tmp_path / "run_report.md"
    run_command(
        argparse.Namespace(
            template=False,
            manufacturer="SMA",
            model="SunnyTripower",
            input_file=str(raw_csv),
            output=str(out_csv),
            report=str(rep_md),
            protocol="modbusRTU",
            category="Inverter",
            forced_write="",
            no_validate=False,
            force=True,
        )
    )
    assert out_csv.exists()
    assert rep_md.exists()

    with pytest.raises(SystemExit) as exc_rep:
        report_command(argparse.Namespace(target="does_not_exist_xyz.csv"))
    assert exc_rep.value.code == 1

    def_file = tmp_path / "test_def.csv"
    def_file.write_text(
        "modbusRTU;Inverter;Vendor;Mod1;;;;;;;\n1;3;100;U16;;Power;P_AC;1;0;W;4\n",
        encoding="utf-8",
    )
    report_out = tmp_path / "single_report.md"
    report_command(argparse.Namespace(target=str(def_file), output=str(report_out), json=None))
    assert report_out.exists()

    defs_dir = tmp_path / "defs_rep"
    defs_dir.mkdir()
    (defs_dir / "d1.csv").write_text(
        "modbusRTU;Meter;Vendor;M1;;;;;;;\n1;3;10;U32;;Energy;E_TOT;1;0;kWh;4\n",
        encoding="utf-8",
    )
    dir_report_out = tmp_path / "dir_report.md"
    dir_json_out = tmp_path / "dir_metrics.json"
    report_command(
        argparse.Namespace(
            target=str(defs_dir),
            output=str(dir_report_out),
            json=str(dir_json_out),
        )
    )
    assert dir_report_out.exists()
    assert dir_json_out.exists()
    metrics = json.loads(dir_json_out.read_text(encoding="utf-8"))
    assert metrics["total_files"] == 1


if __name__ == "__main__":
    unittest.main()
