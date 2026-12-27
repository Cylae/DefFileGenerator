import csv
import logging
import os
import sys
import tempfile
import unittest
from unittest.mock import patch

import pytest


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
        import contextlib
        import io

        from DefFileGenerator.main import main

        test_args = ["main.py", "extract", self.csv_file, "--pages", "1, 2, 3"]
        buf = io.StringIO()
        with patch.object(sys, "argv", test_args), contextlib.redirect_stdout(buf):
            main()
        self.assertTrue(os.path.exists(self.csv_file))
        self.assertIn("Test1", buf.getvalue())
        self.assertIn("100", buf.getvalue())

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


@pytest.mark.parametrize("command", ["report", "json", "both", "duplicates", "train", "ini"])
def test_directory_exports_reject_aliased_inputs_before_writing(tmp_path, command):
    from DefFileGenerator.main import main

    root = tmp_path / "library"
    nested = root / "Meter"
    nested.mkdir(parents=True)
    source = nested / ("device.ini" if command == "ini" else "device.csv")
    original = b"Modbus;Meter;Lab;M;;;;;;;\r\n1;3;0;U16;;Signal;;1;0;;4\r\n"
    source.write_bytes(original)
    alias = tmp_path / "export.json"
    alias.hardlink_to(source)
    report = tmp_path / "report.md"
    args = {
        "report": ["report", root, "-o", source],
        "json": ["report", root, "-o", report, "--json", alias],
        "both": ["report", root, "-o", report, "--json", report],
        "duplicates": ["duplicates", "--path", root, "--report-out", source],
        "train": ["train", "--dir", root, "--export-json", source],
        "ini": ["train", "--dir", root, "--include-ini", "--export-json", alias],
    }[command]
    with pytest.raises(SystemExit) as failure:
        main(list(map(str, args)))
    assert failure.value.code == 1
    assert source.read_bytes() == original
    assert alias.samefile(source)
    assert not report.exists()


@pytest.mark.parametrize("command", ["run", "generate"])
def test_sunspec_output_cannot_replace_primary_definition(tmp_path, command):
    from DefFileGenerator.main import main

    source = tmp_path / "source.csv"
    source.write_text("Address,Name,Type\n0,Voltage,U16\n", encoding="utf-8")
    target = tmp_path / "INV_Lab_M_SunSpec_Legacy_ThreePhase.csv"
    target.write_bytes(b"previous")
    with pytest.raises(SystemExit) as failure:
        main(
            [
                command,
                str(source),
                "-o",
                str(target),
                "--force",
                "--manufacturer",
                "Lab",
                "--model",
                "M",
                "--sunspec",
                "force",
            ]
        )
    assert failure.value.code == 1
    assert target.read_bytes() == b"previous"


def test_sunspec_failure_reaches_cli_diagnostics(tmp_path, monkeypatch):
    import json

    from DefFileGenerator.main import main

    monkeypatch.setattr(
        "DefFileGenerator.sunspec.generator.verify_file_pillars",
        lambda *args, **kwargs: (False, ["bad register"]),
    )
    source = tmp_path / "source.csv"
    source.write_text("Address,Name,Type\n0,Voltage,U16\n", encoding="utf-8")
    log = tmp_path / "events.json"
    with pytest.raises(SystemExit) as failure:
        main(
            [
                "run",
                str(source),
                "-o",
                str(tmp_path / "meter.csv"),
                "--manufacturer",
                "Lab",
                "--model",
                "M",
                "--sunspec",
                "force",
                "--diagnostics",
                str(log),
            ]
        )
    assert failure.value.code == 1
    assert json.loads(log.read_bytes())["success"] is False
    assert not list(tmp_path.glob("*SunSpec*.csv"))


@pytest.mark.parametrize("role", ["source", "report", "diagnostics", "batch"])
def test_implicit_version_ledger_is_reserved_before_any_write(tmp_path, role):
    from DefFileGenerator.main import main

    dest = tmp_path / "WebdynSunPM"
    dest.mkdir()
    ledger = tmp_path / "VERSIONS.json"
    original = b'[{"Address": 1, "Name": "Sensor", "Type": "U16"}]'
    ledger.write_bytes(original)
    if role == "batch":
        args = ["batch", str(ledger), "-o", str(dest)]
    else:
        source = ledger if role == "source" else tmp_path / "input.json"
        source.write_bytes(original)
        args = [
            "run",
            str(source),
            "-o",
            str(dest / "meter.csv"),
            "--manufacturer",
            "Lab",
            "--model",
            "Meter",
        ]
        if role != "source":
            args.extend(["--" + role, str(ledger)])
    with pytest.raises(SystemExit) as failure:
        main([*args, "--force", "--sunspec", "off"])
    assert failure.value.code == 1
    assert ledger.read_bytes() == original
    assert not list(dest.iterdir())


def test_cli_defaults_and_sunspec_base_range() -> None:
    """batch_process_file defaults to Modbus, --sunspec-base accepts 50000, and unimplemented target fails."""
    import inspect

    from DefFileGenerator.main import batch_process_file, main

    assert inspect.signature(batch_process_file).parameters["protocol"].default == "Modbus"

    with patch("DefFileGenerator.main.run_command") as mock_run:
        main(["run", "in.csv", "--sunspec-base", "50000"])
        assert mock_run.call_args.args[0].sunspec_base == 50000

    with pytest.raises(SystemExit) as bad_target:
        main(["discover", "Inverter", "--target", "webdyn_classic"])
    assert bad_target.value.code == 2


def test_cli_validate_rejects_non_canonical_type_and_bom(tmp_path):
    from DefFileGenerator.main import main

    bad_csv = tmp_path / "INV_Cli_Bad.csv"
    bad_csv.write_bytes(
        b"\xef\xbb\xbfModbus;Inverter;Cli;Bad;;;;;;;\r\n1;3;0;FLOAT32;;Volt;;1.0;0.0;V;4\r\n"
    )
    with pytest.raises(SystemExit) as exc:
        main(["validate", str(bad_csv)])
    assert exc.value.code != 0


@pytest.mark.parametrize("command", ["run", "generate", "compile"])
def test_conversion_help_works_on_legacy_console(command, monkeypatch):
    import io

    from DefFileGenerator.main import main

    stream = io.TextIOWrapper(io.BytesIO(), encoding="cp1252")
    monkeypatch.setattr(sys, "stdout", stream)
    with pytest.raises(SystemExit) as result:
        main([command, "--help"])
    assert result.value.code == 0
    stream.seek(0)
    assert "--canonicalize-units" in stream.read()


@pytest.mark.parametrize("option", ["--scorecard-json", "--diagnostics", "--emit-ini", "-o"])
def test_compile_reserves_both_implicit_ledgers(tmp_path, option):
    from DefFileGenerator.main import main

    source = tmp_path / "input.csv"
    source.write_text("Address,Name,Type\n1,Current,U16\n", encoding="utf-8")
    outputs = {
        "-o": tmp_path / "A/WebdynSunPM/out.csv",
        "--emit-ini": tmp_path / "B/WebdynSun/out.ini",
    }
    ledger = tmp_path / ("B" if option in ("--diagnostics", "-o") else "A") / "VERSIONS.json"
    ledger.parent.mkdir()
    ledger.write_bytes(b"{}")
    outputs[option] = ledger
    args = ["compile", str(source), "--manufacturer", "Lab", "--model", "Meter", "--force"]
    for flag, path in outputs.items():
        args.extend([flag, str(path)])
    with pytest.raises(SystemExit) as result:
        main(args)
    assert result.value.code == 1
    assert ledger.read_bytes() == b"{}"
    assert all(not path.exists() for path in outputs.values() if path != ledger)


@pytest.mark.parametrize(
    ("command", "conflict"),
    [
        ("run", "--diagnostics"),
        ("run", "--report"),
        ("run", "--mapping"),
        ("compile", "--diagnostics"),
        ("compile", "--scorecard-json"),
        ("compile", "--emit-ini"),
    ],
)
def test_backend_preflight_preserves_outputs_even_with_force(tmp_path, command, conflict):
    from DefFileGenerator.main import main

    source = tmp_path / "input.csv"
    source.write_text("Address,Name,Type\n1,Current,U16\n", encoding="utf-8")
    primary = tmp_path / "out.csv"
    primary.write_bytes(b"previous")
    artifact = tmp_path / "out_ir_v3.json"
    artifact.write_bytes(b"{}")
    alias = tmp_path / "alias.json"
    alias.hardlink_to(artifact)
    args = [
        command,
        str(source),
        "--manufacturer",
        "Lab",
        "--model",
        "Meter",
        "--force",
        "-o",
        str(primary),
        "--target",
        "telegraf,ir_json",
        conflict,
        str(alias),
    ]
    with pytest.raises(SystemExit) as result:
        main(args)
    assert result.value.code == 1
    assert alias.samefile(artifact)
    assert artifact.read_bytes() == b"{}"
    assert primary.read_bytes() == b"previous"
    assert not (tmp_path / "out_telegraf.toml").exists()


def test_compile_webdyn_targets_share_native_outputs_and_ledger(tmp_path):
    import json

    from DefFileGenerator.main import main

    source = tmp_path / "input.csv"
    source.write_text("Address,Name,Type\n1,Current,U16\n", encoding="utf-8")
    folder = tmp_path / "Lab/Meter"
    output = folder / "WebdynSunPM/out.csv"
    ini = folder / "WebdynSun/out.ini"
    main(
        [
            "compile",
            str(source),
            "--manufacturer",
            "Lab",
            "--model",
            "Meter",
            "-o",
            str(output),
            "--emit-ini",
            str(ini),
            "--target",
            "webdyn_sunpm,ir_json",
        ]
    )
    assert output.read_bytes().startswith(b"Modbus;")
    assert ini.read_bytes().startswith(b"Modbus_RequestsTables={")
    assert json.loads((folder / "VERSIONS.json").read_bytes())["schema_version"] == "1.0"
    assert json.loads(output.with_name("out_ir_v3.json").read_bytes())["registers"]


@pytest.mark.parametrize("command", ["run", "compile"])
@pytest.mark.parametrize(
    "conflict", ["artifact_dir", "export_file", "primary", "future_primary", "valid"]
)
def test_backend_preflight_checks_directory_layout(tmp_path, command, conflict):
    from DefFileGenerator.main import main

    source = tmp_path / "input.csv"
    source.write_text("Address,Name,Type,Action\n10,Current,U16,4\n", encoding="utf-8")
    primary = tmp_path / "out.csv"
    if conflict != "future_primary":
        primary.write_bytes(b"old")
    exports = tmp_path / "exports"
    if conflict == "artifact_dir":
        (exports / "out_ir_v3.json").mkdir(parents=True)
    elif conflict == "export_file":
        exports.write_bytes(b"old exports")
        exports = exports / "nested"
    elif conflict in ("primary", "future_primary"):
        exports = primary
    args = [
        command,
        str(source),
        "-o",
        str(primary),
        "--manufacturer",
        "Example",
        "--model",
        "Meter",
        "--target",
        "telegraf,ir_json",
        "--export-dir",
        str(exports),
        "--force",
    ]
    if conflict == "valid":
        main(args)
        assert primary.read_bytes().startswith(b"Modbus;")
        assert (exports / "out_telegraf.toml").is_file()
        assert (exports / "out_ir_v3.json").is_file()
        return
    with pytest.raises(SystemExit) as result:
        main(args)
    assert result.value.code == 1
    if conflict == "future_primary":
        assert not primary.exists()
    else:
        assert primary.read_bytes() == b"old"
    assert not (exports / "out_telegraf.toml").exists()


@pytest.mark.parametrize("conflict", ["directory", "ancestor", "descendant"])
def test_compile_rejects_conflicting_auxiliary_directories(tmp_path, conflict):
    from DefFileGenerator.main import main

    source = tmp_path / "input.csv"
    source.write_text("Address,Name,Type\n1,Current,U16\n", encoding="utf-8")
    primary = tmp_path / "out.csv"
    primary.write_bytes(b"old")
    ini = tmp_path / "out.ini"
    score = tmp_path / "score.json"
    if conflict == "directory":
        score.mkdir()
    elif conflict == "ancestor":
        ini = score / ini.name
    else:
        score = ini / score.name
    with pytest.raises(SystemExit) as result:
        main(
            [
                "compile",
                str(source),
                "-o",
                str(primary),
                "--force",
                "--manufacturer",
                "Example",
                "--model",
                "Meter",
                "--emit-ini",
                str(ini),
                "--scorecard-json",
                str(score),
            ]
        )
    assert result.value.code == 1
    assert primary.read_bytes() == b"old"
    assert not ini.exists()
    assert not score.is_file()
