#!/usr/bin/env python3
"""
Unit and integration tests for 'deffilegen batch' CLI subcommand and metadata inference.
"""

from __future__ import annotations

import argparse
import os
import tempfile
from pathlib import Path

import pytest

from DefFileGenerator.main import (
    batch_command,
    infer_metadata_from_filename,
    main,
)


class TestMetadataInference:
    """Tests filename-based manufacturer, model, and category inference."""

    def test_infer_huawei_inverter(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("Huawei_SUN2000_50KTL.pdf")
        assert mfg == "Huawei"
        assert "SUN2000" in model
        assert cat == "Inverter"

    def test_infer_sma_inverter(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("SMA_STP5000TL.xlsx")
        assert mfg == "SMA"
        assert "STP5000TL" in model
        assert cat == "Inverter"

    def test_infer_abb_meter(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("ABB_M4M_Meter_Registers.xlsx")
        assert mfg == "ABB"
        assert cat == "Meter"

    def test_infer_sensor(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("Hukseflux_Pyranometer_SR20.csv")
        assert mfg == "Hukseflux"
        assert cat == "Sensor"

    def test_infer_battery(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("BESS_Battery_Rack_Cell_Telemetry.csv")
        assert cat == "Battery"

    def test_infer_communication_logger(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("Huawei_SmartLogger_SL3000.csv")
        assert mfg == "Huawei"
        assert cat == "Communication"

    def test_infer_io_module(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("Webdyn_Sens_IO_16DI.csv")
        assert mfg == "Webdyn"
        assert cat == "Io"

    def test_infer_generic_fallback(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("unlabeled_document.pdf")
        assert mfg == "Manufacturer"
        assert model == "unlabeled-document"
        assert cat == "Inverter"

    def test_infer_empty_stem(self) -> None:
        mfg, model, cat = infer_metadata_from_filename("___")
        assert mfg == "Manufacturer"
        assert model == "Model"
        assert cat == "Inverter"


class TestBatchCommand:
    """Integration tests for batch processing command."""

    @pytest.mark.parametrize("via_cli", [True, False])
    @pytest.mark.parametrize("conflict", ["hardlink", "consolidation"])
    def test_batch_protects_all_input_documents(self, tmp_path, via_cli, conflict):
        from DefFileGenerator.batch_parser import BatchModbusParser

        source = tmp_path / "docs"
        source.mkdir()
        consolidate = conflict == "consolidation"
        dest = source if consolidate else tmp_path / "out"
        dest.mkdir(exist_ok=True)
        original = b"Address,Name,Type\n0,Current,U16\n"
        for name in ("ABB_A.csv", "ABB_B.csv"):
            (source / name).write_bytes(original)
        link = dest / "abb_a_definition.csv"
        if not consolidate:
            link.hardlink_to(source / "ABB_B.csv")
        if via_cli:
            with pytest.raises(SystemExit) as failure:
                main(
                    [
                        "batch",
                        str(source),
                        "-o",
                        str(dest),
                        "--force",
                        "-j",
                        "2",
                        *(["--consolidate"] if consolidate else []),
                    ]
                )
            assert failure.value.code == 1
        else:
            with pytest.raises(ValueError, match="Ambiguous"):
                BatchModbusParser(workers=2, force=True, consolidate=consolidate).process_directory(
                    source, dest
                )
        assert not (dest / "abb_b_definition.csv").exists()
        assert (source / "ABB_A.csv").read_bytes() == original
        assert (source / "ABB_B.csv").read_bytes() == original
        if not consolidate:
            assert link.samefile(source / "ABB_B.csv")

    def test_batch_rejected_sunspec_is_not_success(self, tmp_path, monkeypatch):
        monkeypatch.setattr(
            "DefFileGenerator.sunspec.generator.verify_file_pillars",
            lambda *args, **kwargs: (False, ["invalid"]),
        )
        source = tmp_path / "ABB_A.csv"
        source.write_text("Address,Name,Type\n0,Current,U16\n", encoding="utf-8")
        dest = tmp_path / "results"
        with pytest.raises(SystemExit) as failure:
            main(["batch", str(source), "-o", str(dest), "--sunspec", "force"])
        assert failure.value.code == 1
        assert not list(dest.glob("*SunSpec*.csv"))

    def test_batch_api_reports_failed_report_write(self, tmp_path):
        from DefFileGenerator.batch_parser import BatchModbusParser

        source = tmp_path / "ABB_A.csv"
        source.write_text("Address,Name,Type\n0,Current,U16\n", encoding="utf-8")
        dest = tmp_path / "results"
        report = tmp_path / "unwritable"
        report.mkdir()
        result = BatchModbusParser().process_directory(tmp_path, dest, report_path=report)
        assert result["failures"] == 1
        assert "report_path" not in result
        assert result["errors"] and report.is_dir()

    @pytest.mark.parametrize("jobs", [1, 2])
    def test_batch_refuses_colliding_destinations_before_dispatch(self, tmp_path, jobs):
        source = tmp_path / "source"
        out = tmp_path / "out"
        for folder in ("a", "b"):
            (source / folder).mkdir(parents=True)
            (source / folder / "SMA_STP.csv").write_text(
                f"Address,Name,Type\n0,Sensor-{folder},U16\n", encoding="utf-8"
            )
        with pytest.raises(SystemExit) as failure:
            main(["batch", str(source), "-r", "-o", str(out), "-j", str(jobs), "--force"])
        assert failure.value.code == 1
        assert not list(out.glob("*.csv"))

    def test_failed_enrichment_preserves_existing_destination(self, tmp_path, monkeypatch):
        from DefFileGenerator import knowledge_miner

        def fail(*args, **kwargs):
            raise OSError("tagging interrupted")

        monkeypatch.setattr(knowledge_miner, "enrich_definition_file", fail)
        source = tmp_path / "SMA_STP.csv"
        source.write_text("Address,Name,Type\n10,Current,U16\n", encoding="utf-8")
        out = tmp_path / "out"
        out.mkdir()
        target = out / "sma_stp_definition.csv"
        target.write_bytes(b"prior")
        with pytest.raises(SystemExit) as failure:
            main(["batch", str(source), "-o", str(out), "--force", "--tag"])
        assert failure.value.code == 1
        assert target.read_bytes() == b"prior"
        assert list(out.iterdir()) == [target]

    def test_batch_missing_directory(self) -> None:
        args = argparse.Namespace(input_dir="non_existent_directory_12345")
        with pytest.raises(SystemExit) as exc:
            batch_command(args)
        assert exc.value.code == 1

    def test_batch_empty_directory(self) -> None:
        with tempfile.TemporaryDirectory() as empty_dir:
            args = argparse.Namespace(
                input_dir=empty_dir,
                output_dir=os.path.join(empty_dir, "out"),
                protocol="modbusRTU",
                category=None,
                manufacturer=None,
                tag=False,
                strict=False,
                force=False,
                report=None,
            )
            with pytest.raises(SystemExit) as exc:
                batch_command(args)
            assert exc.value.code == 1

    def test_batch_conversion_with_sample_excel(self) -> None:
        sample_file = Path("examples/sample_inverter_registers.xlsx")
        assert sample_file.exists()

        with tempfile.TemporaryDirectory() as temp_dir:
            input_dir = os.path.join(temp_dir, "input")
            output_dir = os.path.join(temp_dir, "output")
            os.makedirs(input_dir)

            dest_sample = os.path.join(input_dir, "SampleBrand_ModelX_inverter.xlsx")
            with open(sample_file, "rb") as src, open(dest_sample, "wb") as dst:
                dst.write(src.read())

            report_file = os.path.join(temp_dir, "batch_report.md")

            args = argparse.Namespace(
                input_dir=input_dir,
                output_dir=output_dir,
                protocol="modbusRTU",
                category="Inverter",
                manufacturer="SampleBrand",
                tag=True,
                strict=True,
                force=True,
                report=report_file,
            )

            batch_command(args)

            output_files = list(Path(output_dir).glob("*.csv"))
            assert len(output_files) == 1
            csv_path = output_files[0]
            content = csv_path.read_text(encoding="utf-8-sig")
            assert "Modbus;Inverter;SampleBrand;" in content

            assert os.path.exists(report_file)
            report_content = Path(report_file).read_text(encoding="utf-8")
            assert (
                "Rapport Technique" in report_content
                or "Technical Report" in report_content
                or "SampleBrand" in report_content
            )

    def test_batch_cli_dispatch(self) -> None:
        sample_file = Path("examples/sample_inverter_registers.xlsx")
        assert sample_file.exists()

        with tempfile.TemporaryDirectory() as temp_dir:
            out_dir = os.path.join(temp_dir, "cli_out")
            main(
                [
                    "batch",
                    str(sample_file),
                    "-o",
                    out_dir,
                    "--force",
                ]
            )
            output_files = list(Path(out_dir).glob("*.csv"))
            assert len(output_files) >= 1

    def test_batch_skip_existing_without_force(self) -> None:
        sample_file = Path("examples/sample_inverter_registers.xlsx")
        with tempfile.TemporaryDirectory() as temp_dir:
            input_dir = os.path.join(temp_dir, "input")
            output_dir = os.path.join(temp_dir, "output")
            os.makedirs(input_dir)
            os.makedirs(output_dir)

            dest_sample = os.path.join(input_dir, "SampleBrand_ModelX_inverter.xlsx")
            with open(sample_file, "rb") as src, open(dest_sample, "wb") as dst:
                dst.write(src.read())

            # Pre-create the output file
            existing_out = os.path.join(output_dir, "samplebrand_modelx_inverter_definition.csv")
            with open(existing_out, "w") as f:
                f.write("existing content")

            args = argparse.Namespace(
                input_dir=input_dir,
                output_dir=output_dir,
                protocol="modbusRTU",
                category="Inverter",
                manufacturer="SampleBrand",
                tag=False,
                strict=False,
                force=False,
                report=None,
            )
            batch_command(args)

            # Check that existing content was not overwritten
            assert Path(existing_out).read_text() == "existing content"

    def test_batch_skip_unsupported_extensions(self) -> None:
        with tempfile.TemporaryDirectory() as temp_dir:
            input_dir = os.path.join(temp_dir, "input")
            output_dir = os.path.join(temp_dir, "output")
            os.makedirs(input_dir)

            dummy_txt = os.path.join(input_dir, "notes.txt")
            Path(dummy_txt).write_text("not supported")

            args = argparse.Namespace(
                input_dir=input_dir,
                output_dir=output_dir,
                protocol="modbusRTU",
                category=None,
                manufacturer=None,
                tag=False,
                strict=False,
                force=False,
                report=None,
            )
            with pytest.raises(SystemExit) as exc:
                batch_command(args)
            assert exc.value.code == 1

    def test_batch_recursive_scanning(self) -> None:
        sample_file = Path("examples/sample_inverter_registers.xlsx")
        with tempfile.TemporaryDirectory() as temp_dir:
            input_dir = os.path.join(temp_dir, "input")
            sub_dir = os.path.join(input_dir, "subdir", "deep")
            output_dir = os.path.join(temp_dir, "output")
            os.makedirs(sub_dir)

            dest_sample = os.path.join(sub_dir, "Huawei_SUN2000_inverter.xlsx")
            with open(sample_file, "rb") as src, open(dest_sample, "wb") as dst:
                dst.write(src.read())

            args = argparse.Namespace(
                input_dir=input_dir,
                output_dir=output_dir,
                protocol="modbusRTU",
                category="Inverter",
                manufacturer=None,
                tag=False,
                strict=False,
                force=True,
                report=None,
                recursive=True,
                jobs=1,
            )
            batch_command(args)
            output_files = list(Path(output_dir).glob("*.csv"))
            assert len(output_files) == 1

    def test_batch_parallel_jobs(self) -> None:
        sample_file = Path("examples/sample_inverter_registers.xlsx")
        with tempfile.TemporaryDirectory() as temp_dir:
            input_dir = os.path.join(temp_dir, "input")
            output_dir = os.path.join(temp_dir, "output")
            os.makedirs(input_dir)

            for i in range(3):
                dest = os.path.join(input_dir, f"SMA_STP{i}_inverter.xlsx")
                with open(sample_file, "rb") as src, open(dest, "wb") as dst:
                    dst.write(src.read())

            args = argparse.Namespace(
                input_dir=input_dir,
                output_dir=output_dir,
                protocol="modbusRTU",
                category="Inverter",
                manufacturer="SMA",
                tag=False,
                strict=False,
                force=True,
                report=None,
                recursive=False,
                jobs=3,
            )
            batch_command(args)
            output_files = list(Path(output_dir).glob("*.csv"))
            assert len(output_files) == 3

    def test_batch_cli_recursive_and_jobs_flags(self) -> None:
        sample_file = Path("examples/sample_inverter_registers.xlsx")
        with tempfile.TemporaryDirectory() as temp_dir:
            out_dir = os.path.join(temp_dir, "out")
            main(
                [
                    "batch",
                    str(sample_file),
                    "-o",
                    out_dir,
                    "-r",
                    "-j",
                    "2",
                    "--force",
                ]
            )
            output_files = list(Path(out_dir).glob("*.csv"))
            assert len(output_files) >= 1

    @pytest.mark.parametrize("suffix", [".json", ".JsOn"])
    def test_batch_directory_discovers_json(self, tmp_path: Path, suffix: str) -> None:
        source_dir = tmp_path / "sources"
        source_dir.mkdir()
        (source_dir / f"ABB_Meter{suffix}").write_text(
            '[{"Address": "10", "Name": "Current", "Type": "U16"}]', encoding="utf-8"
        )
        output_dir = tmp_path / "output"

        main(["batch", str(source_dir), "-o", str(output_dir), "--sunspec", "off"])

        [definition] = output_dir.glob("*.csv")
        assert ";10;U16;;Current;" in definition.read_text(encoding="utf-8")

    @pytest.mark.parametrize("jobs", [1, 2])
    def test_batch_reports_partial_failure(self, tmp_path: Path, jobs: int) -> None:
        source_dir = tmp_path / "sources"
        source_dir.mkdir()
        (source_dir / "ABB_Valid.csv").write_text(
            "Address,Name,Type\n10,Current,U16\n", encoding="utf-8"
        )
        (source_dir / "ABB_Invalid.csv").write_text("no valid table\n", encoding="utf-8")
        output_dir = tmp_path / "output"

        with pytest.raises(SystemExit) as exc:
            main(
                [
                    "batch",
                    str(source_dir),
                    "-o",
                    str(output_dir),
                    "-j",
                    str(jobs),
                    "--sunspec",
                    "off",
                ]
            )

        assert exc.value.code == 1
        [definition] = output_dir.glob("*.csv")
        assert ";10;U16;;Current;" in definition.read_text(encoding="utf-8")


def test_batch_updates_final_version_ledger(tmp_path):
    import hashlib
    import json

    source = tmp_path / "ABB_Meter.csv"
    source.write_text("Address,Name,Type\n1,Power,U16\n")
    output = tmp_path / "Lab" / "Meter" / "WebdynSunPM"
    main(["batch", str(source), "-o", str(output), "--sunspec", "off"])
    [csv_path] = output.glob("*.csv")
    files = json.loads((output.parent / "VERSIONS.json").read_bytes())["files"]
    assert (
        files["WebdynSunPM/" + csv_path.name]["sha256"]
        == hashlib.sha256(csv_path.read_bytes()).hexdigest()
    )


def test_batch_command_skip_existing_and_exceptions(tmp_path: Path) -> None:
    import argparse

    from DefFileGenerator.main import batch_command

    in_dir = tmp_path / "batch_input"
    in_dir.mkdir()
    out_dir = tmp_path / "batch_output"
    out_dir.mkdir()

    csv_doc = in_dir / "Huawei_SUN2000.csv"
    csv_doc.write_text("Address,Name,Type\n100,Power,U16\n", encoding="utf-8")

    expected_out = out_dir / "huawei_sun2000_definition.csv"
    expected_out.write_text("existing content", encoding="utf-8")

    args = argparse.Namespace(
        input_dir=str(in_dir),
        output_dir=str(out_dir),
        tag=False,
        strict=False,
        force=False,
        report=None,
        protocol="modbusRTU",
        manufacturer=None,
        category=None,
    )
    batch_command(args)
    assert expected_out.read_text(encoding="utf-8") == "existing content"

    empty_csv = in_dir / "Empty_Meter.csv"
    empty_csv.write_text("JustHeaderWithoutRegisters\n", encoding="utf-8")
    with pytest.raises(SystemExit) as exc:
        batch_command(args)
    assert exc.value.code == 1
