"""
Unit and integration tests for Windows 11 Desktop Application (DefFileGenerator.gui).
"""

from __future__ import annotations

import logging
import os
import queue
import sys
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import DefFileGenerator.gui as gui_module
import DefFileGenerator.gui_parts as gui_parts_module
from DefFileGenerator.core.compiler import CompileOptions, CompileResult, QualityScorecard
from DefFileGenerator.def_gen import ValidationIssue, ValidationReport
from DefFileGenerator.extractor import SUPPORTED_EXTRACT_EXTENSIONS
from DefFileGenerator.gui import (
    EQUIPMENT_TEMPLATES,
    DefFileGenApp,
    QueueLogHandler,
)
from DefFileGenerator.gui_parts.convert_worker import _build_extract_filetypes
from DefFileGenerator.gui_parts.wiring_preview_dialog import (
    WiringPreviewDialog,
    extract_wiring_summary,
    find_existing_wiring_png,
    load_wiring_photo_image,
    render_wiring_diagram_png,
)
from DefFileGenerator.project_layout import PROJECT_LAYOUT


def _ensure_tcl_env() -> None:
    """Populate TCL_LIBRARY / TK_LIBRARY from sys.base_prefix when missing in venvs."""
    tcl_root = Path(sys.base_prefix) / "tcl"
    if not tcl_root.is_dir():
        return
    if "TCL_LIBRARY" not in os.environ:
        for candidate in ("tcl8.6", "tcl8.7", "tcl9.0"):
            p = tcl_root / candidate
            if (p / "init.tcl").is_file():
                os.environ["TCL_LIBRARY"] = str(p)
                break
    if "TK_LIBRARY" not in os.environ:
        for candidate in ("tk8.6", "tk8.7", "tk9.0"):
            p = tcl_root / candidate
            if (p / "tk.tcl").is_file():
                os.environ["TK_LIBRARY"] = str(p)
                break


def _create_hidden_root(*, use_ctk: bool) -> gui_module.tk.Tk:
    """Create a withdrawn Tk/CTk root, recovering from missing init.tcl env on Windows."""
    try:
        root = gui_module.ctk.CTk() if use_ctk else gui_module.tk.Tk()
    except gui_module.tk.TclError:
        _ensure_tcl_env()
        root = gui_module.ctk.CTk() if use_ctk else gui_module.tk.Tk()
    root.withdraw()
    return root


class TestGUIComponents(unittest.TestCase):
    def test_public_exports_preserved(self) -> None:
        """Verifies all required public symbols remain exported on gui and gui_parts."""
        expected_parts = (
            "DefFileGenApp",
            "ConvertTabMixin",
            "ValidatorTabMixin",
            "CatalogBrowserTabMixin",
            "TemplatesLogsMixin",
            "WiringPreviewDialog",
            "QueueLogHandler",
            "EQUIPMENT_TEMPLATES",
            "HAS_CUSTOMTKINTER",
            "is_customtkinter_enabled",
            "_has_meta_token",
            "_inspect_excel_sheets",
            "infer_metadata_from_path",
        )
        for name in expected_parts:
            self.assertTrue(hasattr(gui_module, name), f"DefFileGenerator.gui missing {name}")
            if name != "DefFileGenApp" and name != "HAS_CUSTOMTKINTER":
                self.assertTrue(
                    hasattr(gui_parts_module, name), f"DefFileGenerator.gui_parts missing {name}"
                )

    def test_supported_extract_extensions_wired_into_file_dialog(self) -> None:
        """Verifies file dialog filters cover 100% of SUPPORTED_EXTRACT_EXTENSIONS."""
        filetypes = _build_extract_filetypes()
        self.assertGreaterEqual(len(filetypes), 2)
        all_label, all_patterns = filetypes[0]
        self.assertIn("All supported", all_label)
        for ext in SUPPORTED_EXTRACT_EXTENSIONS:
            self.assertIn(f"*{ext}", all_patterns)

    def test_equipment_templates_structure(self) -> None:
        """Verifies all equipment templates have valid registers and descriptions."""
        self.assertIn("Inverter", EQUIPMENT_TEMPLATES)
        self.assertIn("Meter", EQUIPMENT_TEMPLATES)
        self.assertIn("Sensor", EQUIPMENT_TEMPLATES)
        self.assertIn("Battery", EQUIPMENT_TEMPLATES)
        self.assertIn("WeatherStation", EQUIPMENT_TEMPLATES)
        self.assertIn("Generic", EQUIPMENT_TEMPLATES)

        for name, data in EQUIPMENT_TEMPLATES.items():
            self.assertIn("description", data)
            self.assertIn("registers", data)
            self.assertGreater(len(data["registers"]), 0)
            for reg in data["registers"]:
                self.assertEqual(
                    len(reg), 11, f"Template {name} register {reg} has invalid column count"
                )

    def test_queue_log_handler(self) -> None:
        """Verifies thread-safe log handler pushes records into the queue."""
        log_q: queue.Queue[tuple[str, str]] = queue.Queue()
        handler = QueueLogHandler(log_q)
        record = logging.LogRecord(
            name="test_logger",
            level=logging.INFO,
            pathname="test.py",
            lineno=1,
            msg="Hello Windows 11",
            args=(),
            exc_info=None,
        )
        handler.emit(record)
        level, msg = log_q.get_nowait()
        self.assertEqual(level, "INFO")
        self.assertIn("Hello Windows 11", msg)


class TestDefFileGenApp(unittest.TestCase):
    root: gui_module.tk.Tk
    app: DefFileGenApp

    @classmethod
    def setUpClass(cls) -> None:
        try:
            cls.root = _create_hidden_root(use_ctk=bool(gui_module.HAS_CUSTOMTKINTER))
            cls.app = DefFileGenApp(cls.root)
        except Exception as e:
            raise unittest.SkipTest(f"GUI environment not available: {e}") from e

    @classmethod
    def tearDownClass(cls) -> None:
        try:
            cls.app._on_close()
        except Exception:
            try:
                cls.root.destroy()
            except Exception:
                pass

    def test_app_initialization(self) -> None:
        """Checks app state and UI controls (including Compiler, Catalog, Scorecard) are instantiated."""
        self.assertIsNotNone(self.app.entry_input_file)
        self.assertIsNotNone(self.app.entry_mfg)
        self.assertIsNotNone(self.app.entry_model)
        self.assertIsNotNone(self.app.tree_preview)
        self.assertIsNotNone(self.app.tree_issues)
        self.assertIsNotNone(self.app.tree_catalog)
        self.assertIsNotNone(self.app.opt_addr_convention)
        self.assertIsNotNone(self.app.opt_byte_order)
        self.assertIsNotNone(self.app.opt_dedup_policy)
        self.assertIsNotNone(self.app.var_verify_loopback)
        self.assertIsNotNone(self.app.var_emit_classic_ini)
        self.assertIsNotNone(self.app.lbl_scorecard_headline)
        self.assertIsNotNone(self.app.lbl_val_scorecard_headline)
        self.assertFalse(self.app.is_processing)

    def test_build_compile_options_parity(self) -> None:
        """Verifies UI controls map accurately into CompileOptions."""
        self.app._reset_form()
        self.app.opt_addr_convention.set("modicon5")
        self.app.opt_byte_order.set("CDAB")
        self.app.opt_dedup_policy.set("drop")
        self.app.var_sort_registers.set(True)
        self.app.var_canonicalize_units.set(False)
        self.app.var_emit_classic_ini.set(True)
        self.app.var_verify_loopback.set(True)
        self.app.var_enable_ocr.set(True)
        self.app.export_target_vars["home_assistant"].set(True)
        self.app.export_target_vars["sunspec_json"].set(True)

        opts = self.app._build_compile_options(
            mfg="SMA",
            model="STP50",
            protocol="modbusTCP",
            category="Inverter",
            offset=10,
            sheet_name="Registers",
        )
        self.assertIsInstance(opts, CompileOptions)
        self.assertEqual(opts.address_convention, "modicon5")
        self.assertEqual(opts.byte_order, "CDAB")
        self.assertEqual(opts.deduplicate_policy, "drop")
        self.assertTrue(opts.sort_registers)
        self.assertFalse(opts.canonicalize_units)
        self.assertTrue(opts.emit_classic_ini)
        self.assertTrue(opts.verify_loopback)
        self.assertTrue(opts.enable_ocr)
        self.assertEqual(opts.address_offset, 10)
        self.assertEqual(opts.sheet_name, "Registers")
        self.assertEqual(opts.export_targets, ("home_assistant", "sunspec_json"))
        self.app._reset_form()

    def test_definition_compiler_end_to_end_with_ini_loopback_and_scorecard(self) -> None:
        """Tests full background DefinitionCompiler run with Modicon5, byte_order, INI, loopback, and targets."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp = Path(tmp_dir)
            src = tmp / "Huawei_SUN2000_Registers.csv"
            src.write_text(
                "Address,Name,Type,Unit,CoefA,Access\n"
                "40001,Grid Voltage,U16,V,0.1,R\n"
                "40002,Active Power,U32,W,1,R\n",
                encoding="utf-8",
            )
            out_csv = tmp / "INV_Huawei_SUN2000.csv"

            self.app._reset_form()
            self.app.entry_input_file.delete(0, "end")
            self.app.entry_input_file.insert(0, str(src))
            self.app.entry_output_file.delete(0, "end")
            self.app.entry_output_file.insert(0, str(out_csv))
            self.app.entry_mfg.delete(0, "end")
            self.app.entry_mfg.insert(0, "Huawei")
            self.app.entry_model.delete(0, "end")
            self.app.entry_model.insert(0, "SUN2000")
            self.app.opt_protocol.set("modbusRTU")
            self.app.opt_category.set("Inverter")
            self.app.opt_addr_convention.set("modicon5")
            self.app.opt_byte_order.set("CDAB")
            self.app.var_emit_classic_ini.set(True)
            self.app.var_verify_loopback.set(True)
            self.app.export_target_vars["home_assistant"].set(True)

            with patch.object(gui_module.messagebox, "showinfo") as mock_info:
                worker = self.app._start_conversion_thread()
                self.assertIsNotNone(worker)
                assert worker is not None
                worker.join(timeout=15.0)
                self.assertFalse(worker.is_alive())
                self.assertGreaterEqual(self.app._drain_ui_queue(), 1)
                mock_info.assert_called_once()

            self.assertTrue(out_csv.is_file())
            out_ini = out_csv.with_suffix(".ini")
            self.assertTrue(out_ini.is_file())
            ha_yaml = tmp / "INV_Huawei_SUN2000_home_assistant.yaml"
            self.assertTrue(ha_yaml.is_file())

            result = self.app.last_compile_result
            self.assertIsNotNone(result)
            assert result is not None
            self.assertTrue(result.success)
            self.assertIsNotNone(result.loopback)
            assert result.loopback is not None
            self.assertTrue(result.loopback["passed"])
            self.assertGreater(result.scorecard.score, 0)

            csv_text = out_csv.read_text(encoding="utf-8-sig")
            self.assertIn(";0;U16;", csv_text)
            self.assertIn(";1;U32_W;", csv_text)
            self.assertIn("Quality:", str(self.app.lbl_scorecard_headline.cget("text")))
            self.assertIn("Loopback PASS", str(self.app.lbl_scorecard_headline.cget("text")))
            self.assertEqual(len(self.app.tree_preview.get_children()), 2)
            self.app._reset_form()

    def test_conversion_stale_token_rejection(self) -> None:
        """Stale compile tokens must not overwrite current state or re-enable widgets prematurely."""
        mock_rows = [
            {
                "RegisterType": "Holding",
                "Address": "40001",
                "Type": "U16",
                "Name": "Voltage",
                "Tag": "U_AC_1",
                "Factor": "1",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            }
        ]
        mock_report = ValidationReport(
            is_valid=True, register_count=1, issues=[], stats={"errors": 0, "warnings": 0}
        )
        self.app.last_generated_file = "current.csv"
        self.app._compile_token = 10
        with patch.object(gui_module.messagebox, "showinfo") as mock_info:
            self.app._on_conversion_success("stale.csv", mock_rows, mock_report, None, 9)
            mock_info.assert_not_called()
        self.assertEqual(self.app.last_generated_file, "current.csv")

        with patch.object(gui_module.messagebox, "showerror") as mock_err:
            self.app._on_conversion_error("stale error", 9)
            mock_err.assert_not_called()

    def test_on_conversion_success_callback(self) -> None:
        """Tests UI update on conversion completion (legacy 3-arg signature + scorecard)."""
        mock_rows = [
            {
                "RegisterType": "Holding",
                "Address": "40001",
                "Type": "U16",
                "Name": "Active Power",
                "Tag": "P_AC",
                "Factor": "1",
                "Offset": "0",
                "Unit": "W",
                "Action": "4",
            }
        ]
        mock_report = ValidationReport(
            is_valid=True,
            register_count=1,
            issues=[],
            stats={"errors": 0, "warnings": 0, "types": {"3": 1}, "registers": 1},
        )
        mock_scorecard = QualityScorecard(
            score=96,
            grade="A+",
            dimensions={
                "syntax_and_pillars": 40,
                "overlap_hygiene": 15,
                "semantic_tags": 20,
                "units_and_scaling": 15,
                "verification_and_packing": 6,
            },
            metrics={"register_count": 1, "tag_coverage_pct": 100.0},
        )
        mock_res = CompileResult(
            success=True,
            is_valid=True,
            register_count=1,
            csv_content="",
            output_csv=Path("test_out.csv"),
            validation=mock_report,
            scorecard=mock_scorecard,
        )
        with patch.object(gui_module.messagebox, "showinfo") as mock_box:
            self.app._on_conversion_success("test_out.csv", mock_rows, mock_report, mock_res)
            mock_box.assert_called_once()
            self.assertEqual(self.app.last_generated_file, "test_out.csv")
            self.assertEqual(len(self.app.tree_preview.get_children()), 1)
            self.assertIn("96/100 (A+)", str(self.app.lbl_scorecard_headline.cget("text")))

    def test_on_conversion_error_callback(self) -> None:
        """Tests UI update on conversion error."""
        with patch.object(gui_module.messagebox, "showerror") as mock_box:
            self.app._on_conversion_error("Extraction failed badly")
            mock_box.assert_called_once()
            self.assertFalse(self.app.is_processing)

    def test_run_validation_valid_file_updates_scorecard(self) -> None:
        """Tests validator tab execution on a valid file including QualityScorecard rendering."""
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".csv", delete=False, newline="", encoding="utf-8"
        ) as f:
            f.write("modbusRTU;Inverter;Huawei;SUN2000;;;;;;;\n")
            f.write("1;3;40001;U16;;Active Power;P_AC;1.0;0.0;W;4\n")
            filepath = f.name

        try:
            self.app.entry_val_file.delete(0, "end")
            self.app.entry_val_file.insert(0, filepath)
            self.app._run_validation()

            report = self.app.last_validation_report
            self.assertIsNotNone(report)
            assert report is not None
            self.assertTrue(report.is_valid)
            self.assertEqual(report.register_count, 1)
            self.assertIn("Quality:", str(self.app.lbl_val_scorecard_headline.cget("text")))
        finally:
            try:
                os.unlink(filepath)
            except OSError:
                pass

    def test_run_validation_with_loopback_toggle(self) -> None:
        """Tests validator tab loopback verification via VirtualModbusServer."""
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".csv", delete=False, newline="", encoding="utf-8"
        ) as f:
            f.write("Modbus;Inverter;Huawei;SUN2000;;;;;;;\r\n")
            f.write("1;3;40001;U16;;Active Power;P_AC;1.000000;0.000000;W;4\r\n")
            filepath = f.name

        try:
            self.app.entry_val_file.delete(0, "end")
            self.app.entry_val_file.insert(0, filepath)
            self.app.var_val_loopback.set(True)
            worker = self.app._start_validation_thread()
            self.assertIsNotNone(worker)
            assert worker is not None
            worker.join(timeout=10.0)
            self.assertGreaterEqual(self.app._drain_ui_queue(), 1)
            self.assertIn("Loopback PASS", str(self.app.lbl_val_scorecard_headline.cget("text")))
        finally:
            self.app.var_val_loopback.set(False)
            try:
                os.unlink(filepath)
            except OSError:
                pass

    def test_run_validation_invalid_file(self) -> None:
        """Tests validator tab execution on an invalid file."""
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".csv", delete=False, newline="", encoding="utf-8"
        ) as f:
            f.write("modbusRTU;Inverter;Huawei;SUN2000;;;;;;;\n")
            f.write("1;3;40001;INVALID;;Active Power;active_power;1.0;0.0;W;4\n")
            filepath = f.name

        try:
            self.app.entry_val_file.delete(0, "end")
            self.app.entry_val_file.insert(0, filepath)
            self.app._run_validation()

            report = self.app.last_validation_report
            self.assertIsNotNone(report)
            assert report is not None
            self.assertFalse(report.is_valid)
            self.assertGreater(len(self.app.tree_issues.get_children()), 0)
        finally:
            try:
                os.unlink(filepath)
            except OSError:
                pass

    def test_export_validation_report(self) -> None:
        """Tests exporting validation report to a text file."""
        self.app.last_validation_report = ValidationReport(
            is_valid=False,
            register_count=2,
            issues=[
                ValidationIssue(
                    line=3,
                    severity="ERROR",
                    code="DUPLICATE_TAG",
                    field="Tag",
                    message="Duplicate tag",
                )
            ],
            stats={"errors": 1, "warnings": 0, "types": {}, "registers": 2},
        )
        with tempfile.NamedTemporaryFile(suffix=".txt", delete=False) as f:
            out_path = f.name

        try:
            with patch.object(gui_module.filedialog, "asksaveasfilename", return_value=out_path):
                with patch.object(gui_module.messagebox, "showinfo") as mock_info:
                    self.app._export_validation_report()
                    mock_info.assert_called_once()
            self.assertTrue(os.path.exists(out_path))
            with open(out_path, encoding="utf-8") as f:
                content = f.read()
            self.assertIn("WEBDYNSUNPM AUDIT AND VALIDATION REPORT", content)
            self.assertIn("DUPLICATE_TAG", content)
        finally:
            try:
                os.unlink(out_path)
            except OSError:
                pass

    def test_catalog_browser_search_select_and_open_in_validator(self) -> None:
        """Tests CatalogBrowserTabMixin searching production/ & catalog/, skipping sources/, scorecard & validator handoff."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp = Path(tmp_dir)
            prod_dir = tmp / "production" / "Huawei" / "SUN2000" / "WebdynSunPM"
            prod_dir.mkdir(parents=True)
            inv_csv = prod_dir / "INV_Huawei_SUN2000.csv"
            inv_csv.write_text(
                "modbusRTU;Inverter;Huawei;SUN2000;;;;;;;\r\n"
                "1;3;40001;U16;;Grid Voltage;U_AC_1;0.100000;0.000000;V;4\r\n",
                encoding="utf-8",
            )

            cat_dir = tmp / "catalog" / "Gill"
            cat_dir.mkdir(parents=True)
            sen_csv = cat_dir / "SEN_Gill_MaxiMet.csv"
            sen_csv.write_text(
                "modbusRTU;Sensor;Gill;MaxiMet;;;;;;;\r\n"
                "1;4;100;U16;;Wind Speed;WIND_SPEED;0.100000;0.000000;m/s;4\r\n",
                encoding="utf-8",
            )

            # Decoy CSV inside sources/ must NEVER be scanned by catalog browser
            decoy_dir = tmp / "production" / "sources" / "Secret"
            decoy_dir.mkdir(parents=True)
            (decoy_dir / "INV_Secret_Decoy.csv").write_text(
                "modbusRTU;Inverter;Secret;Decoy;;;;;;;\r\n1;3;1;U16;;Test;U_AC_1;1.0;0.0;V;4\r\n",
                encoding="utf-8",
            )

            self.app._catalog_roots = [tmp / "production", tmp / "catalog"]
            try:
                self.app.entry_cat_search.delete(0, "end")
                self.app.opt_cat_prefix.set("All")
                worker = self.app._start_catalog_search_thread()
                self.assertIsNotNone(worker)
                assert worker is not None
                worker.join(timeout=5.0)
                self.assertGreaterEqual(self.app._drain_ui_queue(), 1)

                children = self.app.tree_catalog.get_children()
                self.assertEqual(len(children), 2)
                filenames = {self.app._catalog_entry_map[iid].filename for iid in children}
                self.assertEqual(filenames, {"INV_Huawei_SUN2000.csv", "SEN_Gill_MaxiMet.csv"})

                # Filter by prefix SEN
                self.app.opt_cat_prefix.set("SEN")
                worker2 = self.app._start_catalog_search_thread()
                assert worker2 is not None
                worker2.join(timeout=5.0)
                self.app._drain_ui_queue()
                sen_children = self.app.tree_catalog.get_children()
                self.assertEqual(len(sen_children), 1)

                # Select entry -> triggers QualityScorecard background worker
                self.app.tree_catalog.selection_set(sen_children[0])
                inspect_thread = self.app._on_catalog_entry_selected()
                self.assertIsNotNone(inspect_thread)
                assert inspect_thread is not None
                inspect_thread.join(timeout=5.0)
                self.app._drain_ui_queue()
                self.assertIn("Quality:", str(self.app.lbl_cat_scorecard_headline.cget("text")))

                # Open in Validator
                self.app._open_selected_catalog_in_validator()
                self.assertEqual(Path(self.app.entry_val_file.get()), sen_csv.resolve())
                self.app._drain_ui_queue()

                # Stale catalog token guard
                stale_token = self.app._catalog_token - 1
                self.app._apply_catalog_results(stale_token, [], 0, 0)
                self.assertEqual(len(self.app.tree_catalog.get_children()), 1)
            finally:
                self.app._catalog_roots = None

    def test_wiring_preview_dialog_render_and_headless_fallback(self) -> None:
        """Tests WiringPreviewDialog rendering, save PNG, close cleanup, and ImageTk fallback."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            tmp = Path(tmp_dir)
            csv_path = tmp / "INV_Huawei_SUN2000.csv"
            csv_path.write_text(
                "modbusRTU;Inverter;Huawei;SUN2000;;;;;;;\r\n"
                "1;3;40001;U16;;Grid Voltage;U_AC_1;0.100000;0.000000;V;4\r\n",
                encoding="utf-8",
            )
            png_out = tmp / "direct_wiring.png"
            render_wiring_diagram_png(csv_path, png_out, production_root=tmp)
            self.assertTrue(png_out.is_file())
            self.assertIn("Huawei SUN2000", extract_wiring_summary(csv_path))

            # Verify existing PNG lookup under docs/images/ranges/
            docs_dir = tmp / "docs"
            ranges_dir = docs_dir / "images" / "ranges"
            ranges_dir.mkdir(parents=True)
            from DefFileGenerator.wiring_illustrations import safe_name as wiring_safe_name

            cached_png = ranges_dir / wiring_safe_name(Path("INV_Huawei_SUN2000.csv"))
            cached_png.write_bytes(png_out.read_bytes())
            self.assertEqual(
                find_existing_wiring_png(csv_path, production_root=tmp, docs_root=docs_dir),
                cached_png,
            )

            # Headless ImageTk fallback when ImageTk is unavailable
            with patch("DefFileGenerator.gui_parts.wiring_preview_dialog.HAS_IMAGETK", False):
                photo, size = load_wiring_photo_image(png_out, self.root)
                self.assertIsNone(photo)
                self.assertEqual(size, (1200, 700))

            # Full WiringPreviewDialog background render + Save PNG + cleanup
            dlg = WiringPreviewDialog(
                self.root,
                csv_path,
                production_root=tmp,
                docs_root=tmp / "missing_docs",
            )
            try:
                # Wait for background render thread to push callback and drain
                import time

                deadline = time.monotonic() + 5.0
                while dlg._png_path is None and time.monotonic() < deadline:
                    dlg.drain_queue()
                    time.sleep(0.02)
                self.assertIsNotNone(dlg._png_path)
                assert dlg._png_path is not None
                self.assertTrue(dlg._png_path.is_file())

                saved_copy = tmp / "saved_copy.png"
                with (
                    patch.object(
                        gui_module.filedialog, "asksaveasfilename", return_value=str(saved_copy)
                    ),
                    patch.object(gui_module.messagebox, "showinfo") as mock_saved,
                ):
                    dlg.save_png_as()
                    mock_saved.assert_called_once()
                self.assertTrue(saved_copy.is_file())
            finally:
                temp_dir = dlg._temp_dir
                dlg.close()
                self.assertFalse(temp_dir.exists())

    def test_search_and_filter_live(self) -> None:
        """Verifies real-time multi-token register filtering and count updates."""
        mock_rows = [
            {
                "RegisterType": "Holding",
                "Address": "40001",
                "Type": "U16",
                "Name": "Grid Voltage",
                "Tag": "grid_voltage",
                "Factor": "0.1",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            },
            {
                "RegisterType": "Holding",
                "Address": "40002",
                "Type": "U16",
                "Name": "Grid Frequency",
                "Tag": "grid_freq",
                "Factor": "0.01",
                "Offset": "0",
                "Unit": "Hz",
                "Action": "4",
            },
            {
                "RegisterType": "Holding",
                "Address": "40003",
                "Type": "U32",
                "Name": "Active Power",
                "Tag": "active_power",
                "Factor": "1.0",
                "Offset": "0",
                "Unit": "W",
                "Action": "4",
            },
            {
                "RegisterType": "Holding",
                "Address": "40005",
                "Type": "U16",
                "Name": "Battery SOC",
                "Tag": "battery_soc",
                "Factor": "1.0",
                "Offset": "0",
                "Unit": "%",
                "Action": "4",
            },
        ]
        self.app.extracted_rows = list(mock_rows)
        self.app.current_preview_rows = list(mock_rows)
        self.app._populate_preview_table(self.app.current_preview_rows)
        self.assertEqual(len(self.app.tree_preview.get_children()), 4)

        self.app.entry_search.delete(0, "end")
        self.app.entry_search.insert(0, "grid")
        self.app._on_search_filter_changed()
        self.assertEqual(len(self.app.tree_preview.get_children()), 2)
        self.assertIn("2 / 4 matching", self.app.lbl_filter_count.cget("text"))

        self.app.entry_search.delete(0, "end")
        self.app.entry_search.insert(0, "grid freq")
        self.app._on_search_filter_changed()
        self.assertEqual(len(self.app.tree_preview.get_children()), 1)

        self.app.entry_search.delete(0, "end")
        self.app.entry_search.insert(0, "40003")
        self.app._on_search_filter_changed()
        self.assertEqual(len(self.app.tree_preview.get_children()), 1)

        self.app._clear_search_filter()
        self.assertEqual(len(self.app.tree_preview.get_children()), 4)
        self.assertIn("4 registers displayed", self.app.lbl_filter_count.cget("text"))

    def test_reset_form(self) -> None:
        """Verifies 1-click Reset restores default parameters, compiler options, and clears preview."""
        self.app.entry_mfg.delete(0, "end")
        self.app.entry_mfg.insert(0, "CustomManufacturer")
        self.app.entry_model.delete(0, "end")
        self.app.entry_model.insert(0, "CustomModel")
        self.app.entry_input_file.delete(0, "end")
        self.app.entry_input_file.insert(0, "C:/dummy/input.xlsx")
        self.app.opt_addr_convention.set("modicon5")
        self.app.var_verify_loopback.set(True)

        self.app._reset_form()
        self.assertEqual(self.app.entry_mfg.get(), "Huawei")
        self.assertEqual(self.app.entry_model.get(), "SUN2000")
        self.assertEqual(self.app.entry_input_file.get(), "")
        self.assertEqual(self.app.opt_addr_convention.get(), "none")
        self.assertFalse(self.app.var_verify_loopback.get())
        self.assertEqual(len(self.app.tree_preview.get_children()), 0)
        self.assertIsNone(self.app.last_generated_file)

    def test_row_double_click_inspection(self) -> None:
        """Verifies double-clicking a row opens detailed register dialog."""
        mock_row = [
            {
                "RegisterType": "Holding",
                "Address": "40001",
                "Type": "U16",
                "Name": "AC Phase A Voltage",
                "Tag": "u_ac_a",
                "Factor": "0.1",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            }
        ]
        self.app.extracted_rows = list(mock_row)
        self.app.current_preview_rows = list(mock_row)
        self.app._populate_preview_table(self.app.current_preview_rows)

        children = self.app.tree_preview.get_children()
        self.assertGreater(len(children), 0)
        self.app.tree_preview.selection_set(children[0])

        with patch.object(gui_module.messagebox, "showinfo") as mock_box:
            self.app._on_tree_row_double_click()
            mock_box.assert_called_once()
            title, content = mock_box.call_args[0]
            self.assertEqual(title, "Register Information")
            self.assertIn("AC Phase A Voltage", content)
            self.assertIn("40001", content)
            self.assertIn("u_ac_a", content)

    def test_error_guidance_messages(self) -> None:
        """Verifies user-friendly error dialog includes actionable hints."""
        with patch.object(gui_module.messagebox, "showerror") as mock_box:
            self.app._on_conversion_error("No register could be mapped to standard Modbus fields.")
            mock_box.assert_called_once()
            _title, content = mock_box.call_args[0]
            self.assertIn("Helpful Tips", content)
            self.assertIn("Worksheet", content)

    def test_excel_sheets_inspection_and_selector(self) -> None:
        """Verifies multi-sheet Excel inspection and automatic dropdown options."""
        mars_file = PROJECT_LAYOUT.mars_workbook
        tmp_dir_ctx = None
        try:
            if not mars_file.exists():
                from openpyxl import Workbook

                tmp_dir_ctx = tempfile.TemporaryDirectory()
                mars_file = (
                    Path(tmp_dir_ctx.name) / "MarsLocalController_IO List_ModbusTCP_V7.0.xlsx"
                )
                wb = Workbook()
                ws0 = wb.active
                ws0.title = "LC Information"
                ws0.append(["Address", "Name", "Type"])
                ws0.append(["40001", "Voltage", "U16"])
                for sheet_name in (
                    "Rack and Cell Information",
                    "PCS Information",
                    "BMS Alarms",
                    "Thermal Control",
                    "System Status",
                ):
                    ws = wb.create_sheet(sheet_name)
                    ws.append(["Address", "Name", "Type"])
                wb.save(mars_file)

            mars_path = str(mars_file)
            sheets = gui_module._inspect_excel_sheets(mars_path)
            self.assertGreater(len(sheets), 5)
            self.assertIn("LC Information", sheets)

            self.app._apply_inferred_metadata(mars_path)
            self.assertEqual(self.app.entry_mfg.get(), "MarsRenewable")
            self.assertIn("MarsLocalController", self.app.entry_model.get())
            self.assertEqual(self.app.opt_protocol.get(), "modbusTCP")
            self.assertEqual(self.app.opt_category.get(), "Battery")

            if hasattr(self.app, "opt_sheet"):
                vals = (
                    self.app.opt_sheet.cget("values")
                    if gui_module.HAS_CUSTOMTKINTER
                    else self.app.opt_sheet["values"]
                )
                self.assertIn("📄 All Sheets (Merged)", vals)
                self.assertIn("📑 LC Information", vals)
                self.assertIn("📑 Rack and Cell Information", vals)
        finally:
            if tmp_dir_ctx is not None:
                tmp_dir_ctx.cleanup()

    def test_async_excel_sheet_inspection_and_stale_token_guard(self) -> None:
        """Verifies non-blocking worksheet inspection and stale-token drop protection."""
        with tempfile.TemporaryDirectory() as tmp_dir:
            xlsx_path = Path(tmp_dir) / "Huawei_SUN2000_Modbus.xlsx"
            xlsx_path.write_bytes(b"placeholder")

            with patch.object(
                gui_module,
                "_inspect_excel_sheets",
                return_value=["Holding Registers", "Alarm Definitions"],
            ):
                worker = self.app._apply_inferred_metadata(str(xlsx_path), async_sheets=True)
                self.assertIsNotNone(worker)
                assert worker is not None
                worker.join(timeout=5.0)
                self.assertFalse(worker.is_alive())
                self.assertGreaterEqual(self.app._drain_ui_queue(), 1)

            vals = (
                self.app.opt_sheet.cget("values")
                if gui_module.HAS_CUSTOMTKINTER
                else self.app.opt_sheet["values"]
            )
            self.assertIn("📄 All Sheets (Merged)", vals)
            self.assertIn("📑 Holding Registers", vals)
            self.assertIn("📑 Alarm Definitions", vals)
            self.assertEqual(self.app.excel_sheet_names, ["Holding Registers", "Alarm Definitions"])

            stale_token = self.app._sheet_inspect_token - 1
            self.app._apply_excel_sheet_options(stale_token, ["Stale Sheet"])
            self.assertEqual(self.app.excel_sheet_names, ["Holding Registers", "Alarm Definitions"])

    def test_async_validation_thread_and_stale_or_closing_guard(self) -> None:
        """Verifies validator runs off the UI thread and ignores stale/post-close callbacks."""
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".csv", delete=False, newline="", encoding="utf-8"
        ) as f:
            f.write("modbusRTU;Inverter;Huawei;SUN2000;;;;;;;\r\n")
            f.write("1;3;40001;U16;;Active Power;active_power;1.000000;0.000000;W;4\r\n")
            filepath = f.name

        try:
            self.app.entry_val_file.delete(0, "end")
            self.app.entry_val_file.insert(0, filepath)
            self.app.last_validation_report = None

            worker = self.app._start_validation_thread()
            self.assertIsNotNone(worker)
            assert worker is not None
            worker.join(timeout=5.0)
            self.assertFalse(worker.is_alive())
            self.assertGreaterEqual(self.app._drain_ui_queue(), 1)

            report = self.app.last_validation_report
            self.assertIsNotNone(report)
            assert report is not None
            self.assertTrue(report.is_valid)
            self.assertEqual(report.register_count, 1)
            self.assertFalse(self.app._is_validating)

            stale_report = ValidationReport(
                is_valid=False, register_count=99, issues=[], stats={"errors": 1, "warnings": 0}
            )
            self.app._on_validation_success(self.app._validation_token - 1, stale_report)
            self.assertEqual(self.app.last_validation_report.register_count, 1)

            self.app._closing = True
            try:
                self.app._on_validation_success(self.app._validation_token, stale_report)
                self.assertEqual(self.app.last_validation_report.register_count, 1)
            finally:
                self.app._closing = False
        finally:
            try:
                os.unlink(filepath)
            except OSError:
                pass


class TestMainCLIGUIDispatch(unittest.TestCase):
    @patch("DefFileGenerator.gui.main")
    def test_main_gui_subcommand(self, mock_gui_main: unittest.mock.MagicMock) -> None:
        """Tests that `deffilegen gui` invokes gui.main()."""
        import DefFileGenerator.main as cli_main

        with self.assertRaises(SystemExit) as cm:
            cli_main._run_cli(["gui"])
        self.assertEqual(cm.exception.code, 0)
        mock_gui_main.assert_called_once()

    @patch("DefFileGenerator.gui.main")
    def test_main_gui_flag(self, mock_gui_main: unittest.mock.MagicMock) -> None:
        """Tests that `deffilegen --gui` invokes gui.main()."""
        import DefFileGenerator.main as cli_main

        with self.assertRaises(SystemExit) as cm:
            cli_main._run_cli(["--gui"])
        self.assertEqual(cm.exception.code, 0)
        mock_gui_main.assert_called_once()


class TestDefFileGenAppFallbackTkinter(unittest.TestCase):
    """Verifies that DefFileGenApp works completely when customtkinter is not available."""

    root: gui_module.tk.Tk
    app: DefFileGenApp

    @classmethod
    def setUpClass(cls) -> None:
        try:
            with patch.object(gui_module, "HAS_CUSTOMTKINTER", False):
                cls.root = _create_hidden_root(use_ctk=False)
                cls.app = DefFileGenApp(cls.root)
        except Exception as e:
            raise unittest.SkipTest(f"Tkinter environment not available: {e}") from e

    @classmethod
    def tearDownClass(cls) -> None:
        try:
            cls.app._on_close()
        except Exception:
            try:
                cls.root.destroy()
            except Exception:
                pass

    def test_fallback_widgets_instantiation(self) -> None:
        """Verifies that all widgets, entries, compiler controls, catalog, and action buttons exist in fallback mode."""
        self.assertIsNotNone(self.app.entry_input_file)
        self.assertIsNotNone(self.app.entry_mfg)
        self.assertIsNotNone(self.app.entry_model)
        self.assertIsNotNone(self.app.opt_protocol)
        self.assertIsNotNone(self.app.opt_category)
        self.assertIsNotNone(self.app.entry_offset)
        self.assertIsNotNone(self.app.entry_output_file)
        self.assertIsNotNone(self.app.opt_addr_convention)
        self.assertIsNotNone(self.app.opt_byte_order)
        self.assertIsNotNone(self.app.opt_dedup_policy)
        self.assertIsNotNone(self.app.progress_bar)
        self.assertIsNotNone(self.app.lbl_results_badge)
        self.assertIsNotNone(self.app.btn_open_file)
        self.assertIsNotNone(self.app.btn_open_folder)
        self.assertIsNotNone(self.app.btn_copy_csv)
        self.assertIsNotNone(self.app.btn_wiring_preview)
        self.assertIsNotNone(self.app.tree_preview)
        self.assertIsNotNone(self.app.tree_catalog)
        self.assertFalse(self.app._use_ctk)
        self.assertIsInstance(self.app.btn_open_file, gui_module.ttk.Button)
        self.assertIsInstance(self.app.opt_protocol, gui_module.ttk.Combobox)
        self.assertIsInstance(self.app.opt_addr_convention, gui_module.ttk.Combobox)
        self.assertIsInstance(self.app.lbl_val_status, gui_module.ttk.Label)
        self.assertIsInstance(self.app.txt_logs, gui_module.tk.Text)

    def test_fallback_on_conversion_success(self) -> None:
        """Verifies preview treeview population, scorecard, and action buttons in fallback mode."""
        mock_rows = [
            {
                "RegisterType": "Holding",
                "Address": "40001",
                "Type": "U16",
                "Name": "Solar Voltage",
                "Tag": "solar_volt",
                "Factor": "0.1",
                "Offset": "0",
                "Unit": "V",
                "Action": "4",
            }
        ]
        mock_report = ValidationReport(
            is_valid=True,
            register_count=1,
            issues=[],
            stats={"errors": 0, "warnings": 0, "types": {"3": 1}, "registers": 1},
        )
        with (
            patch.object(gui_module.messagebox, "showinfo"),
            patch.object(gui_module.messagebox, "showerror"),
        ):
            self.app._on_conversion_success("test_out_fallback.csv", mock_rows, mock_report)

        self.assertEqual(self.app.last_generated_file, "test_out_fallback.csv")
        self.assertEqual(len(self.app.tree_preview.get_children()), 1)
        self.assertEqual(str(self.app.btn_open_file["state"]), "normal")
        self.assertEqual(str(self.app.btn_open_folder["state"]), "normal")
        self.assertEqual(str(self.app.btn_copy_csv["state"]), "normal")

        self.app._apply_validation_report(mock_report)
        self.assertIn("100% COMPLIANT", str(self.app.lbl_val_status.cget("text")))
        self.app._set_sheet_options(["All Sheets", "Sheet1"])
        self.assertEqual(tuple(self.app.opt_sheet["values"]), ("All Sheets", "Sheet1"))
        self.app._append_log_message("INFO", "fallback log ok")

    def test_templates_use_canonical_tags_and_validation_guard_prevents_reentry(self) -> None:
        """Templates expose canonical SunPM tags and _start_validation_thread prevents concurrent re-entry."""
        from DefFileGenerator.knowledge_miner import is_canonical_sunpm_tag

        for category, tmpl in gui_module.EQUIPMENT_TEMPLATES.items():
            for row in tmpl["registers"]:
                tag = row[6]
                if tag:
                    self.assertTrue(
                        is_canonical_sunpm_tag(tag),
                        f"Template {category} emitted non-canonical tag {tag!r}",
                    )

        self.app._is_validating = True
        self.assertIsNone(self.app._start_validation_thread())
        self.app._is_validating = False


class TestGuiCliAndLogging(unittest.TestCase):
    def test_gui_helpers_without_display(self) -> None:
        """Test GUI helper functions and queue logging."""
        from DefFileGenerator.gui import main as gui_main

        q: queue.Queue[tuple[str, str]] = queue.Queue()
        handler = QueueLogHandler(q)
        record = logging.LogRecord(
            name="test",
            level=logging.INFO,
            pathname="test.py",
            lineno=1,
            msg="test message",
            args=(),
            exc_info=None,
        )
        handler.emit(record)
        self.assertFalse(q.empty())
        level, msg = q.get()
        self.assertEqual(level, "INFO")
        self.assertIn("test message", msg)

        with patch.object(os, "_exit"):
            with patch("sys.argv", ["deffilegen-gui", "--version"]):
                gui_main()
            with patch("sys.argv", ["deffilegen-gui", "--help"]):
                gui_main()

    def test_gui_main_cli_flags(self) -> None:
        """Verify gui.main handles --help, -h, and --version CLI flags cleanly in headless environment."""
        import io

        from DefFileGenerator.gui import main as gui_main

        with patch.object(sys, "argv", ["deffilegen-gui", "--help"]):
            with patch("sys.stdout", new_callable=io.StringIO) as mock_stdout:
                gui_main()
                output = mock_stdout.getvalue()
                self.assertIn("WebdynSunPM Definition Generator", output)
                self.assertIn("--help", output)

        with patch.object(sys, "argv", ["deffilegen-gui", "-h"]):
            with patch("sys.stdout", new_callable=io.StringIO) as mock_stdout:
                gui_main()
                output = mock_stdout.getvalue()
                self.assertIn("Usage: deffilegen-gui", output)

        with patch.object(sys, "argv", ["deffilegen-gui", "--version"]):
            with patch("sys.stdout", new_callable=io.StringIO) as mock_stdout:
                gui_main()
                output = mock_stdout.getvalue()
                self.assertIn("deffilegen-gui", output)


if __name__ == "__main__":
    unittest.main()
