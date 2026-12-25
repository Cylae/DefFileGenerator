"""
Unit and integration tests for Windows 11 Desktop Application (DefFileGenerator.gui).
"""

import logging
import os
import queue
import tempfile
import unittest
from pathlib import Path
from unittest.mock import patch

import DefFileGenerator.gui as gui_module
from DefFileGenerator.def_gen import ValidationIssue, ValidationReport
from DefFileGenerator.gui import (
    EQUIPMENT_TEMPLATES,
    DefFileGenApp,
    QueueLogHandler,
)
from DefFileGenerator.project_layout import PROJECT_LAYOUT


class TestGUIComponents(unittest.TestCase):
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
                # Each register tuple must have 11 fields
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
        # Create a hidden Tk instance for testing UI controllers without popping windows
        try:
            if gui_module.HAS_CUSTOMTKINTER:
                cls.root = gui_module.ctk.CTk()
            else:
                cls.root = gui_module.tk.Tk()
            cls.root.withdraw()
            cls.app = DefFileGenApp(cls.root)
        except Exception as e:
            raise unittest.SkipTest(f"GUI environment not available: {e}") from e

    @classmethod
    def tearDownClass(cls) -> None:
        try:
            cls.root.destroy()
        except Exception:
            pass

    def test_app_initialization(self) -> None:
        """Checks app state and UI controls are properly instantiated."""
        self.assertIsNotNone(self.app.entry_input_file)
        self.assertIsNotNone(self.app.entry_mfg)
        self.assertIsNotNone(self.app.entry_model)
        self.assertIsNotNone(self.app.tree_preview)
        self.assertIsNotNone(self.app.tree_issues)
        self.assertFalse(self.app.is_processing)

    def test_on_conversion_success_callback(self) -> None:
        """Tests UI update on conversion completion."""
        mock_rows = [
            {
                "RegisterType": "Holding",
                "Address": "40001",
                "Type": "U16",
                "Name": "Active Power",
                "Tag": "active_power",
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
        with patch.object(gui_module.messagebox, "showinfo") as mock_box:
            self.app._on_conversion_success("test_out.csv", mock_rows, mock_report)
            mock_box.assert_called_once()
            self.assertEqual(self.app.last_generated_file, "test_out.csv")
            self.assertEqual(len(self.app.tree_preview.get_children()), 1)

    def test_on_conversion_error_callback(self) -> None:
        """Tests UI update on conversion error."""
        with patch.object(gui_module.messagebox, "showerror") as mock_box:
            self.app._on_conversion_error("Extraction failed badly")
            mock_box.assert_called_once()
            self.assertFalse(self.app.is_processing)

    def test_run_validation_valid_file(self) -> None:
        """Tests validator tab execution on a valid file."""
        with tempfile.NamedTemporaryFile(
            mode="w", suffix=".csv", delete=False, newline="", encoding="utf-8"
        ) as f:
            f.write("modbusRTU;Inverter;Huawei;SUN2000;;;;;;;\n")
            f.write("1;3;40001;U16;;Active Power;active_power;1.0;0.0;W;4\n")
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
        finally:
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

        # 1. Filter by "grid" -> 2 registers
        self.app.entry_search.delete(0, "end")
        self.app.entry_search.insert(0, "grid")
        self.app._on_search_filter_changed()
        self.assertEqual(len(self.app.tree_preview.get_children()), 2)
        self.assertIn("2 / 4 matching", self.app.lbl_filter_count.cget("text"))

        # 2. Multi-token filter: "grid freq" -> 1 register
        self.app.entry_search.delete(0, "end")
        self.app.entry_search.insert(0, "grid freq")
        self.app._on_search_filter_changed()
        self.assertEqual(len(self.app.tree_preview.get_children()), 1)

        # 3. Filter by address: "40003" -> 1 register
        self.app.entry_search.delete(0, "end")
        self.app.entry_search.insert(0, "40003")
        self.app._on_search_filter_changed()
        self.assertEqual(len(self.app.tree_preview.get_children()), 1)

        # 4. Clear filter -> all 4 restored
        self.app._clear_search_filter()
        self.assertEqual(len(self.app.tree_preview.get_children()), 4)
        self.assertIn("4 registers displayed", self.app.lbl_filter_count.cget("text"))

    def test_reset_form(self) -> None:
        """Verifies 1-click Reset restores default parameters and clears preview."""
        self.app.entry_mfg.delete(0, "end")
        self.app.entry_mfg.insert(0, "CustomManufacturer")
        self.app.entry_model.delete(0, "end")
        self.app.entry_model.insert(0, "CustomModel")
        self.app.entry_input_file.delete(0, "end")
        self.app.entry_input_file.insert(0, "C:/dummy/input.xlsx")

        self.app._reset_form()
        self.assertEqual(self.app.entry_mfg.get(), "Huawei")
        self.assertEqual(self.app.entry_model.get(), "SUN2000")
        self.assertEqual(self.app.entry_input_file.get(), "")
        self.assertEqual(len(self.app.tree_preview.get_children()), 0)
        self.assertEqual(self.app.last_generated_file, None)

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
            title, content = mock_box.call_args[0]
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

            # Stale token callback must NOT overwrite current options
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

            # Stale validation callback must NOT replace last_validation_report
            stale_report = ValidationReport(
                is_valid=False, register_count=99, issues=[], stats={"errors": 1, "warnings": 0}
            )
            self.app._on_validation_success(self.app._validation_token - 1, stale_report)
            self.assertEqual(self.app.last_validation_report.register_count, 1)

            # Closing state must drop callbacks without touching widgets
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
                cls.root = gui_module.tk.Tk()
                cls.root.withdraw()
                cls.app = DefFileGenApp(cls.root)
        except Exception as e:
            raise unittest.SkipTest(f"Tkinter environment not available: {e}") from e

    @classmethod
    def tearDownClass(cls) -> None:
        try:
            cls.root.destroy()
        except Exception:
            pass

    def test_fallback_widgets_instantiation(self) -> None:
        """Verifies that all widgets, entries, and action buttons exist in fallback mode."""
        self.assertIsNotNone(self.app.entry_input_file)
        self.assertIsNotNone(self.app.entry_mfg)
        self.assertIsNotNone(self.app.entry_model)
        self.assertIsNotNone(self.app.opt_protocol)
        self.assertIsNotNone(self.app.opt_category)
        self.assertIsNotNone(self.app.entry_offset)
        self.assertIsNotNone(self.app.entry_output_file)
        self.assertIsNotNone(self.app.progress_bar)
        self.assertIsNotNone(self.app.lbl_results_badge)
        self.assertIsNotNone(self.app.btn_open_file)
        self.assertIsNotNone(self.app.btn_open_folder)
        self.assertIsNotNone(self.app.btn_copy_csv)
        self.assertIsNotNone(self.app.tree_preview)
        self.assertFalse(self.app._use_ctk)
        self.assertIsInstance(self.app.btn_open_file, gui_module.ttk.Button)
        self.assertIsInstance(self.app.opt_protocol, gui_module.ttk.Combobox)
        self.assertIsInstance(self.app.lbl_val_status, gui_module.ttk.Label)
        self.assertIsInstance(self.app.txt_logs, gui_module.tk.Text)

    def test_fallback_on_conversion_success(self) -> None:
        """Verifies preview treeview population and action button activation in fallback mode."""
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

        # Subsequent UI updates on the fallback instance must not pass CTk-only options (e.g. text_color)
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


if __name__ == "__main__":
    unittest.main()
