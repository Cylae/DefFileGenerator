"""
Unit and integration tests for the Webdyn SunPM tag knowledge engine.
Validates tag inference, legacy normalization, and CSV enrichment according to
canonical Webdyn SunPM tag rules (DefFileGenerator.semantics.tags).
"""

from __future__ import annotations

import csv
import tempfile
import unittest
from pathlib import Path

from DefFileGenerator.knowledge_miner import (
    enrich_definition_file,
    enrich_definition_rows,
    infer_sunpm_tag,
    infer_webdyn_tag,
    is_canonical_sunpm_tag,
    normalize_tag_to_sunpm,
)
from DefFileGenerator.main import _run_cli


class TestSunPMTags(unittest.TestCase):
    """Test suite for SunPM tag knowledge mining and enrichment."""

    def test_legacy_tag_normalization(self) -> None:
        """Verify legacy camelCase tags normalize to official SunPM standard."""
        test_cases = [
            ("RealPower", "P_AC"),
            ("ActivePowSumkW", "P_AC"),
            ("ActivePow1kW", "P_AC_1"),
            ("ActivePow2kW", "P_AC_2"),
            ("ActivePow3kW", "P_AC_3"),
            ("Pac-Tag", "P_AC"),
            ("EnergyTotal", "E_TOT"),
            ("TotalEnergy", "E_TOT"),
            ("Eac-Tag", "E_TOT"),
            ("EnergyDay", "E_DAY"),
            ("DailyEnergy", "E_DAY"),
            ("EacDay-Tag", "E_DAY"),
            ("ReactivePower", "Q_AC"),
            ("ReactivePowSumkW", "Q_AC"),
            ("ReactivePow1kW", "Q_AC_1"),
            ("GridFrequency", "FREQ"),
            ("GridFrequency1", "FREQ_1"),
            ("CosPhi", "PF"),
            ("cosPHI", "PF"),
            ("NominalPower", "P_RATED"),
            ("DisplayModel", "MODEL"),
            ("DisplaySerialNumber", "SERIAL"),
            ("DisplaySerial", "SERIAL"),
            ("ManufacturerStr", "MANUFACTURER"),
            ("SlaveAddress", "UNIT_ID"),
            ("DeviceAddr", "UNIT_ID"),
            ("cmdOn", "CMD_ON"),
            ("cmdOff", "CMD_OFF"),
            ("cmdPwrPercent", "CMD_P_AC_SET_PERCENT"),
            ("cmdPwr", "CMD_P_AC_SET_ABS"),
            ("WMaxLim_Ena", "CMD_P_ENA"),
            ("WMaxLimPct_RmpTms", "CMD_RAMP_TIME_S"),
            ("WMaxLimPct_RvrtTms", "CMD_REVERT_TIME_S"),
            ("cmdPF", "CMD_PF"),
            ("OutPFSet", "CMD_PF"),
            ("Commit", "CMD_COMMIT"),
            ("Carb-Tag", "AVOIDED_CO2"),
            ("AutoConso-Tag", "SELF_CONSUMPTION_RATIO"),
            ("Conso-Tag", "LOAD_P_AC"),
            ("charge.state", "SOC"),
            ("charge.health", "SOH"),
            ("temperature.battery", "TEMP"),
            ("voltage.battery", "U_DC"),
            ("irradiance", "POA"),
            ("irradiance.horizontal", "GHI"),
            ("PAC", "P_AC"),
            ("serialNumber", "SERIAL"),
            ("WattHours", "E_TOT"),
            ("P_PV", "P_DC"),
            ("P_BAT", "P_DC"),
            ("V_BAT", "U_DC"),
            ("I_BAT", "I_DC"),
            ("V_CELL_MAX", "U_CELL_MAX"),
            ("V_CELL_MIN", "U_CELL_MIN"),
            ("VArPct_RmpTms", "CMD_Q_RAMP_TIME_S"),
            ("VArPct_RvrtTms", "CMD_Q_REVERT_TIME_S"),
            ("OutPFSet_RmpTms", "CMD_PF_RAMP_TIME_S"),
            ("OutPFSet_RvrtTms", "CMD_PF_REVERT_TIME_S"),
        ]
        for legacy, canonical in test_cases:
            self.assertEqual(
                normalize_tag_to_sunpm(legacy),
                canonical,
                f"Expected {legacy} -> {canonical}",
            )
            # Case insensitive check
            self.assertEqual(
                normalize_tag_to_sunpm(legacy.lower()),
                canonical,
                f"Expected {legacy.lower()} -> {canonical}",
            )

    def test_canonical_sunpm_tags_extended(self) -> None:
        """Verify extended canonical tags including ramp/revert commands, battery and alarms."""
        canonical_tags = [
            "CMD_Q_RAMP_TIME_S",
            "CMD_Q_REVERT_TIME_S",
            "CMD_PF_RAMP_TIME_S",
            "CMD_PF_REVERT_TIME_S",
            "CMD_BATTERY",
            "U_CELL_MAX",
            "U_CELL_MIN",
            "TEMP_MAX",
            "TEMP_MIN",
            "ALARM_1",
            "ALARM_16",
        ]
        for tag in canonical_tags:
            self.assertTrue(is_canonical_sunpm_tag(tag), f"Expected {tag} to be canonical")

        non_canonical = ["NOT_A_TAG", "RO", "RW", "1", "10", "4", "0.1"]
        for tag in non_canonical:
            self.assertFalse(is_canonical_sunpm_tag(tag), f"Expected {tag} to NOT be canonical")

    def test_legacy_infer_webdyn_tag_backward_compatibility(self) -> None:
        """Verify legacy infer_webdyn_tag retains exact backward-compatible behavior."""
        self.assertEqual(infer_webdyn_tag("Total Active Power"), "RealPower")
        self.assertEqual(infer_webdyn_tag("Total Forward Active Energy"), "EnergyTotal")
        self.assertEqual(infer_webdyn_tag("Daily Energy Yield"), "EnergyDay")
        self.assertEqual(infer_webdyn_tag("Grid Frequency"), "GridFrequency")
        self.assertEqual(infer_webdyn_tag("Power Factor"), "CosPhi")
        self.assertEqual(infer_webdyn_tag("Phase A Voltage"), "")

    def test_infer_sunpm_ac_voltages(self) -> None:
        """Verify inference of phase-to-phase and phase-to-neutral voltages."""
        # Phase-to-phase
        self.assertEqual(infer_sunpm_tag("Grid AC voltage phase A to phase B"), "U_AC_L1L2")
        self.assertEqual(infer_sunpm_tag("Voltage L1-L2"), "U_AC_L1L2")
        self.assertEqual(infer_sunpm_tag("Tension composee L2-L3"), "U_AC_L2L3")
        self.assertEqual(infer_sunpm_tag("Phase C to Phase A Voltage"), "U_AC_L3L1")

        # Phase-to-neutral
        self.assertEqual(infer_sunpm_tag("Phase A Voltage"), "U_AC_1")
        self.assertEqual(infer_sunpm_tag("Voltage L1-N"), "U_AC_1")
        self.assertEqual(infer_sunpm_tag("Phase B Voltage"), "U_AC_2")
        self.assertEqual(infer_sunpm_tag("Phase C Voltage"), "U_AC_3")

    def test_infer_sunpm_ac_currents_and_powers(self) -> None:
        """Verify inference of per-phase and total AC currents, active, reactive, apparent powers."""
        # Currents
        self.assertEqual(infer_sunpm_tag("Phase A Current"), "I_AC_1")
        self.assertEqual(infer_sunpm_tag("Line 2 Current"), "I_AC_2")
        self.assertEqual(infer_sunpm_tag("Phase C Current"), "I_AC_3")
        self.assertEqual(infer_sunpm_tag("Total AC Current"), "I_AC")

        # Active Power
        self.assertEqual(infer_sunpm_tag("Phase 1 Active Power"), "P_AC_1")
        self.assertEqual(infer_sunpm_tag("Active Power L2"), "P_AC_2")
        self.assertEqual(infer_sunpm_tag("Puissance active L3"), "P_AC_3")
        self.assertEqual(infer_sunpm_tag("Total Active Power"), "P_AC")

        # Reactive & Apparent Power
        self.assertEqual(infer_sunpm_tag("Phase 1 Reactive Power"), "Q_AC_1")
        self.assertEqual(infer_sunpm_tag("Total Reactive Power"), "Q_AC")
        self.assertEqual(infer_sunpm_tag("Phase 2 Apparent Power"), "S_AC_2")
        self.assertEqual(infer_sunpm_tag("Total Apparent Power"), "S_AC")

        # Frequency & Power Factor
        self.assertEqual(infer_sunpm_tag("Grid Frequency"), "FREQ")
        self.assertEqual(infer_sunpm_tag("Total Power Factor"), "PF")

    def test_infer_sunpm_energies_and_dc(self) -> None:
        """Verify inference of daily, total, export, import energies and DC parameters."""
        self.assertEqual(infer_sunpm_tag("Daily Energy Yield"), "E_DAY")
        self.assertEqual(infer_sunpm_tag("Cumulative Total Energy"), "E_TOT")
        self.assertEqual(infer_sunpm_tag("Active Export Energy"), "E_EXP")
        self.assertEqual(infer_sunpm_tag("Active Import Energy"), "E_IMP")

        # DC Bus
        self.assertEqual(infer_sunpm_tag("DC Bus Voltage"), "U_DC")
        self.assertEqual(infer_sunpm_tag("DC Bus Current"), "I_DC")
        self.assertEqual(infer_sunpm_tag("Total DC Power"), "P_DC")

        # MPPT and Strings
        self.assertEqual(infer_sunpm_tag("MPPT 1 Current"), "I_DC_MPPT_1")
        self.assertEqual(infer_sunpm_tag("MPPT 2 Voltage"), "U_DC_MPPT_2")
        self.assertEqual(infer_sunpm_tag("MPPT 3 Power"), "P_DC_MPPT_3")
        self.assertEqual(infer_sunpm_tag("PV 1 Current"), "I_DC_STRING_1")
        self.assertEqual(infer_sunpm_tag("PV String 2 Voltage"), "U_DC_STRING_2")

    def test_infer_sunpm_commands_and_controls(self) -> None:
        """Verify inference of remote inverter control and setting commands."""
        self.assertEqual(infer_sunpm_tag("Start Inverter"), "CMD_ON")
        self.assertEqual(infer_sunpm_tag("Stop Inverter"), "CMD_OFF")
        self.assertEqual(infer_sunpm_tag("Active Power Limitation (%)"), "CMD_P_AC_SET_PERCENT")
        self.assertEqual(infer_sunpm_tag("Active Power Setpoint kW"), "CMD_P_AC_SET_ABS")
        self.assertEqual(infer_sunpm_tag("Power Limitation Enable"), "CMD_P_ENA")
        self.assertEqual(infer_sunpm_tag("Power Ramp Time"), "CMD_RAMP_TIME_S")
        self.assertEqual(infer_sunpm_tag("Power Revert Time"), "CMD_REVERT_TIME_S")
        self.assertEqual(infer_sunpm_tag("Reactive Power Setpoint (%)"), "CMD_Q_AC_SET_PERCENT")
        self.assertEqual(infer_sunpm_tag("Power Factor Setpoint"), "CMD_PF")

    def test_infer_sunpm_sensors_and_batteries(self) -> None:
        """Verify inference of weather sensor and BESS storage tags."""
        # Sensors
        self.assertEqual(infer_sunpm_tag("Plane of Array Irradiance"), "POA")
        self.assertEqual(infer_sunpm_tag("Global Horizontal Irradiance"), "GHI")
        self.assertEqual(infer_sunpm_tag("Ambient Temperature"), "TEMP_AMB")
        self.assertEqual(infer_sunpm_tag("PV Cell Module Temperature"), "TEMP_CELL")
        self.assertEqual(infer_sunpm_tag("Internal Inverter Temperature"), "TEMP_INT")
        self.assertEqual(infer_sunpm_tag("Anemometer Wind Speed"), "WIND_SPEED")

        # Battery
        self.assertEqual(
            infer_sunpm_tag("Battery State of Charge", equipment_type="Battery"), "SOC"
        )
        self.assertEqual(
            infer_sunpm_tag("Battery State of Health", equipment_type="Battery"), "SOH"
        )

    def test_enrich_definition_rows(self) -> None:
        """Verify enriching row dictionaries adds tags and normalizes legacy tags."""
        rows = [
            {"Name": "Total Active Power", "Tag": "RealPower"},
            {"Name": "Phase A Voltage", "Tag": ""},
            {"Name": "Daily Energy", "Tag": "EnergyDay"},
            {"Name": "Custom Unrecognized Value", "Tag": ""},
        ]
        modified = enrich_definition_rows(rows, equipment_type="Inverter")
        self.assertEqual(modified, 3)
        self.assertEqual(rows[0]["Tag"], "P_AC")  # normalized
        self.assertEqual(rows[1]["Tag"], "U_AC_1")  # inferred
        self.assertEqual(rows[2]["Tag"], "E_DAY")  # normalized
        self.assertEqual(rows[3]["Tag"], "")  # unchanged

    def test_enrich_definition_file_roundtrip(self) -> None:
        """Verify reading a definition CSV, enriching tags, and writing atomically."""
        with tempfile.TemporaryDirectory() as tmpdir:
            csv_in = Path(tmpdir) / "test_def.csv"
            csv_out = Path(tmpdir) / "enriched_def.csv"

            content = [
                ["Modbus", "Inverter", "TestVendor", "TestModel"],
                [
                    "1",
                    "3",
                    "100",
                    "U16",
                    "",
                    "Total Active Power",
                    "RealPower",
                    "1.0",
                    "0.0",
                    "W",
                    "4",
                ],
                ["2", "3", "101", "U16", "", "Phase A Voltage", "", "0.1", "0.0", "V", "4"],
                ["3", "3", "102", "U16", "", "Daily Energy Yield", "", "1.0", "0.0", "kWh", "4"],
            ]
            with open(csv_in, "w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerows(content)

            count = enrich_definition_file(str(csv_in), str(csv_out))
            self.assertEqual(count, 3)

            with open(csv_out, encoding="utf-8") as f:
                reader = list(csv.reader(f, delimiter=";"))

            self.assertEqual(reader[1][6], "P_AC")
            self.assertEqual(reader[2][6], "U_AC_1")
            self.assertEqual(reader[3][6], "E_DAY")

    def test_cli_tag_command(self) -> None:
        """Verify running `deffilegen tag` via CLI."""
        with tempfile.TemporaryDirectory() as tmpdir:
            csv_in = Path(tmpdir) / "cli_test.csv"
            csv_out = Path(tmpdir) / "cli_out.csv"

            content = [
                ["Modbus", "Inverter", "CLI", "Test"],
                [
                    "1",
                    "3",
                    "500",
                    "U16",
                    "",
                    "Grid Frequency",
                    "GridFrequency",
                    "1.0",
                    "0.0",
                    "Hz",
                    "4",
                ],
                ["2", "3", "501", "U16", "", "Start Inverter", "", "1.0", "0.0", "", "1"],
            ]
            with open(csv_in, "w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerows(content)

            _run_cli(["tag", str(csv_in), "-o", str(csv_out)])

            with open(csv_out, encoding="utf-8") as f:
                rows = list(csv.reader(f, delimiter=";"))

            self.assertEqual(rows[1][6], "FREQ")
            self.assertEqual(rows[2][6], "CMD_ON")

    def test_false_positive_tag_guards(self) -> None:
        """Verify scale factors, temporal current, percent controls, harmonics, and freq flags are rejected."""
        negative_cases = [
            "W_SF",
            "SF_V",
            "Active Power Scale Factor",
            "WMaxLimPct_WinTms",
            "Energy fed in on the current day on all line conductors 1",
            "Current Total Active Power Demand",
            "Phase 1 volt amps",
            "Current phase 1 - 25th harmonic (percentage)",
            "THD tension Phase L1",
            "Grid Voltage-Unbalance setting",
            "Active power (%)",
            "Active power regulation for external controller",
            "Reactive power reference",
            "Frequency Control Running Flag",
            "Frequency adjustment value for VSG synchronous control",
            "Positive Three-phase Active Energy",
        ]
        for label in negative_cases:
            self.assertEqual(
                infer_sunpm_tag(label, equipment_type="Inverter"),
                "",
                f"Expected empty tag for false-positive candidate {label!r}",
            )
            self.assertEqual(
                infer_sunpm_tag(label, equipment_type="Inverter", use_learned_dataset=False),
                "",
                f"Expected empty heuristic tag for false-positive candidate {label!r}",
            )

        self.assertEqual(
            infer_sunpm_tag("Current total active energy", equipment_type="Meter"), "E_TOT"
        )
        self.assertEqual(
            infer_sunpm_tag(
                "Current total active energy", equipment_type="Meter", use_learned_dataset=False
            ),
            "E_TOT",
        )
        self.assertNotIn(
            infer_sunpm_tag("INV_Module_Temp_W", equipment_type="Inverter"),
            ("P_AC", "P_DC", "Q_AC", "S_AC"),
        )
        self.assertEqual(infer_sunpm_tag("WMaxLim_Ena", equipment_type="Inverter"), "CMD_P_ENA")
        self.assertEqual(
            infer_sunpm_tag("WMaxLimPct", equipment_type="Inverter"), "CMD_P_AC_SET_PERCENT"
        )
        self.assertEqual(
            infer_sunpm_tag("Import active energy tariff T1", equipment_type="Meter"), "E_IMP"
        )

    def test_horizontal_and_commit_false_positive_tightening(self) -> None:
        self.assertEqual(
            infer_sunpm_tag("Global Horizontal Irradiance", use_learned_dataset=False), "GHI"
        )
        self.assertEqual(
            infer_sunpm_tag("Horizontal Pyranometer", use_learned_dataset=False), "GHI"
        )
        self.assertNotEqual(
            infer_sunpm_tag("Tracker Horizontal Angle", use_learned_dataset=False), "GHI"
        )

        self.assertEqual(
            infer_sunpm_tag("Commit Parameters Command", use_learned_dataset=False), "CMD_COMMIT"
        )
        for non_cmd in ("Git Commit Hash", "Firmware Commit SHA256", "Commit Timestamp"):
            self.assertNotEqual(infer_sunpm_tag(non_cmd, use_learned_dataset=False), "CMD_COMMIT")

    def test_dataset_knowledge_modal_voting_preserves_schema(self) -> None:
        from DefFileGenerator.knowledge_miner import DatasetKnowledge

        kb = DatasetKnowledge()
        kb.learn_entry("Grid Power", "P_AC")
        kb.learn_entry("Grid Power", "P_AC")
        kb.learn_entry("Grid Power", "Q_AC")
        assert kb.get_learned_tag("Grid Power") == "P_AC"
        data = kb.to_dict()
        assert data["name_to_tag"] == {"grid power": "P_AC"}

    def test_enrich_and_autofix_cmd_gating_2pass_and_cp1252(self) -> None:
        from DefFileGenerator.knowledge_miner import auto_fix_definition_file

        with tempfile.TemporaryDirectory() as tmpdir:
            # 1. CMD_* gating on FC in {1, 3} and Action in {0, 1}
            csv_gate = Path(tmpdir) / "gate.csv"
            rows = [
                ["Modbus", "Inverter", "V", "M", "", "", "", "", "", "", ""],
                ["1", "4", "100", "U16", "", "Start Inverter", "", "1", "0", "", "4"],
                ["2", "3", "101", "U16", "", "Stop Inverter", "", "1", "0", "", "4"],
                ["3", "3", "102", "U16", "", "Commit Parameters Command", "", "1", "0", "", "1"],
            ]
            with open(csv_gate, "w", encoding="utf-8", newline="") as f:
                csv.writer(f, delimiter=";").writerows(rows)

            out_enrich = Path(tmpdir) / "gate_enriched.csv"
            enrich_definition_file(str(csv_gate), str(out_enrich))
            with open(out_enrich, encoding="utf-8") as f:
                enriched = list(csv.reader(f, delimiter=";"))
            assert enriched[1][6] == ""
            assert enriched[2][6] == ""
            assert enriched[3][6] == "CMD_COMMIT"

            out_fix = Path(tmpdir) / "gate_fixed.csv"
            auto_fix_definition_file(csv_gate, out_fix)
            with open(out_fix, encoding="utf-8") as f:
                fixed = list(csv.reader(f, delimiter=";"))
            assert fixed[1][6] == ""
            assert fixed[2][6] == ""
            assert fixed[3][6] == "CMD_COMMIT"

            # 2. 2-pass explicit-tag preservation + windows-1252 decoding without dropping accents
            csv_cp = Path(tmpdir) / "cp1252.csv"
            cp_text = (
                "Modbus;Inverter;V;M;;;;;;;\r\n"
                "1;3;100;U16;;Température interne;;1;0;°C;4\r\n"
                "2;3;101;U16;;Active Power;;1;0;W;4\r\n"
                "3;3;102;U16;;Total Active Power;RealPower;1;0;W;4\r\n"
            )
            csv_cp.write_bytes(cp_text.encode("windows-1252"))
            out_cp = Path(tmpdir) / "cp1252_fixed.csv"
            auto_fix_definition_file(csv_cp, out_cp)
            with open(out_cp, encoding="utf-8") as f:
                cp_rows = list(csv.reader(f, delimiter=";"))
            assert cp_rows[1][5] == "Température interne"
            assert cp_rows[1][9] == "°C"
            # Explicit RealPower on row 3 normalized to P_AC must not be stolen by untagged row 2
            assert cp_rows[2][6] == ""
            assert cp_rows[3][6] == "P_AC"

            # 3. Legacy tag whose normalized canonical tag is already used must be cleared, not retained
            csv_leg = Path(tmpdir) / "legacy_collision.csv"
            csv_leg.write_text(
                "Modbus;Battery;Dyness;DH_Series;;;;;;;\r\n"
                "1;3;706;U16;;MPPT Output Bus Voltage Limit;U_DC;0.1;0;V;1\r\n"
                "2;4;750;U16;;Total Battery Pack Voltage;V_BAT;0.1;0;V;4\r\n",
                encoding="utf-8",
            )
            out_leg = Path(tmpdir) / "legacy_collision_fixed.csv"
            stats = auto_fix_definition_file(
                csv_leg, out_leg, auto_tag=False, normalize_legacy=True, deduplicate=False
            )
            assert stats["tags_normalized"] == 1
            with open(out_leg, encoding="utf-8") as f:
                leg_rows = list(csv.reader(f, delimiter=";"))
            assert leg_rows[1][6] == "U_DC"
            assert leg_rows[2][6] == ""

            out_leg_enr = Path(tmpdir) / "legacy_collision_enriched.csv"
            enrich_definition_file(
                str(csv_leg), str(out_leg_enr), overwrite_existing=False, normalize_legacy=True
            )
            with open(out_leg_enr, encoding="utf-8") as f:
                leg_enr_rows = list(csv.reader(f, delimiter=";"))
            assert leg_enr_rows[1][6] == "U_DC"
            assert leg_enr_rows[2][6] == ""

    def test_explainable_tag_attribution_and_seams(self) -> None:
        """Verify TagAttribution bounds, as_tuple, and rules/knowledge_miner seams."""
        import math

        import pytest

        from DefFileGenerator import knowledge_miner as km
        from DefFileGenerator.semantics import (
            TagAttribution,
            infer_sunpm_tag_explained,
        )
        from DefFileGenerator.semantics import rules as sem_rules

        attr = km.infer_sunpm_tag_explained("Total Active Power", equipment_type="Inverter")
        assert isinstance(attr, TagAttribution)
        assert attr.tag == "P_AC"
        assert math.isfinite(attr.confidence) and 0.0 < attr.confidence <= 1.0
        assert attr.evidence
        assert attr.source_rule.startswith("pack:") or attr.source_rule.startswith(
            "knowledge_base:"
        )
        assert attr.as_tuple() == (attr.tag, attr.confidence, attr.evidence)

        untagged = infer_sunpm_tag_explained("Totally Unknown Vendor Metric 999")
        assert untagged.tag == ""
        assert untagged.confidence == 0.0
        assert untagged.as_tuple()[0] == ""

        with pytest.raises(ValueError):
            TagAttribution(tag="P_AC", confidence=float("nan"), evidence="bad", source_rule="test")

        # Verify monkeypatch seam on get_active_knowledge_fn
        custom_kb = km.DatasetKnowledge()
        custom_kb.record_variable("Custom Seam Metric", "P_AC")
        seam_attr = sem_rules.infer_sunpm_tag_explained(
            "Custom Seam Metric",
            get_active_knowledge_fn=lambda: custom_kb,
        )
        assert seam_attr.tag == "P_AC"
        assert seam_attr.source_rule == "knowledge_base:dataset_knowledge"

    def test_metrology_physics_rejection_and_auditor(self) -> None:
        """Verify strict metrological physics gates reject unit/type/FC/action/PF mismatches."""
        from DefFileGenerator.knowledge_miner import (
            audit_definition_file,
            infer_sunpm_tag_explained,
            validate_tag_metrology,
        )

        # Energy vs instantaneous power & vice versa
        assert infer_sunpm_tag_explained("Total Energy", unit="kW").tag == ""
        assert infer_sunpm_tag_explained("Active Power", unit="kWh").tag == ""
        assert infer_sunpm_tag_explained("Reactive Power", unit="kWh").tag == ""
        assert infer_sunpm_tag_explained("Apparent Power", unit="MWh").tag == ""
        assert infer_sunpm_tag_explained("DC Power", unit="Wh").tag == ""

        # FREQ / U_AC / I_AC unit mismatches
        assert infer_sunpm_tag_explained("Grid Frequency", unit="V").tag == ""
        assert infer_sunpm_tag_explained("Grid Frequency", unit="W").tag == ""
        assert infer_sunpm_tag_explained("Phase A Voltage", unit="A").tag == ""
        assert infer_sunpm_tag_explained("Phase A Current", unit="V").tag == ""

        # CMD_* on read-only FCs or Action=4
        assert infer_sunpm_tag_explained("Start Inverter", fc="2").tag == ""
        assert infer_sunpm_tag_explained("Start Inverter", fc="4").tag == ""
        assert infer_sunpm_tag_explained("Start Inverter", fc="3", action="4").tag == ""
        assert infer_sunpm_tag_explained("Start Inverter", fc="3", action="1").tag == "CMD_ON"

        # PF on excitation/mode enum or dimensional unit
        assert infer_sunpm_tag_explained("CosPhi Excitation Type").tag == ""
        assert infer_sunpm_tag_explained("Power Factor", unit="V").tag == ""
        assert infer_sunpm_tag_explained("Power Factor", unit="enum").tag == ""

        # Scalar physical tags on non-numeric types
        for non_num in ("STRING", "STR16", "RAW", "IP", "MAC"):
            assert infer_sunpm_tag_explained("Total Active Power", dtype=non_num).tag == ""
            assert infer_sunpm_tag_explained("Grid Frequency", dtype=non_num).tag == ""
        # Text identity tags ARE valid on STRING / STR16
        assert infer_sunpm_tag_explained("Serial Number", dtype="STRING").tag == "SERIAL"
        assert infer_sunpm_tag_explained("Device Model", dtype="STR16").tag == "MODEL"

        # Direct metrology validation check
        assert validate_tag_metrology("E_TOT", unit="W", dtype="U32").code == "INCOHERENT_UNIT"
        assert validate_tag_metrology("P_AC", dtype="RAW").code == "INCOHERENT_TYPE"
        assert validate_tag_metrology("CMD_OFF", fc="4", action="1").code == "INCOHERENT_ACTION"

        # Auditor flags non-numeric physical tag & FC=4 command
        with tempfile.TemporaryDirectory() as tmpdir:
            csv_path = Path(tmpdir) / "INV_Test_Metrology.csv"
            rows = [
                ["Modbus", "Inverter", "Test", "Metrology", "", "", "", "", "", "", ""],
                ["1", "4", "100", "STRING", "", "Device Power", "P_AC", "1", "0", "W", "4"],
                ["2", "4", "110", "U16", "", "Remote Start", "CMD_ON", "1", "0", "", "1"],
            ]
            with open(csv_path, "w", newline="", encoding="utf-8") as f:
                csv.writer(f, delimiter=";").writerows(rows)
            rep = audit_definition_file(csv_path, strict_actions=True)
            codes = [i.code for i in rep.issues]
            assert "INCOHERENT_TYPE" in codes
            assert "INCOHERENT_ACTION" in codes
            assert not rep.is_valid

    def test_multilingual_and_new_domain_packs(self) -> None:
        """Verify ES/IT/DE/FR/CN-EN normalization and EVSE/HVAC/Drives packs."""
        from DefFileGenerator.knowledge_miner import clean_variable_key

        # NFKD combining-mark stripping before ASCII filtering
        assert clean_variable_key("Tensión de Red") == "tension de red"
        assert clean_variable_key("Außen Temperatur") == "aussen temperatur"

        multilingual_cases = [
            ("Potencia activa trifásica", "Inverter", "P_AC"),
            ("Frecuencia de red", "Meter", "FREQ"),
            ("Tensión fase 1", "Meter", "U_AC_1"),
            ("Energía diaria", "Inverter", "E_DAY"),
            ("Potenza attiva totale", "Inverter", "P_AC"),
            ("Frequenza di rete", "Meter", "FREQ"),
            ("Tensione fase 2", "Meter", "U_AC_2"),
            ("Stato di carica batteria", "Battery", "SOC"),
            ("逆变器有功功率", "Inverter", "P_AC"),
            ("电网频率", "Meter", "FREQ"),
            ("电池剩余电量", "Battery", "SOC"),
            ("Charging State", "Other", "STATE"),
            ("EVSE Error Code", "Other", "FAULT_CODE"),
            ("Set Charging Current Limit", "Other", ""),
            ("Outdoor temperature", "Other", "TEMP_AMB"),
            ("Supply temperature", "Other", ""),
            ("DC Link Voltage", "Other", "U_DC"),
            ("Heatsink Temp", "Other", "TEMP_INT"),
            ("AO value channel 0", "Other", ""),
        ]
        for label, eq, expected in multilingual_cases:
            with self.subTest(label=label):
                assert (
                    infer_sunpm_tag(label, equipment_type=eq, use_learned_dataset=False) == expected
                )

    def test_challenger_veto_metrology_units_precedence_and_boundary_inputs(self) -> None:
        """Regression tests for real catalog unit variants, rule precedence, and None/bool guards."""
        from DefFileGenerator.knowledge_miner import (
            infer_sunpm_tag_explained,
            validate_tag_metrology,
        )

        # 1. Real production/ unit variants must pass validate_tag_metrology
        valid_unit_variants = [
            ("TEMP_CELL", "ºC"),
            ("TEMP_CELL", "Degr. Celcius"),
            ("TEMP_INT", "Degr.celsius"),
            ("TEMP_INT", "Deg.celsius"),
            ("TEMP_INT", "Deg. Celsius"),
            ("TEMP_INT", "Celcius"),
            ("TEMP_INT", "0.1 deg cel"),
            ("TEMP_AMB", "°C / °F"),
            ("PF", "p.u"),
            ("PF_3", "Cos"),
            ("PF_1", "1/100 signed"),
            ("PF_2", "4Q_FP_PF"),
            ("PF", "u"),
            ("I_DC", "Irms"),
            ("FREQ", "Hz/10"),
            ("I_DC", "µA"),
            ("I_DC", "μA"),
        ]
        for tag, unit in valid_unit_variants:
            with self.subTest(tag=tag, unit=unit):
                res = validate_tag_metrology(tag, unit=unit, dtype="U16", fc="4")
                assert res.is_valid, f"Expected {tag!r} with unit={unit!r} to be valid: {res}"

        # 2. Rule-pack precedence & substring collision regressions
        for use_kb in (False, True):
            assert (
                infer_sunpm_tag_explained(
                    "Active Power Limitation Absolute",
                    unit="W",
                    fc="3",
                    action="1",
                    use_learned_dataset=use_kb,
                ).tag
                == "CMD_P_AC_SET_ABS"
            )
            assert (
                infer_sunpm_tag_explained(
                    "Active power limit",
                    unit="kW",
                    fc="3",
                    action="1",
                    use_learned_dataset=use_kb,
                ).tag
                == "CMD_P_AC_SET_ABS"
            )
            assert (
                infer_sunpm_tag_explained(
                    "LiquidCooling1 Ambient Temperature",
                    unit="°C",
                    use_learned_dataset=use_kb,
                ).tag
                == "TEMP_AMB"
            )
            assert (
                infer_sunpm_tag_explained(
                    "Grid Voltage Frequency",
                    unit="Hz",
                    use_learned_dataset=use_kb,
                ).tag
                == "FREQ"
            )

        # 3. Boundary gatekeeping: None kwargs & bool fc/action rejection
        res_none = validate_tag_metrology(
            None, unit=None, dtype=None, fc=None, action=None, name=None
        )
        assert res_none.is_valid
        attr_none = infer_sunpm_tag_explained(
            None,
            existing_tag=None,
            equipment_type=None,
            unit=None,
            dtype=None,
            fc=None,
            action=None,
        )
        assert attr_none.tag == ""
        assert attr_none.confidence == 0.0

        for bool_val in (True, False):
            res_bool_fc = validate_tag_metrology("CMD_ON", fc=bool_val)
            assert not res_bool_fc.is_valid
            assert res_bool_fc.code == "INCOHERENT_ACTION"

            res_bool_act = validate_tag_metrology("P_AC", action=bool_val)
            assert not res_bool_act.is_valid
            assert res_bool_act.code == "INCOHERENT_ACTION"

            attr_bool_fc = infer_sunpm_tag_explained("Start Inverter", fc=bool_val)
            assert attr_bool_fc.tag == ""
            assert attr_bool_fc.confidence == 0.0

            attr_bool_act = infer_sunpm_tag_explained("Total Active Power", action=bool_val)
            assert attr_bool_act.tag == ""
            assert attr_bool_act.confidence == 0.0


def test_sunpm_tag_inference_comprehensive_matrix() -> None:
    """Tests tag inference on 100+ industrial Modbus naming variations."""
    from DefFileGenerator.knowledge_miner import get_active_knowledge, infer_sunpm_tag

    knowledge = get_active_knowledge()
    test_cases = [
        ("Active Power", "P_AC"),
        ("Total Active Power", "P_AC"),
        ("Puissance Active Totale", "P_AC"),
        ("PAC", "P_AC"),
        ("Inverter Active Power (W)", "P_AC"),
        ("AC Active Power Output", "P_AC"),
        ("Active Power Total (kW)", "P_AC"),
        ("P_Total", "P_AC"),
        ("Reactive Power", "Q_AC"),
        ("Total Reactive Power", "Q_AC"),
        ("Puissance Réactive Totale", "Q_AC"),
        ("Apparent Power", "S_AC"),
        ("Total Apparent Power", "S_AC"),
        ("Puissance Apparente Totale", "S_AC"),
        ("Grid Frequency", "FREQ"),
        ("Fréquence Réseau", "FREQ"),
        ("AC Frequency", "FREQ"),
        ("Fac", "FREQ"),
        ("Power Factor", "PF"),
        ("Facteur de Puissance", "PF"),
        ("Cos Phi", "PF"),
        ("CosPhi", "PF"),
        ("Total Power Factor", "PF"),
        ("Phase A Voltage", "U_AC_1"),
        ("Voltage L1-N", "U_AC_1"),
        ("Tension Phase 1", "U_AC_1"),
        ("Phase B Voltage", "U_AC_2"),
        ("Voltage L2-N", "U_AC_2"),
        ("Phase C Voltage", "U_AC_3"),
        ("Voltage L3-N", "U_AC_3"),
        ("Phase A Current", "I_AC_1"),
        ("Current L1", "I_AC_1"),
        ("Courant Phase 1", "I_AC_1"),
        ("Phase B Current", "I_AC_2"),
        ("Current L2", "I_AC_2"),
        ("Phase C Current", "I_AC_3"),
        ("Current L3", "I_AC_3"),
        ("Phase A Active Power", "P_AC_1"),
        ("Active Power Phase 1", "P_AC_1"),
        ("Phase B Active Power", "P_AC_2"),
        ("Phase C Active Power", "P_AC_3"),
        ("Phase A Reactive Power", "Q_AC_1"),
        ("Phase B Reactive Power", "Q_AC_2"),
        ("Phase C Reactive Power", "Q_AC_3"),
        ("Phase A Apparent Power", "S_AC_1"),
        ("Phase B Apparent Power", "S_AC_2"),
        ("Phase C Apparent Power", "S_AC_3"),
        ("Apparent Power (sac1)", "S_AC_1"),
        ("Apparent Power (sac2)", "S_AC_2"),
        ("Apparent Power (sac3)", "S_AC_3"),
        ("Active Power (pac1)", "P_AC_1"),
        ("Active Power (pac2)", "P_AC_2"),
        ("Active Power (pac3)", "P_AC_3"),
        ("Voltage L1-L2", "U_AC_L1L2"),
        ("Voltage L2-L3", "U_AC_L2L3"),
        ("Voltage L3-L1", "U_AC_L3L1"),
        ("Total Energy", "E_TOT"),
        ("Total Forward Energy", "E_TOT"),
        ("Cumulative Energy", "E_TOT"),
        ("System Life kWh", "E_TOT"),
        ("Énergie Totale", "E_TOT"),
        ("Daily Energy", "E_DAY"),
        ("Energy Today", "E_DAY"),
        ("Énergie du Jour", "E_DAY"),
        ("Daily Power Generation", "E_DAY"),
        ("Export Energy", "E_EXP"),
        ("Import Energy", "E_IMP"),
        ("DC Voltage", "U_DC"),
        ("Tension DC", "U_DC"),
        ("Bus Voltage", "U_DC"),
        ("DC Current", "I_DC"),
        ("Courant DC", "I_DC"),
        ("DC Power", "P_DC"),
        ("Puissance DC", "P_DC"),
        ("Total DC Power", "P_DC"),
        ("MPPT 1 Voltage", "U_DC_MPPT_1"),
        ("MPPT 2 Voltage", "U_DC_MPPT_2"),
        ("MPPT 1 Current", "I_DC_MPPT_1"),
        ("MPPT 2 Current", "I_DC_MPPT_2"),
        ("MPPT 1 Power", "P_DC_MPPT_1"),
        ("MPPT 2 Power", "P_DC_MPPT_2"),
        ("PV1 Current", "I_DC_STRING_1"),
        ("PV2 Current", "I_DC_STRING_2"),
        ("Internal Temperature", "TEMP_INT"),
        ("Inverter Temperature", "TEMP_INT"),
        ("Heatsink Temperature", "TEMP_INT"),
        ("Insulation Resistance", "R_ISO"),
        ("Isolation Resistance", "R_ISO"),
        ("Serial Number", "SERIAL"),
        ("Numéro de Série", "SERIAL"),
        ("Device SN", "SERIAL"),
        ("Inverter SN", "SERIAL"),
        ("Device Model", "MODEL"),
        ("Product Model", "MODEL"),
        ("Modèle", "MODEL"),
        ("Start Inverter", "CMD_ON"),
        ("Power On Command", "CMD_ON"),
        ("Démarrage Onduleur", "CMD_ON"),
        ("Turn On", "CMD_ON"),
        ("Stop Inverter", "CMD_OFF"),
        ("Power Off Command", "CMD_OFF"),
        ("Arrêt Onduleur", "CMD_OFF"),
        ("Turn Off", "CMD_OFF"),
        ("Active Power Limitation (%)", "CMD_P_AC_SET_PERCENT"),
        ("Set Active Power Ratio", "CMD_P_AC_SET_PERCENT"),
        ("Reactive Power Setpoint (%)", "CMD_Q_AC_SET_PERCENT"),
        ("Power Limit Enable", "CMD_P_ENA"),
        ("Reactive Power Enable", "CMD_Q_ENA"),
        ("Battery SOC", "SOC"),
        ("State of Charge", "SOC"),
        ("Battery SOH", "SOH"),
        ("State of Health", "SOH"),
        ("Battery Temperature", "TEMP"),
        ("POA Irradiance", "POA"),
        ("GHI Irradiance", "GHI"),
        ("Ambient Temperature", "TEMP_AMB"),
        ("Module Temperature", "TEMP_CELL"),
        ("Wind Speed", "WIND_SPEED"),
        ("Relative Humidity", "HUMIDITY"),
    ]

    for var_name, expected_tag in test_cases:
        inferred = infer_sunpm_tag(var_name, knowledge=knowledge)
        assert inferred == expected_tag, (
            f"Variable '{var_name}' inferred as '{inferred}', expected '{expected_tag}'"
        )


if __name__ == "__main__":
    unittest.main()
