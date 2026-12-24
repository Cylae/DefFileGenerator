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


if __name__ == "__main__":
    unittest.main()
