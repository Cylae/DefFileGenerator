"""
Comprehensive validation and coverage test suite for the Knowledge Mining & Semantic Tag Engine.
Tests SunPM tag taxonomy integrity, multi-language pattern recognition (English, French, German, Chinese transliterations),
indentation and block alignment for E_IMP/E_EXP, and edge case resilience according to Apollo Engineering Invariants.
"""

from __future__ import annotations

import csv
import tempfile
import unittest
from pathlib import Path

from DefFileGenerator.knowledge_miner import (
    SUNPM_CANONICAL_TAGS,
    clean_variable_key,
    enrich_definition_file,
    enrich_definition_rows,
    infer_sunpm_tag,
    is_canonical_sunpm_tag,
    normalize_tag_to_sunpm,
)


class TestSunPMTaxonomyIntegrity(unittest.TestCase):
    """Verifies that the full SunPM canonical tag taxonomy is intact and well-formed."""

    def test_core_telemetry_tags_present(self) -> None:
        """Verify all essential inverter and meter telemetry tags exist in SUNPM_CANONICAL_TAGS."""
        expected_tags = [
            # Active, Reactive, Apparent Power
            "P_AC",
            "P_AC_1",
            "P_AC_2",
            "P_AC_3",
            "Q_AC",
            "Q_AC_1",
            "Q_AC_2",
            "Q_AC_3",
            "S_AC",
            "S_AC_1",
            "S_AC_2",
            "S_AC_3",
            # Voltages & Currents
            "U_AC",
            "U_AC_1",
            "U_AC_2",
            "U_AC_3",
            "U_AC_L1L2",
            "U_AC_L2L3",
            "U_AC_L3L1",
            "I_AC",
            "I_AC_1",
            "I_AC_2",
            "I_AC_3",
            # Frequency & Power Factor
            "FREQ",
            "FREQ_1",
            "FREQ_2",
            "FREQ_3",
            "PF",
            "PF_1",
            "PF_2",
            "PF_3",
            # Energy
            "E_DAY",
            "E_TOT",
            "E_TOT_1",
            "E_TOT_2",
            "E_TOT_3",
            "E_EXP",
            "E_IMP",
            # Ratings & DC Parameters
            "P_RATED",
            "Q_RATED",
            "U_DC",
            "I_DC",
            "P_DC",
            # Temperatures
            "TEMP",
            "TEMP_AMB",
            "TEMP_CELL",
            "TEMP_INT",
            "TEMP_MAX",
            "TEMP_MIN",
            # Battery & BESS
            "SOC",
            "SOH",
            "U_CELL_MAX",
            "U_CELL_MIN",
            # Sensors & Met
            "POA",
            "GHI",
            "WIND_SPEED",
            "WIND_BEARING",
            "HUMIDITY",
            "PRESSURE",
            "RAIN",
            # Diagnostics & State
            "STATE",
            "STATE_1",
            "FAULT_CODE",
            "R_ISO",
            # Metadata
            "SERIAL",
            "MODEL",
            "MANUFACTURER",
            "UNIT_ID",
            # Remote Commands
            "CMD_ON",
            "CMD_OFF",
            "CMD_P_AC_SET_PERCENT",
            "CMD_P_AC_SET_ABS",
            "CMD_P_ENA",
            "CMD_RAMP_TIME_S",
            "CMD_REVERT_TIME_S",
            "CMD_Q_AC_SET_PERCENT",
            "CMD_Q_AC_SET_ABS",
            "CMD_PF",
            "CMD_COMMIT",
        ]
        for tag in expected_tags:
            self.assertIn(tag, SUNPM_CANONICAL_TAGS, f"Missing canonical tag: {tag}")
            self.assertTrue(
                is_canonical_sunpm_tag(tag), f"is_canonical_sunpm_tag returned False for {tag}"
            )

    def test_dynamic_pattern_canonical_tags(self) -> None:
        """Verify dynamic numbered tags for MPPTs, strings, alarms, and states."""
        # MPPT and Strings
        for i in range(1, 13):
            self.assertTrue(is_canonical_sunpm_tag(f"U_DC_MPPT_{i}"))
            self.assertTrue(is_canonical_sunpm_tag(f"I_DC_MPPT_{i}"))
            self.assertTrue(is_canonical_sunpm_tag(f"P_DC_MPPT_{i}"))
            self.assertTrue(is_canonical_sunpm_tag(f"U_DC_STRING_{i}"))
            self.assertTrue(is_canonical_sunpm_tag(f"I_DC_STRING_{i}"))

        # Alarms and States
        for i in range(1, 33):
            self.assertTrue(is_canonical_sunpm_tag(f"ALARM_{i}"))
        for i in range(1, 17):
            self.assertTrue(is_canonical_sunpm_tag(f"STATE_{i}"))

        # Rejection of invalid tags
        invalid_tags = ["", "NOT_A_TAG", "U16", "FLOAT32", "MODBUS", "123", "P_AC_99_INVALID"]
        for inv in invalid_tags:
            self.assertFalse(is_canonical_sunpm_tag(inv), f"Expected False for {inv}")

    def test_per_phase_legacy_normalization(self) -> None:
        """Verify that L1..L3 alternates normalize to canonical _1.._3 tags."""
        alternates = [
            ("U_AC_L1", "U_AC_1"),
            ("U_AC_L2", "U_AC_2"),
            ("U_AC_L3", "U_AC_3"),
            ("I_AC_L1", "I_AC_1"),
            ("I_AC_L2", "I_AC_2"),
            ("I_AC_L3", "I_AC_3"),
            ("P_AC_L1", "P_AC_1"),
            ("P_AC_L2", "P_AC_2"),
            ("P_AC_L3", "P_AC_3"),
            ("Q_AC_L1", "Q_AC_1"),
            ("Q_AC_L2", "Q_AC_2"),
            ("Q_AC_L3", "Q_AC_3"),
            ("S_AC_L1", "S_AC_1"),
            ("S_AC_L2", "S_AC_2"),
            ("S_AC_L3", "S_AC_3"),
            ("FREQ_L1", "FREQ_1"),
            ("FREQ_L2", "FREQ_2"),
            ("FREQ_L3", "FREQ_3"),
            ("PF_L1", "PF_1"),
            ("PF_L2", "PF_2"),
            ("PF_L3", "PF_3"),
            ("E_TOT_L1", "E_TOT_1"),
            ("E_TOT_L2", "E_TOT_2"),
            ("E_TOT_L3", "E_TOT_3"),
        ]
        for legacy, canonical in alternates:
            self.assertEqual(normalize_tag_to_sunpm(legacy), canonical)
            self.assertTrue(is_canonical_sunpm_tag(canonical))


class TestMultiLanguagePatternRecognition(unittest.TestCase):
    """Validates regex and keyword pattern recognition across English, French, German, and Chinese transliterations."""

    def test_english_inverter_and_meter_patterns(self) -> None:
        """Verify English telemetry and command inference."""
        cases = [
            ("Total Active Power", "P_AC"),
            ("Phase 1 Active Power", "P_AC_1"),
            ("Phase B Active Power", "P_AC_2"),
            ("Phase C Active Power", "P_AC_3"),
            ("Total Reactive Power", "Q_AC"),
            ("Total Apparent Power", "S_AC"),
            ("Grid Frequency", "FREQ"),
            ("Total Power Factor", "PF"),
            ("Phase A Voltage", "U_AC_1"),
            ("Line 1 to Line 2 Voltage", "U_AC_L1L2"),
            ("Phase B to Phase C Voltage", "U_AC_L2L3"),
            ("Phase C to Phase A Voltage", "U_AC_L3L1"),
            ("Total AC Current", "I_AC"),
            ("Phase 1 Current", "I_AC_1"),
            ("Daily Energy Yield", "E_DAY"),
            ("Cumulative Total Energy", "E_TOT"),
            ("Active Import Energy", "E_IMP"),
            ("Active Export Energy", "E_EXP"),
            ("DC Bus Voltage", "U_DC"),
            ("DC Bus Current", "I_DC"),
            ("Ambient Temperature", "TEMP_AMB"),
            ("Inverter Internal Temperature", "TEMP_INT"),
            ("Battery State of Charge", "SOC"),
            ("Battery State of Health", "SOH"),
            ("Turn On Inverter", "CMD_ON"),
            ("Turn Off Inverter", "CMD_OFF"),
        ]
        for name, expected in cases:
            tag = infer_sunpm_tag(name, use_learned_dataset=False)
            self.assertEqual(
                tag,
                expected,
                f"Failed English inference for '{name}': got '{tag}', expected '{expected}'",
            )

    def test_french_inverter_and_meter_patterns(self) -> None:
        """Verify French telemetry and command inference."""
        cases = [
            ("Puissance active totale", "P_AC"),
            ("Puissance active phase 1", "P_AC_1"),
            ("Puissance active phase 2", "P_AC_2"),
            ("Puissance active phase 3", "P_AC_3"),
            ("Puissance réactive totale", "Q_AC"),
            ("Puissance apparente totale", "S_AC"),
            ("Fréquence du réseau", "FREQ"),
            ("Facteur de puissance total", "PF"),
            ("Tension simple phase 1", "U_AC_1"),
            ("Tension réseau phase 2", "U_AC_2"),
            ("Tension réseau phase 3", "U_AC_3"),
            ("Tension composée L1-L2", "U_AC_L1L2"),
            ("Tension de réseau phase L2 contre L3", "U_AC_L2L3"),
            ("Tension composée phase L3 et L1", "U_AC_L3L1"),
            ("Courant réseau total", "I_AC"),
            ("Courant phase 1", "I_AC_1"),
            ("Energie journalière", "E_DAY"),
            ("Energie active totale", "E_TOT"),
            ("Energie active importée", "E_IMP"),
            ("Energie active exportée", "E_EXP"),
            ("Prélèvement actif", "E_IMP"),
            ("Injection active", "E_EXP"),
            ("Tension bus continu", "U_DC"),
            ("Courant continu", "I_DC"),
            ("Température ambiante", "TEMP_AMB"),
            ("Température interne", "TEMP_INT"),
            ("Etat de charge batterie", "SOC"),
            ("Etat de santé batterie", "SOH"),
            ("Démarrage onduleur", "CMD_ON"),
            ("Arrêt onduleur", "CMD_OFF"),
        ]
        for name, expected in cases:
            tag = infer_sunpm_tag(name, use_learned_dataset=False)
            self.assertEqual(
                tag,
                expected,
                f"Failed French inference for '{name}': got '{tag}', expected '{expected}'",
            )

    def test_german_inverter_and_meter_patterns(self) -> None:
        """Verify German telemetry and command inference."""
        cases = [
            ("Wirkleistung", "P_AC"),
            ("Wirkleistung Phase 1", "P_AC_1"),
            ("Wirkleistung Phase 2", "P_AC_2"),
            ("Wirkleistung Phase 3", "P_AC_3"),
            ("Blindleistung", "Q_AC"),
            ("Scheinleistung", "S_AC"),
            ("Nennleistung", "P_RATED"),
            ("Netzfrequenz", "FREQ"),
            ("Leistungsfaktor", "PF"),
            ("Verschiebungsfaktor", "PF"),
            ("Netzspannung", "U_AC_L1L2"),
            ("Spannung L1-L2", "U_AC_L1L2"),
            ("Spannung L2-L3", "U_AC_L2L3"),
            ("Spannung L3-L1", "U_AC_L3L1"),
            ("Phasenspannung L1", "U_AC_1"),
            ("Phasenspannung L2", "U_AC_2"),
            ("Phasenspannung L3", "U_AC_3"),
            ("Netzstrom", "I_AC"),
            ("Strom L1", "I_AC_1"),
            ("Strom L2", "I_AC_2"),
            ("Strom L3", "I_AC_3"),
            ("Gesamtertrag", "E_TOT"),
            ("Gesamtenergie", "E_TOT"),
            ("Tagesertrag", "E_DAY"),
            ("Tagesenergie", "E_DAY"),
            ("Wirkenergie Bezug", "E_IMP"),
            ("Bezugsenergie", "E_IMP"),
            ("Bezug kWh", "E_IMP"),
            ("Wirkenergie Einspeisung", "E_EXP"),
            ("Einspeiseenergie", "E_EXP"),
            ("Einspeisung kWh", "E_EXP"),
            ("Gleichspannung", "U_DC"),
            ("Gleichstrom", "I_DC"),
            ("Zwischenkreisspannung", "U_DC"),
            ("Umgebungstemperatur", "TEMP_AMB"),
            ("Innentemperatur", "TEMP_INT"),
            ("Ladezustand", "SOC"),
            ("Alterungszustand", "SOH"),
            ("Einschalten", "CMD_ON"),
            ("Ausschalten", "CMD_OFF"),
            ("Seriennummer", "SERIAL"),
            ("Modell", "MODEL"),
            ("Hersteller", "MANUFACTURER"),
            ("Geräteadresse", "UNIT_ID"),
        ]
        for name, expected in cases:
            tag = infer_sunpm_tag(name, use_learned_dataset=False)
            self.assertEqual(
                tag,
                expected,
                f"Failed German inference for '{name}': got '{tag}', expected '{expected}'",
            )

    def test_chinese_transliteration_patterns(self) -> None:
        """Verify Chinese pinyin transliteration telemetry and command inference."""
        cases = [
            ("Yougong Gonglv", "P_AC"),
            ("Yougong L1", "P_AC_1"),
            ("Yougong L2", "P_AC_2"),
            ("Yougong L3", "P_AC_3"),
            ("Wugong Gonglv", "Q_AC"),
            ("Shizai Gonglv", "S_AC"),
            ("Eding Gonglv", "P_RATED"),
            ("Wangce Dianya", "U_AC_L1L2"),
            ("AB Dianya", "U_AC_L1L2"),
            ("BC Dianya", "U_AC_L2L3"),
            ("CA Dianya", "U_AC_L3L1"),
            ("Dianya L1", "U_AC_1"),
            ("Dianya L2", "U_AC_2"),
            ("Dianya L3", "U_AC_3"),
            ("Wangce Dianliu", "I_AC"),
            ("Dianliu L1", "I_AC_1"),
            ("Dianliu L2", "I_AC_2"),
            ("Dianliu L3", "I_AC_3"),
            ("Pinlv", "FREQ"),
            ("Gonglv Yinshu", "PF"),
            ("Rifadianliang", "E_DAY"),
            ("Zong Fadianliang", "E_TOT"),
            ("Leiji Fadianliang", "E_TOT"),
            ("Zhengxiang Yougong", "E_IMP"),
            ("Fanxiang Yougong", "E_EXP"),
            ("Zhiliu Dianya", "U_DC"),
            ("Zhiliu Dianliu", "I_DC"),
            ("Zhiliu Gonglv", "P_DC"),
            ("Huanjing Wendu", "TEMP_AMB"),
            ("Neibu Wendu", "TEMP_INT"),
            ("Dianchi SOC", "SOC"),
            ("Shengyu Dianliang", "SOC"),
            ("Jiankang Zhuangtai", "SOH"),
            ("Kaiji", "CMD_ON"),
            ("Tingji", "CMD_OFF"),
            ("Guanji", "CMD_OFF"),
            ("Xuliehao", "SERIAL"),
            ("Xinghao", "MODEL"),
            ("Changjia", "MANUFACTURER"),
            ("Shebei Dizhi", "UNIT_ID"),
        ]
        for name, expected in cases:
            tag = infer_sunpm_tag(name, use_learned_dataset=False)
            self.assertEqual(
                tag,
                expected,
                f"Failed Chinese transliteration inference for '{name}': got '{tag}', expected '{expected}'",
            )


class TestEnergyBlockIndentationAndEdgeCases(unittest.TestCase):
    """Ensures E_IMP, E_EXP, and E_TOT block alignments and edge case boundaries are rigorously tested."""

    def test_import_and_export_without_energy_keyword(self) -> None:
        """Verify meter variables without explicit 'energy' keyword correctly infer E_IMP and E_EXP."""
        self.assertEqual(infer_sunpm_tag("Active Import", use_learned_dataset=False), "E_IMP")
        self.assertEqual(infer_sunpm_tag("Active Export", use_learned_dataset=False), "E_EXP")
        self.assertEqual(infer_sunpm_tag("Import Active", use_learned_dataset=False), "E_IMP")
        self.assertEqual(infer_sunpm_tag("Export Active", use_learned_dataset=False), "E_EXP")
        self.assertEqual(infer_sunpm_tag("Total Active Import", use_learned_dataset=False), "E_IMP")
        self.assertEqual(infer_sunpm_tag("Total Active Export", use_learned_dataset=False), "E_EXP")
        self.assertEqual(infer_sunpm_tag("Import kWh", use_learned_dataset=False), "E_IMP")
        self.assertEqual(infer_sunpm_tag("Export kWh", use_learned_dataset=False), "E_EXP")
        self.assertEqual(
            infer_sunpm_tag("Active Import Energy", use_learned_dataset=False), "E_IMP"
        )
        self.assertEqual(
            infer_sunpm_tag("Active Export Energy", use_learned_dataset=False), "E_EXP"
        )

    def test_power_vs_energy_exclusion(self) -> None:
        """Verify that variables with 'power' or 'puissance' are classified as power, not energy."""
        self.assertEqual(infer_sunpm_tag("Active Import Power", use_learned_dataset=False), "P_AC")
        self.assertEqual(infer_sunpm_tag("Active Export Power", use_learned_dataset=False), "P_AC")
        self.assertEqual(
            infer_sunpm_tag("Puissance active import", use_learned_dataset=False), "P_AC"
        )
        self.assertEqual(
            infer_sunpm_tag("Puissance active export", use_learned_dataset=False), "P_AC"
        )

    def test_autoconso_not_confused_with_e_imp(self) -> None:
        """Verify 'autoconso' does not match the 'conso' substring inside the E_IMP block."""
        tag = infer_sunpm_tag(
            "Taux d'autoconso", use_learned_dataset=False, equipment_type="Display"
        )
        self.assertNotEqual(tag, "E_IMP")
        self.assertEqual(tag, "SELF_CONSUMPTION_RATIO")

    def test_reserved_and_dummy_registers(self) -> None:
        """Verify reserved/placeholder names return empty string."""
        for dummy in [
            "Reserved",
            "réservé",
            "Reserve",
            "Not Used",
            "unused",
            "N.U.",
            "None",
            "-",
            "--",
        ]:
            self.assertEqual(infer_sunpm_tag(dummy), "")
            self.assertEqual(infer_sunpm_tag(dummy, use_learned_dataset=False), "")

    def test_clean_variable_key_multilingual(self) -> None:
        """Verify token normalization preserves semantic intent across languages and removes prefixes."""
        self.assertEqual(clean_variable_key("Wechselrichter - Wirkleistung (W)"), "wirkleistung")
        self.assertEqual(clean_variable_key("1#PCS - Inverter Active Power [kW]"), "active power")
        self.assertEqual(clean_variable_key("Nibianqi - Dianya L1"), "dianya l1")
        self.assertEqual(clean_variable_key("INV_01 - Tension réseau"), "tension reseau")


class TestEnrichmentPipelineRoundtrip(unittest.TestCase):
    """Verifies CSV and row dictionary batch enrichment using the knowledge miner."""

    def test_enrich_rows_multilingual(self) -> None:
        """Verify enriching row dictionaries adds tags for multilingual inputs."""
        rows = [
            {"Name": "Wirkleistung", "Tag": ""},
            {"Name": "Netzspannung", "Tag": ""},
            {"Name": "Dianya L1", "Tag": ""},
            {"Name": "Active Import", "Tag": ""},
            {"Name": "Active Export", "Tag": ""},
            {"Name": "RealPower", "Tag": "RealPower"},  # Legacy to be normalized
        ]
        modified = enrich_definition_rows(rows, equipment_type="Inverter")
        self.assertEqual(modified, 6)
        self.assertEqual(rows[0]["Tag"], "P_AC")
        self.assertEqual(rows[1]["Tag"], "U_AC_L1L2")
        self.assertEqual(rows[2]["Tag"], "U_AC_1")
        self.assertEqual(rows[3]["Tag"], "E_IMP")
        self.assertEqual(rows[4]["Tag"], "E_EXP")
        self.assertEqual(rows[5]["Tag"], "P_AC")

    def test_enrich_file_atomic(self) -> None:
        """Verify enrich_definition_file reads and writes atomically with proper tags."""
        with tempfile.TemporaryDirectory() as tmpdir:
            csv_in = Path(tmpdir) / "multilingual_test.csv"
            csv_out = Path(tmpdir) / "multilingual_out.csv"

            content = [
                ["Modbus", "Inverter", "MultilingualVendor", "TestModel"],
                ["1", "3", "100", "U16", "", "Wirkleistung", "", "1.0", "0.0", "W", "4"],
                ["2", "3", "101", "U16", "", "Spannung L1-L2", "", "0.1", "0.0", "V", "4"],
                ["3", "3", "102", "U32", "", "Active Import", "", "1.0", "0.0", "kWh", "4"],
                ["4", "3", "104", "U32", "", "Active Export", "", "1.0", "0.0", "kWh", "4"],
            ]
            with open(csv_in, "w", encoding="utf-8", newline="") as f:
                writer = csv.writer(f, delimiter=";")
                writer.writerows(content)

            count = enrich_definition_file(str(csv_in), str(csv_out))
            self.assertEqual(count, 4)

            with open(csv_out, encoding="utf-8") as f:
                reader = list(csv.reader(f, delimiter=";"))

            self.assertEqual(reader[1][6], "P_AC")
            self.assertEqual(reader[2][6], "U_AC_L1L2")
            self.assertEqual(reader[3][6], "E_IMP")
            self.assertEqual(reader[4][6], "E_EXP")

    def test_auto_fix_never_assigns_cmd_tag_to_readonly_fc(self) -> None:
        from DefFileGenerator.knowledge_miner import auto_fix_definition_file

        with tempfile.TemporaryDirectory() as tmp:
            csv_in = Path(tmp) / "ro.csv"
            csv_in.write_text(
                "Modbus;Inverter;Zigor;STR20-50;;;;;;;\r\n"
                "1;4;3123;U16;;Remote Control Enable;;1.000000;0.000000;;4\r\n"
                "2;2;10;BITS;;Power Limitation Enable;;1.000000;0.000000;;4\r\n",
                encoding="utf-8",
            )
            auto_fix_definition_file(str(csv_in))
            rows = list(csv.reader(csv_in.open(encoding="utf-8"), delimiter=";"))
            assert not rows[1][6].startswith("CMD_")
            assert not rows[2][6].startswith("CMD_")


def test_knowledge_miner_fc_regex_fallback() -> None:
    from DefFileGenerator.knowledge_miner import parse_function_code_from_text

    assert parse_function_code_from_text("function code: 05") == "1"
    assert parse_function_code_from_text("function code: 02") == "2"
    assert parse_function_code_from_text("code fonction: 06") == "3"
    assert parse_function_code_from_text("fc: 04") == "4"


def test_knowledge_miner_infer_action_code() -> None:
    from DefFileGenerator.knowledge_miner import infer_action_code

    assert infer_action_code("set_active_power", fc=5, rw_field="w") == "1"
    assert infer_action_code("RES.", fc=4, rw_field="r") == "0"
    assert infer_action_code("grid_fault_alarm", fc=4, rw_field="r") == "9"


def test_load_dataset_knowledge_from_default_path() -> None:
    from DefFileGenerator.knowledge_miner import (
        DEFAULT_DATASET_PATH,
        DatasetKnowledge,
        load_dataset_knowledge,
    )

    assert DEFAULT_DATASET_PATH.is_file(), f"{DEFAULT_DATASET_PATH} must exist"
    knowledge = load_dataset_knowledge()
    assert knowledge is not None
    assert isinstance(knowledge, DatasetKnowledge)
    assert knowledge.total_definitions_mined >= 800
    assert knowledge.total_registers_mined >= 200_000
    assert len(knowledge.name_to_tag) >= 800
    assert "P_AC" in knowledge.tag_counts
    assert "CMD_P_AC_SET_PERCENT" in knowledge.tag_counts
    assert "SERIAL" in knowledge.tag_counts
    assert "MODEL" in knowledge.tag_counts
    assert "E_TOT" in knowledge.tag_counts
    assert "E_DAY" in knowledge.tag_counts


def test_load_dataset_knowledge_missing_and_corrupt(tmp_path: Path) -> None:
    from DefFileGenerator.knowledge_miner import load_dataset_knowledge

    missing_file = tmp_path / "non_existent_knowledge.json"
    assert load_dataset_knowledge(missing_file) is None

    corrupt_file = tmp_path / "corrupt_knowledge.json"
    corrupt_file.write_text("{This is not valid JSON!}", encoding="utf-8")
    assert load_dataset_knowledge(corrupt_file) is None


def test_get_active_knowledge_singleton() -> None:
    from DefFileGenerator.knowledge_miner import DatasetKnowledge, get_active_knowledge

    k1 = get_active_knowledge()
    assert isinstance(k1, DatasetKnowledge)
    assert k1.total_definitions_mined > 0
    k2 = get_active_knowledge()
    assert k1 is k2


def test_train_knowledge_from_definitions_recursive_vs_flat(tmp_path: Path) -> None:
    from DefFileGenerator.knowledge_miner import train_knowledge_from_definitions

    header = "modbusRTU;Inverter;TestMfg;TestModel;;;;;;;\n"
    row = "1;3;100;U16;;Active Power;P_AC;1;0;W;4\n"

    (tmp_path / "root_def.csv").write_text(header + row, encoding="utf-8")
    sub1 = tmp_path / "sub1"
    sub1.mkdir()
    (sub1 / "sub1_def.csv").write_text(header + row, encoding="utf-8")
    sub2 = sub1 / "sub2"
    sub2.mkdir()
    (sub2 / "sub2_def.csv").write_text(header + row, encoding="utf-8")

    flat_knowledge = train_knowledge_from_definitions(
        directories=tmp_path, auto_activate=False, force_retrain=True, recursive=False
    )
    assert flat_knowledge.total_definitions_mined == 1

    rec_knowledge = train_knowledge_from_definitions(
        directories=tmp_path, auto_activate=False, force_retrain=True, recursive=True
    )
    assert rec_knowledge.total_definitions_mined == 3


def test_train_knowledge_from_definitions_seen_files_deduplication(tmp_path: Path) -> None:
    from DefFileGenerator.knowledge_miner import train_knowledge_from_definitions

    header = "modbusRTU;Inverter;TestMfg;TestModel;;;;;;;\n"
    row = "1;3;100;U16;;Active Power;P_AC;1;0;W;4\n"

    dir1 = tmp_path / "dir1"
    dir2 = tmp_path / "dir2"
    dir1.mkdir()
    dir2.mkdir()
    (dir1 / "same_model.csv").write_text(header + row, encoding="utf-8")
    (dir2 / "same_model.csv").write_text(header + row, encoding="utf-8")

    knowledge = train_knowledge_from_definitions(
        directories=[dir1, dir2], auto_activate=False, force_retrain=True, recursive=True
    )
    assert knowledge.total_definitions_mined == 1


def test_dataset_knowledge_metric_query_edge_cases() -> None:
    from DefFileGenerator.knowledge_miner import DatasetKnowledge

    k = DatasetKnowledge()
    assert k.get_metric_units("P_AC") == {}
    assert k.get_metric_types("P_AC") == {}
    assert k.get_metric_actions("P_AC") == {}

    k.record_variable(
        name="Active Power Total",
        tag="P_AC",
        dtype="U32",
        unit="kW",
        action="4",
    )
    assert k.get_metric_units("P_AC") == {"kW": 1}
    assert k.get_metric_types("P_AC") == {"U32": 1}
    assert k.get_metric_actions("P_AC") == {"4": 1}
    assert k.get_metric_units("Active Power Total") == {"kW": 1}

    k.record_variable(name="", tag="P_AC")
    k.record_variable(name="Something", tag="")
    assert k.total_definitions_mined == 0


def test_clean_variable_key_multilingual_and_prefixes() -> None:
    assert clean_variable_key("1#PCS - Inverter Active Power (kW)") == "active power"
    assert clean_variable_key("INV_01 - Grid Voltage [V]") == "grid voltage"
    assert clean_variable_key("Puissance active totale") == "puissance active totale"
    assert clean_variable_key("Wirkleistung Phase L1 (W)") == "wirkleistung phase l1"
    assert clean_variable_key("  MPPT2_Current {A}  ") == "mppt2 current"
    assert clean_variable_key("---") == ""
    assert clean_variable_key("") == ""


def test_sunpm_tag_inference_real_world_corpus() -> None:
    from DefFileGenerator.knowledge_miner import get_active_knowledge

    k = get_active_knowledge()
    assert infer_sunpm_tag("Total Active Power", knowledge=k) == "P_AC"
    assert infer_sunpm_tag("Daily Power Generation", knowledge=k) == "E_DAY"
    assert infer_sunpm_tag("Total Forward Active Energy", knowledge=k) == "E_TOT"
    assert infer_sunpm_tag("CosPhi", knowledge=k) == "PF"
    assert infer_sunpm_tag("Power limitation percent", knowledge=k) == "CMD_P_AC_SET_PERCENT"
    assert infer_sunpm_tag("Turn On Command", knowledge=k) == "CMD_ON"
    assert infer_sunpm_tag("Turn Off Command", knowledge=k) == "CMD_OFF"


def test_auto_fix_definition_legacy_to_canonical(tmp_path: Path) -> None:
    from DefFileGenerator.knowledge_miner import auto_fix_definition_file

    def_file = tmp_path / "legacy_tags.csv"
    lines = [
        "modbusRTU;Inverter;Vendor;Model;;;;;;;",
        "1;3;100;U32;;Total Active Power;RealPower;1.000000;0;kW;4",
        "2;3;102;U32;;Total Cumulative Energy;EnergyTotal;1.000000;0;kWh;4",
        "3;3;104;U16;;Daily Energy Yield;EnergyDay;1.000000;0;kWh;4",
    ]
    def_file.write_text("\n".join(lines), encoding="utf-8-sig")

    repairs = auto_fix_definition_file(def_file)
    assert repairs["tags_normalized"] >= 1
    assert def_file.is_file()

    with open(def_file, encoding="utf-8-sig") as f:
        reader = list(csv.reader(f, delimiter=";", lineterminator="\n"))
    assert len(reader) == 4
    assert reader[1][6] == "P_AC"
    assert reader[2][6] == "E_TOT"
    assert reader[3][6] == "E_DAY"


def test_real_world_definitions_audit_from_share() -> None:
    import os

    import pytest

    from DefFileGenerator.knowledge_miner import (
        DEFAULT_EQUIPEMENTIERS_DIR,
        audit_definition_file,
    )

    if os.environ.get("ENABLE_NETWORK_SHARE_TESTS") != "1" and not (
        os.environ.get("EQUIPEMENTIERS_DIR") and os.path.exists(os.environ["EQUIPEMENTIERS_DIR"])
    ):
        pytest.skip(f"Network share not accessible or disabled: {DEFAULT_EQUIPEMENTIERS_DIR}")

    share = Path(os.environ.get("EQUIPEMENTIERS_DIR") or DEFAULT_EQUIPEMENTIERS_DIR)
    target_rel_files = [
        r"Acrel\METER_ACREL_DTSD1352.csv",
        r"SMA\SMA_Modbus.csv",
        r"CarloGavazzi\Meter\CarloGavazzi_EM210.csv",
        r"Legrand\Meter\METER_LEGRAND_LG412041.csv",
        r"Solax\SOLAX-X1-X3-GENERIC.csv",
    ]

    audited = 0
    for rel in target_rel_files:
        full_path = share / rel
        if full_path.is_file():
            report = audit_definition_file(full_path, strict_overlap=False)
            assert report.register_count > 0, f"{rel} should yield registers"
            assert report.filepath == str(full_path)
            audited += 1
    assert audited > 0, f"No expected benchmark CSVs found under {share}"


def test_normalize_tag_to_sunpm_edge_cases() -> None:
    assert normalize_tag_to_sunpm("") == ""
    assert normalize_tag_to_sunpm("   ") == ""
    assert normalize_tag_to_sunpm("RealPower") == "P_AC"
    assert normalize_tag_to_sunpm("realpower") == "P_AC"
    assert normalize_tag_to_sunpm("  UNKNOWN_TAG_XYZ  ") == "UNKNOWN_TAG_XYZ"


def test_infer_webdyn_tag_prefix_stripping() -> None:
    from DefFileGenerator.knowledge_miner import infer_webdyn_tag

    assert infer_webdyn_tag("PCS1 - Total Active Power", existing_tag="P_AC") == "P_AC"
    assert infer_webdyn_tag("1#PCS - Total Active Power") == "RealPower"
    assert infer_webdyn_tag("Random Variable 123") == ""


def test_infer_sunpm_tag_existing_tag_branching() -> None:
    assert (
        infer_sunpm_tag("Active Power", existing_tag="RealPower", normalize_existing=True) == "P_AC"
    )
    assert (
        infer_sunpm_tag("Active Power", existing_tag="RealPower", normalize_existing=False)
        == "RealPower"
    )
    assert (
        infer_sunpm_tag("Custom Name", existing_tag="CUSTOM_TAG", normalize_existing=True)
        == "CUSTOM_TAG"
    )


def test_infer_sunpm_tag_control_commands() -> None:
    assert infer_sunpm_tag("Control Power Enable (wmaxlim)") == "CMD_P_ENA"
    assert (
        infer_sunpm_tag("Reactive Power Setpoint", equipment_type="Inverter")
        == "CMD_Q_AC_SET_PERCENT"
    )
    assert infer_sunpm_tag("Reactive Power Setpoint (kVAR)") == "CMD_Q_AC_SET_ABS"
    assert infer_sunpm_tag("Reactive Power Setpoint (VAR)") == "CMD_Q_AC_SET_ABS"
    assert infer_sunpm_tag("Reactive Power Setpoint (abs)") == "CMD_Q_AC_SET_ABS"
    assert infer_sunpm_tag("Active Power Limit (kW)") == "CMD_P_AC_SET_ABS"
    assert infer_sunpm_tag("Active Power Limit (W)") == "CMD_P_AC_SET_ABS"
    assert infer_sunpm_tag("Active Power Limit (abs)") == "CMD_P_AC_SET_ABS"
    assert infer_sunpm_tag("Active Power Limitation Ratio (%)") == "CMD_P_AC_SET_PERCENT"
    assert infer_sunpm_tag("Commit Parameters Command") == "CMD_COMMIT"


def test_infer_sunpm_tag_ac_measurements() -> None:
    assert infer_sunpm_tag("Voltage UA") == "U_AC_1"
    assert infer_sunpm_tag("Voltage UB") == "U_AC_2"
    assert infer_sunpm_tag("Voltage UC") == "U_AC_3"
    assert infer_sunpm_tag("Reactive Power Phase A (qac1)") == "Q_AC_1"
    assert infer_sunpm_tag("Reactive Power Phase B (qac2)") == "Q_AC_2"
    assert infer_sunpm_tag("Reactive Power Phase C (qac3)") == "Q_AC_3"
    assert infer_sunpm_tag("Active Power Phase A (pac1)") == "P_AC_1"
    assert infer_sunpm_tag("Active Power Phase B (pac2)") == "P_AC_2"
    assert infer_sunpm_tag("Active Power Phase C (pac3)") == "P_AC_3"
    assert infer_sunpm_tag("Apparent Power (sac1)") == "S_AC_1"
    assert infer_sunpm_tag("Apparent Power (sac2)") == "S_AC_2"
    assert infer_sunpm_tag("Apparent Power (sac3)") == "S_AC_3"
    assert infer_sunpm_tag("Apparent Power") == "S_AC"
    assert infer_sunpm_tag("Grid Frequency Phase A (l1)") == "FREQ_1"
    assert infer_sunpm_tag("Grid Frequency Phase B (l2)") == "FREQ_2"
    assert infer_sunpm_tag("Grid Frequency Phase C (l3)") == "FREQ_3"
    assert infer_sunpm_tag("Power Factor Phase A (l1)") == "PF_1"
    assert infer_sunpm_tag("Power Factor Phase B (l2)") == "PF_2"
    assert infer_sunpm_tag("Power Factor Phase C (l3)") == "PF_3"
    assert infer_sunpm_tag("Energy Exported (kWh)") == "E_EXP"
    assert infer_sunpm_tag("Total Energy L1") == "E_TOT_1"
    assert infer_sunpm_tag("Total Energy L2") == "E_TOT_2"
    assert infer_sunpm_tag("Total Energy L3") == "E_TOT_3"


def test_infer_sunpm_tag_mppt_strings_dc_and_sensors() -> None:
    assert infer_sunpm_tag("MPPT 1 Current") == "I_DC_MPPT_1"
    assert infer_sunpm_tag("MPPT 2 Voltage") == "U_DC_MPPT_2"
    assert infer_sunpm_tag("MPPT 3 Power") == "P_DC_MPPT_3"
    assert infer_sunpm_tag("PV String 1 Current") == "I_DC_STRING_1"
    assert infer_sunpm_tag("PV String 2 Voltage") == "U_DC_STRING_2"
    assert infer_sunpm_tag("DC Bus Voltage") == "U_DC"
    assert infer_sunpm_tag("DC Bus Current") == "I_DC"
    assert infer_sunpm_tag("DC Bus Power") == "P_DC"
    assert infer_sunpm_tag("Module Temperature") == "TEMP_CELL"
    assert infer_sunpm_tag("Heatsink Temperature") == "TEMP_INT"
    assert infer_sunpm_tag("Global Horizontal Irradiance") == "GHI"
    assert infer_sunpm_tag("Plane of Array Irradiance") == "POA"
    assert infer_sunpm_tag("Wind Bearing") == "WIND_BEARING"
    assert infer_sunpm_tag("Ambient Humidity") == "HUMIDITY"
    assert infer_sunpm_tag("Atmospheric Pressure") == "PRESSURE"
    assert infer_sunpm_tag("Rainfall") == "RAIN"
    assert infer_sunpm_tag("State of Health", equipment_type="BESS") == "SOH"
    assert infer_sunpm_tag("Insulation Resistance (R_ISO)") == "R_ISO"
    assert infer_sunpm_tag("Manufacturer Name") == "MANUFACTURER"
    assert infer_sunpm_tag("Modbus Slave Address") == "UNIT_ID"
    assert (
        infer_sunpm_tag("Daily Avoided CO2 Emissions", equipment_type="Display")
        == "AVOIDED_CO2_DAY"
    )
    assert infer_sunpm_tag("Avoided CO2 Emissions", equipment_type="Display") == "AVOIDED_CO2"
    assert (
        infer_sunpm_tag("Self-Consumption Rate", equipment_type="Display")
        == "SELF_CONSUMPTION_RATIO"
    )
    assert infer_sunpm_tag("Load Power Consumption", equipment_type="Display") == "LOAD_P_AC"


def test_enrich_definition_rows_modes() -> None:
    rows = [
        {"Name": "Grid Frequency", "Tag": "GridFrequency"},
        {"Name": "Active Power", "Tag": "P_AC"},
        {"Name": "Custom Unmatched", "Tag": ""},
    ]
    modified = enrich_definition_rows(rows, overwrite_existing=False, normalize_legacy=True)
    assert modified == 1
    assert rows[0]["Tag"] == "FREQ"
    assert rows[1]["Tag"] == "P_AC"
    assert rows[2]["Tag"] == ""

    rows_overwrite = [{"Name": "Grid Frequency", "Tag": "CUSTOM_FREQ"}]
    modified_ov = enrich_definition_rows(rows_overwrite, overwrite_existing=True)
    assert modified_ov == 1
    assert rows_overwrite[0]["Tag"] == "FREQ"


def test_enrich_definition_file_edge_cases() -> None:
    with tempfile.TemporaryDirectory() as tmp_dir:
        empty_csv = Path(tmp_dir) / "empty.csv"
        empty_csv.write_text("", encoding="utf-8")
        assert enrich_definition_file(str(empty_csv)) == 0

        content = (
            "Header1;Inverter;Header3\n"
            "Row;Too;Short\n"
            "1;30000;4;1;1;Grid Frequency;GridFrequency\n"
            "1;30001;4;1;1;Custom Parameter;\n"
        )
        sample_csv = Path(tmp_dir) / "sample.csv"
        sample_csv.write_text(content, encoding="utf-8")

        out_csv = Path(tmp_dir) / "enriched.csv"
        modified = enrich_definition_file(str(sample_csv), output_path=str(out_csv))
        assert modified == 1
        written = out_csv.read_text(encoding="utf-8")
        assert "FREQ" in written
        assert "Row;Too;Short" in written


def test_infer_action_code_matrix() -> None:
    from DefFileGenerator.knowledge_miner import infer_action_code

    assert infer_action_code("Reserved register") == "0"
    assert infer_action_code("RES") == "0"
    assert infer_action_code("Write Active Power Limit", fc=6) == "1"
    assert infer_action_code("High Temperature Alarm") == "9"
    assert infer_action_code("Overvoltage Fault") == "9"
    assert infer_action_code("Grid Voltage L1") == "4"


def test_parse_function_code_from_text_matrix() -> None:
    from DefFileGenerator.knowledge_miner import parse_function_code_from_text

    assert parse_function_code_from_text("Function Code: 0x01 - Read Coils") == "1"
    assert parse_function_code_from_text("Function Code: 0x02 - Read Discrete Inputs") == "2"
    assert parse_function_code_from_text("Function Code: 0x04 - Read Input Registers") == "4"
    assert parse_function_code_from_text("Function Code: FC03 - Holding Registers") == "3"
    assert parse_function_code_from_text("Code Fonction: 05 - Write Single Coil") == "1"
    assert parse_function_code_from_text("FC 02 Discrete") == "2"
    assert parse_function_code_from_text("FC 16 Write Multiple") == "3"
    assert parse_function_code_from_text("Code Fonction = 4") == "4"
    assert parse_function_code_from_text("No function code in this text") == "4"


if __name__ == "__main__":
    unittest.main()
