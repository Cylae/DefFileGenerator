"""Unit and boundary tests for SunSpec PICS parser (DefFileGenerator.sunspec.pics_parser)."""

from __future__ import annotations

import builtins
import json
from pathlib import Path
from typing import Any

import openpyxl
import pytest

from DefFileGenerator.sunspec.constants import (
    BASE_ADDRESS_0,
    BASE_ADDRESS_1,
    COMMON_MODEL_LEN_ALIGNED,
    SUNS_MAGIC_HEX,
    SUNS_MAGIC_STR,
)
from DefFileGenerator.sunspec.pics_parser import PICSDocument, PICSModel, PICSParser, PICSPoint


def _build_pics_workbook(
    path: Path,
    *,
    info_sheet: tuple[str, list[list[Any]]] | None = None,
    sheets: dict[str, list[list[Any]]] | None = None,
) -> Path:
    wb = openpyxl.Workbook()
    default_ws = wb.active
    assert default_ws is not None

    if info_sheet is not None:
        name, rows = info_sheet
        default_ws.title = name
        for r in rows:
            default_ws.append(r)
    else:
        default_ws.title = "Notes"
        default_ws.append(["Informational"])

    if sheets:
        for sname, srows in sheets.items():
            ws = wb.create_sheet(sname)
            for r in srows:
                ws.append(r)

    wb.save(path)
    wb.close()
    return path


class TestPICSDocumentProperties:
    """Tests for PICSDocument and PICSModel helper properties."""

    def test_document_model_family_flags(self) -> None:
        doc = PICSDocument(
            models={
                1: PICSModel(
                    model_id=1,
                    address=40002,
                    length=65,
                    points={
                        "Mn": PICSPoint(offset=0, address=40004, symbol="Mn", is_supported=True),
                        "Opt": PICSPoint(offset=1, address=40005, symbol="Opt", is_supported=False),
                    },
                ),
                103: PICSModel(model_id=103, address=40069, length=50),
                203: PICSModel(model_id=203, address=40121, length=105),
                701: PICSModel(model_id=701, address=40228, length=153),
                802: PICSModel(model_id=802, address=40383, length=62),
            }
        )
        assert doc.has_models is True
        assert doc.model_ids == [1, 103, 203, 701, 802]
        assert doc.has_legacy_inverter is True
        assert doc.has_meter is True
        assert doc.has_der700 is True
        assert doc.has_storage is True
        assert doc.models[1].supported_points_count == 1


class TestPICSParserExcel:
    """Tests for Excel PICS workbook parsing across templates and edge cases."""

    def test_missing_and_unsupported_extensions(self, tmp_path: Path) -> None:
        parser = PICSParser()
        missing = parser.parse_file(tmp_path / "does_not_exist.xlsx")
        assert missing.has_models is False

        txt = tmp_path / "notes.txt"
        txt.write_text("hello", encoding="utf-8")
        res = parser.parse_file(txt)
        assert res.has_models is False

    def test_full_workbook_metadata_models_sf_and_repeating(self, tmp_path: Path) -> None:
        xlsx = _build_pics_workbook(
            tmp_path / "inverter_pics.xlsx",
            info_sheet=(
                "Certification Info",
                [
                    [],
                    ["SingleCol"],
                    ["", "Ignored"],
                    ["Manufacturer", "Fronius"],
                    ["Product Name", "Symo GEN24"],
                    ["Device Category", "Battery Storage"],
                ],
            ),
            sheets={
                "Model 1": [
                    ["Address", "Point", "Label", "Type", "Value", "Units", "SF", "R/W"],
                    [40002, "ID", "Model ID", "uint16", 1, "", "", "R"],
                    [40003, "L", "Model Length", "uint16", 66, "", "", "R"],
                    [40004, "Mn", "Manufacturer", "string", "Fronius", "", "", "R"],
                    [40020, "Md", "Model", "string", "N/A", "", "", "R"],
                ],
                "160": [
                    ["Register", "Name", "Label", "Type", "Value", "Units", "Scale", "Access"],
                    [40070, "ID", "", "uint16", 160, "", "", "R"],
                    [40071, "L", "", "uint16", 48, "", "", "R"],
                    [40072, "DCA_SF", "DC Current SF", "sunssf", -2, "", "", "R"],
                    [40073, "DCV_SF", "DC Voltage SF", "sunssf", "-1", "", "", "R"],
                    [40074, "Bad_SF", "Bad SF", "sunssf", "not_int", "", "", "R"],
                    [40080, "module.1.DCA", "String 1 Current", "uint16", 120, "A", "DCA_SF", "R"],
                    [
                        40100,
                        "module.2.DCA",
                        "String 2 Current",
                        "uint16",
                        "unimplemented",
                        "A",
                        "DCA_SF",
                        "R",
                    ],
                ],
                "714": [
                    # Positional fallback (no recognized header row)
                    [None, None, None, None],
                    [40200, "ID", "", 714],
                    [40201, "L", "", 40],
                    [40202, "Prt", "", "N/A"],
                    [40210, "DCV", "", 700],
                ],
                "NotAModelSheet": [["Address", "Point"], [1, "Foo"]],
            },
        )

        doc = PICSParser().parse_file(xlsx)
        assert doc.manufacturer == "Fronius"
        assert doc.model_name == "Symo GEN24"
        assert doc.category == "Battery"
        assert doc.base_address == BASE_ADDRESS_0
        assert doc.has_suns_marker is True
        assert doc.common_model_length == COMMON_MODEL_LEN_ALIGNED
        assert doc.model_ids == [1, 160, 714]

        assert doc.fixed_scale_factors[(160, "DCA_SF")] == -2
        assert doc.fixed_scale_factors[(160, "DCV_SF")] == -1
        assert (160, "Bad_SF") not in doc.fixed_scale_factors
        assert (160, "module.2.DCA") in doc.unimplemented_points
        assert doc.repeating_counts[160] == 2
        assert doc.repeating_counts[714] == 2  # (40 - 8) // 16

    def test_base_address_40003_and_30002_and_mn_md_fallback(self, tmp_path: Path) -> None:
        xlsx_40003 = _build_pics_workbook(
            tmp_path / "base1.xlsx",
            info_sheet=("Summary", [["Category", "Smart Meter"]]),
            sheets={
                "1": [
                    ["Address", "Symbol", "Value"],
                    [40003, "ID", 1],
                    [40004, "L", 65],
                    [40005, "Mn", "GoodWe"],
                    [40021, "Md", "GW50K"],
                ],
                "Model 160": [
                    # No ID row -> infer start address from first point minus 2
                    ["Address", "Symbol", "Value"],
                    [40072, "L", 48],
                    [40073, "DCA_SF", -1],
                ],
            },
        )
        doc1 = PICSParser().parse_file(xlsx_40003)
        assert doc1.base_address == BASE_ADDRESS_1
        assert doc1.category == "Meter"
        assert doc1.manufacturer == "GoodWe"
        assert doc1.model_name == "GW50K"
        assert doc1.repeating_counts[160] == 2  # (48 - 8) // 20
        assert doc1.models[160].address == 40071

        xlsx_30002 = _build_pics_workbook(
            tmp_path / "base30000.xlsx",
            sheets={
                "1": [
                    ["Address", "Symbol", "Value"],
                    [30002, "ID", 1],
                    [30003, "L", "bad_len"],
                    [30004, "Mn", "N/A"],
                    [30020, "Md", "FallbackModel"],
                    ["bad_addr", "", None],
                    [None, None, None],
                ]
            },
        )
        doc2 = PICSParser().parse_file(xlsx_30002)
        assert doc2.base_address == 30000
        assert doc2.models[1].length == 0
        assert doc2.manufacturer == ""
        assert doc2.model_name == "FallbackModel"

    def test_corrupt_workbook_and_missing_openpyxl(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        bad_xlsx = tmp_path / "corrupt.xlsx"
        bad_xlsx.write_bytes(b"not a zip archive")
        doc = PICSParser().parse_file(bad_xlsx)
        assert doc.has_models is False

        real_import = builtins.__import__

        def _fake_import(name: str, *args: Any, **kwargs: Any) -> Any:
            if name == "openpyxl":
                raise ImportError("no openpyxl")
            return real_import(name, *args, **kwargs)

        monkeypatch.setattr(builtins, "__import__", _fake_import)
        doc_no_xl = PICSParser().parse_file(bad_xlsx)
        assert doc_no_xl.has_models is False


class TestPICSParserCsvAndJson:
    """Tests for CSV and JSON PICS parsing."""

    def test_parse_csv_markers_and_errors(
        self, tmp_path: Path, monkeypatch: pytest.MonkeyPatch
    ) -> None:
        csv_suns = tmp_path / "suns.csv"
        csv_suns.write_text(f"40000;{SUNS_MAGIC_STR};Header\n", encoding="utf-8")
        assert PICSParser().parse_file(csv_suns).has_suns_marker is True

        csv_hex = tmp_path / "hex.csv"
        csv_hex.write_text(f"40000;{SUNS_MAGIC_HEX};Header\n", encoding="utf-8")
        assert PICSParser().parse_file(csv_hex).has_suns_marker is True

        csv_plain = tmp_path / "plain.csv"
        csv_plain.write_text("40001;Mn;Vendor\n", encoding="utf-8")
        assert PICSParser().parse_file(csv_plain).has_suns_marker is False

        def _raise_open(*_args: Any, **_kwargs: Any) -> Any:
            raise OSError("unreadable")

        monkeypatch.setattr(builtins, "open", _raise_open)
        assert PICSParser().parse_file(csv_plain).has_suns_marker is False

    def test_parse_json_valid_and_invalid(self, tmp_path: Path) -> None:
        json_ok = tmp_path / "pics.json"
        json_ok.write_text(
            json.dumps(
                {
                    "manufacturer": "SMA",
                    "model": "STP 50-40",
                    "models": [
                        {"id": 1, "address": 40002, "length": 65},
                        {"id": 103, "address": 40069, "length": 50},
                        "ignored_entry",
                    ],
                }
            ),
            encoding="utf-8",
        )
        doc = PICSParser().parse_file(json_ok)
        assert doc.manufacturer == "SMA"
        assert doc.model_name == "STP 50-40"
        assert doc.model_ids == [1, 103]
        assert doc.models[103].length == 50

        json_list = tmp_path / "list.json"
        json_list.write_text("[1, 2, 3]", encoding="utf-8")
        assert PICSParser().parse_file(json_list).has_models is False

        json_bad = tmp_path / "bad.json"
        json_bad.write_text("{not valid json", encoding="utf-8")
        assert PICSParser().parse_file(json_bad).has_models is False


class TestSunSpecAddressAndPICSAnchoring:
    """Regression tests for read_fc selection, pseudo-PICS address=0, and PICS anchoring."""

    @pytest.mark.parametrize(
        ("base_addr", "expected_fc"),
        [(0, "3"), (40000, "3"), (40001, "3"), (50000, "3"), (30000, "4"), (39999, "4")],
    )
    def test_read_fc_by_base_address(self, base_addr: int, expected_fc: str) -> None:
        from DefFileGenerator.sunspec.constants import SunSpecProfileGeneration, SunSpecTopology
        from DefFileGenerator.sunspec.evaluator import SunSpecGenerationTarget
        from DefFileGenerator.sunspec.generator import SunSpecDefinitionGenerator

        target = SunSpecGenerationTarget(
            prefix="INV",
            manufacturer="TestMfg",
            model_name="ModelA",
            profile=SunSpecProfileGeneration.LEGACY,
            topology=SunSpecTopology.THREE_PHASE,
            model_ids=[1, 103],
            base_address=base_addr,
        )
        rows, _ = SunSpecDefinitionGenerator()._compile_rows(target, pics_doc=None)
        assert rows
        assert all(row[1] == expected_fc for row in rows)

    def test_plan_targets_from_models_uses_zero_pseudo_address(self) -> None:
        from DefFileGenerator.sunspec.evaluator import SunSpecRelevanceEvaluator
        from DefFileGenerator.sunspec.generator import SunSpecDefinitionGenerator

        decision = SunSpecRelevanceEvaluator()._plan_targets_from_models(
            models=[1, 103],
            source_path=None,
            manufacturer="Vendor",
            model="M1",
            category="Inverter",
            forced_base_address=50000,
            forced_ports=None,
        )
        assert decision.pics_doc is not None
        assert decision.pics_doc.models[1].address == 0
        assert decision.pics_doc.models[103].address == 0
        rows, _ = SunSpecDefinitionGenerator()._compile_rows(decision.targets[0], decision.pics_doc)
        m1_id = next(r for r in rows if "Model 1 ID" in r[5])
        m103_id = next(r for r in rows if "Model 103 ID" in r[5])
        assert m1_id[2] == "50002"
        assert m103_id[2] == "50069"

    def test_compile_rows_anchors_pics_addresses_and_chains_unanchored_successors(self) -> None:
        from DefFileGenerator.sunspec.constants import SunSpecProfileGeneration, SunSpecTopology
        from DefFileGenerator.sunspec.evaluator import SunSpecGenerationTarget
        from DefFileGenerator.sunspec.generator import SunSpecDefinitionGenerator

        pics = PICSDocument(
            base_address=40000,
            models={
                1: PICSModel(model_id=1, address=40002, length=65),
                103: PICSModel(model_id=103, address=40100, length=52),
                # Model 120 omitted -> unanchored successor should chain using 40100 + 2 + 52 = 40154
            },
        )
        target = SunSpecGenerationTarget(
            prefix="INV",
            manufacturer="Vendor",
            model_name="M2",
            profile=SunSpecProfileGeneration.LEGACY,
            topology=SunSpecTopology.THREE_PHASE,
            model_ids=[1, 103, 120],
            base_address=40001,  # +1 offset relative to pics.base_address
        )
        rows, _ = SunSpecDefinitionGenerator()._compile_rows(target, pics_doc=pics)
        m1_id = next(r for r in rows if "Model 1 ID" in r[5])
        m103_id = next(r for r in rows if "Model 103 ID" in r[5])
        m120_id = next(r for r in rows if "Model 120 ID" in r[5])
        assert m1_id[2] == "40003"
        assert m103_id[2] == "40101"
        assert m120_id[2] == "40155"

    def test_compile_rows_ignores_duplicate_model1_address_on_secondary_model(self) -> None:
        from DefFileGenerator.sunspec.constants import SunSpecProfileGeneration, SunSpecTopology
        from DefFileGenerator.sunspec.evaluator import SunSpecGenerationTarget
        from DefFileGenerator.sunspec.generator import SunSpecDefinitionGenerator

        pics = PICSDocument(
            base_address=40000,
            models={
                1: PICSModel(model_id=1, address=40002, length=65),
                103: PICSModel(model_id=103, address=40002, length=50),
            },
        )
        target = SunSpecGenerationTarget(
            prefix="INV",
            manufacturer="Vendor",
            model_name="M3",
            profile=SunSpecProfileGeneration.LEGACY,
            topology=SunSpecTopology.THREE_PHASE,
            model_ids=[1, 103],
            base_address=40000,
        )
        rows, _ = SunSpecDefinitionGenerator()._compile_rows(target, pics_doc=pics)
        m103_id = next(r for r in rows if "Model 103 ID" in r[5])
        assert m103_id[2] == "40069"
