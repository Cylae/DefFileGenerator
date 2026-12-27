"""Compare the packaged DER maps against archived SunSpec models and vendor PICS."""

from __future__ import annotations

import csv
import json
from pathlib import Path

import openpyxl
import pytest

from DefFileGenerator.sunspec.constants import SunSpecProfileGeneration
from DefFileGenerator.sunspec.evaluator import SunSpecRelevanceEvaluator
from DefFileGenerator.sunspec.generator import SunSpecDefinitionGenerator
from DefFileGenerator.sunspec.models_registry import get_sunspec_model
from DefFileGenerator.sunspec.pics_parser import PICSDocument, PICSModel

SOURCES = Path(__file__).resolve().parents[1] / "sources"


@pytest.mark.parametrize("mid", [701, 702, 704, 714])
def test_der_registry_matches_archived_sunspec_words(mid: int) -> None:
    (source,) = (SOURCES / "SunSpec").glob(f"SunSpec_Model_{mid}_*.json")
    group = json.loads(source.read_bytes())["group"]
    model = get_sunspec_model(mid)
    assert model is not None
    assert [pt["name"] for pt in group["points"][:2]] == ["ID", "L"]
    expected = [(pt["name"], pt) for pt in group["points"][2:]]
    for subgroup in group.get("groups", []):
        if "count" in subgroup:
            assert subgroup["count"] == "NPrt"
            assert model.standard_length == sum(pt["size"] for _, pt in expected)
            assert model.repeating_block_length == sum(pt["size"] for pt in subgroup["points"])
            prefixes = ["Prt.1", "Prt.2"]
        else:
            prefixes = [subgroup["name"]]
        for prefix in prefixes:
            expected.extend((f"{prefix}.{pt['name']}", pt) for pt in subgroup["points"])
    offset = 0
    for actual, (symbol, pt) in zip(model.get_points(2), expected, strict=True):
        assert (actual.symbol, actual.offset) == (symbol, offset)
        assert (actual.data_type, actual.register_count) == (pt["type"], pt["size"])
        assert (actual.scale_factor_point, actual.unit) == (pt.get("sf"), pt.get("units", ""))
        assert actual.access == pt.get("access", "R")
        offset += pt["size"]
    assert offset == model.standard_length + 2 * model.repeating_block_length
    if "value" in group["points"][1]:
        assert model.standard_length == group["points"][1]["value"]


@pytest.mark.parametrize(
    ("source", "base", "frequency", "port_count", "first_current"),
    [
        ("Kaco/SUNSPEC_NX3_G2_G3_1xx_7xx.xlsx", 40000, 40435, 40629, 40655),
        ("Fronius/Argeno_Register_Map.xlsx", 40001, 41258, 42072, 42098),
    ],
)
def test_der_workbook_to_csv(
    source: str, base: int, frequency: int, port_count: int, first_current: int, tmp_path: Path
) -> None:
    decision = SunSpecRelevanceEvaluator().evaluate(source_path=SOURCES / source)
    doc = decision.pics_doc
    assert doc is not None and doc.base_address == base and doc.common_model_length == 66
    target = next(t for t in decision.targets if t.profile == SunSpecProfileGeneration.DER700)
    assert target.repeating_counts[714] == 10
    assert doc.models[714].points["NPrt"].address == port_count
    result = SunSpecDefinitionGenerator().generate(target, tmp_path, doc)
    assert result.is_valid, result.issues
    with result.output_path.open(encoding="utf-8", newline="") as stream:
        parsed = list(csv.reader(stream, delimiter=";"))[1:]
    rows = {int(row[2].split("_")[0]): row for row in parsed}
    assert len(rows) == len(parsed)
    assert rows[frequency][3] == "U32"
    assert rows[frequency][6] == "FREQ"
    assert rows[port_count][3] == "U16"
    for idx in range(1, 11):
        addr = first_current + (idx - 1) * 25
        assert doc.models[714].points[f"Prt.{idx}.DCA"].address == addr
        if base == 40000 and idx > 5:
            assert (714, f"Prt.{idx}.DCA") in doc.unimplemented_points
            assert addr not in rows
            continue
        assert rows[addr][3] == "I16"
        assert rows[addr][6] == f"I_DC_{idx}"
    if base == 40000:
        assert rows[frequency][7] == rows[first_current][7] == "0.010000"
        assert first_current + 3 not in rows  # Unimplemented Prt.1.DCWhInj
    else:
        assert 41526 in rows and 41528 not in rows  # PFWInj.PF vs PFWInjRvrt.PF
        assert 41282 not in rows  # WL1 marked 'not supported' in Notes
        assert "701.Hz_SF" in result.dynamic_scale_factors
        assert 41447 not in rows  # S_SF is explicitly unsupported.
        assert 41416 not in rows  # Its dependent ReactSusceptRtg has no usable gain.
        assert "702.S_SF" not in result.dynamic_scale_factors
        assert any("ReactSusceptRtg" in w and "S_SF" in w for w in result.warnings)
    assert not any(row[10] == "1" for row in parsed)


@pytest.mark.parametrize(("mid", "length"), [(701, 152), (702, 38), (704, 108), (714, 40)])
def test_der_conflicting_length_preserves_destination(
    mid: int, length: int, tmp_path: Path
) -> None:
    doc = PICSDocument(models={701: PICSModel(701, 40100, 153)})
    doc.models[mid] = PICSModel(mid, 40300, length)
    target = SunSpecRelevanceEvaluator().evaluate(pics_doc=doc).targets[0]
    destination = tmp_path / target.get_default_filename()
    destination.write_bytes(b"previous")
    with pytest.raises(ValueError, match="length"):
        SunSpecDefinitionGenerator().generate(target, tmp_path, doc, force_overwrite=True)
    assert destination.read_bytes() == b"previous"


def _write_der_pics(
    path: Path,
    *,
    length: object = 43,
    count: object = 1,
    factor: object = -2,
    dtype: str = "uint32",
) -> None:
    wb = openpyxl.Workbook()
    ac = wb.active
    assert ac is not None
    ac.title = "701"
    dc = wb.create_sheet("714")
    for sheet in (ac, dc):
        sheet.append(["Address", "Name", "Value", "Type"])
    ac.append([40100, "ID", 701, "uint16"])
    ac.append([40101, "L", 153, "uint16"])
    ac.append([40117, "Hz", "supported", dtype])
    ac.append([40215, "Hz_SF", factor, "sunssf"])
    dc.append([40300, "ID", 714, "uint16"])
    if length is not None:
        dc.append([40301, "L", length, "uint16"])
    dc.append([40304, "NPrt", count, "uint16"])
    wb.save(path)
    wb.close()


@pytest.mark.parametrize(
    ("field", "value", "message"),
    [
        ("count", 2, "NPrt|length"),
        ("count", "2", "NPrt|length"),
        ("count", True, "NPrt"),
        ("count", False, "NPrt"),
        ("count", 1.7, "NPrt"),
        ("count", "1.7", "NPrt"),
        ("length", 43.6, "length"),
        ("length", "43.6", "length"),
        ("length", False, "length"),
        ("factor", -2.8, "Hz_SF"),
        ("factor", "-2.8", "Hz_SF"),
        ("factor", True, "Hz_SF"),
        ("dtype", "uint16", "Hz"),
    ],
)
def test_der_pics_invalid_declarations_preserve_output(
    tmp_path: Path, field: str, value: object, message: str
) -> None:
    book = tmp_path / "device.xlsx"
    _write_der_pics(book, **{field: value})
    dest = tmp_path / "previous.csv"
    dest.write_bytes(b"previous")
    with pytest.raises(ValueError, match=message):
        decision = SunSpecRelevanceEvaluator().evaluate(source_path=book)
        target = decision.targets[0]
        target.output_filename = dest.name
        SunSpecDefinitionGenerator().generate(
            target, tmp_path, decision.pics_doc, force_overwrite=True
        )
    assert dest.read_bytes() == b"previous"


@pytest.mark.parametrize(
    ("length", "count", "expected"), [(43, 1, 1), ("43", "1", 1), (None, "3", 3), (None, 0, 0)]
)
def test_der_pics_valid_declarations(
    tmp_path: Path, length: object, count: object, expected: int
) -> None:
    book = tmp_path / "device.xlsx"
    _write_der_pics(book, length=length, count=count, factor="-2")
    decision = SunSpecRelevanceEvaluator().evaluate(source_path=book)
    result = SunSpecDefinitionGenerator().generate(decision.targets[0], tmp_path, decision.pics_doc)
    assert result.is_valid, result.issues
    assert result.applied_fixed_scale_factors["701.Hz"] == 0.01
    with result.output_path.open(encoding="utf-8", newline="") as stream:
        parsed = list(csv.reader(stream, delimiter=";"))[1:]
    assert f"SunSpec Model 714 Length (L={18 + 25 * expected})" in {r[5] for r in parsed}
    assert [r[6] for r in parsed if r[6].startswith("I_DC_")] == [
        f"I_DC_{i + 1}" for i in range(expected)
    ]


def test_der_rejects_misplaced_point_before_applying_base_override(tmp_path: Path) -> None:
    book = tmp_path / "device.xlsx"
    _write_der_pics(book)
    decision = SunSpecRelevanceEvaluator().evaluate(source_path=book)
    doc = decision.pics_doc
    assert doc is not None
    target = decision.targets[0]
    target.base_address = doc.base_address + 1
    generator = SunSpecDefinitionGenerator()
    result = generator.generate(target, tmp_path, doc)
    assert result.is_valid
    original = result.output_path.read_bytes()
    assert b";40118;U32;" in original

    doc.models[701].points["Hz"].address += 1
    with pytest.raises(ValueError, match=r"address.*701\.Hz"):
        generator.generate(target, tmp_path, doc, force_overwrite=True)
    assert result.output_path.read_bytes() == original
