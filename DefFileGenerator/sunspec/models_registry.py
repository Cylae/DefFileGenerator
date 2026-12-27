"""
Official SunSpec Alliance Information Models Registry.

Provides typed definitions of official SunSpec models, register offsets,
primitive types, register counts, units, scale factor associations,
and canonical SunPM telemetry tags.

References:
- SunSpec Inverter Models: 1, 101, 102, 103, 120, 121, 122, 123, 124, 126, 160
- SunSpec Meter Models: 201, 202, 203, 204
- SunSpec DER 700 Series: 701, 702, 704, 714
- SunSpec Storage Models: 802
"""

from __future__ import annotations

import importlib.resources
import json
from dataclasses import dataclass, field


@dataclass(frozen=True)
class SunSpecPoint:
    """Represents a single data point in a SunSpec model."""

    offset: int  # Offset in 16-bit registers from the start of model payload (after ID and L)
    symbol: str  # SunSpec symbol (e.g. "A", "W", "A_SF", "Hz")
    data_type: str  # SunSpec type (uint16, int16, uint32, int32, uint64, float32, string, sunssf, bitfield16, bitfield32, enum16, pad)
    register_count: int  # Word count (1 for 16-bit, 2 for 32-bit, 4 for 64-bit, 8/16 for strings)
    scale_factor_point: str | None = None  # Symbol of referenced sunssf point (e.g. "A_SF")
    unit: str = ""  # Engineering unit (A, V, W, Hz, degC, Wh, %, etc.)
    access: str = "R"  # "R" (read-only) or "RW" (read-write)
    action_code: str = "4"  # 4: Measurement, 3: Param, 1: Alarm, 2: Event
    sunpm_tag: str | None = None  # Canonical Webdyn SunPM tag
    description: str = ""  # Human-readable variable label

    @property
    def is_pad(self) -> bool:
        return self.data_type.lower() == "pad" or self.symbol.lower().endswith("pad")

    @property
    def is_scale_factor(self) -> bool:
        return self.data_type.lower() == "sunssf" or self.symbol.endswith("_SF")


@dataclass
class SunSpecModelDef:
    """Represents an official SunSpec model definition."""

    model_id: int
    name: str
    description: str
    standard_length: int
    points: list[SunSpecPoint]
    is_variable_length: bool = False
    repeating_block_length: int = 0
    repeating_points_template: list[SunSpecPoint] = field(default_factory=list)

    def get_points(self, num_repeats: int = 0, l_common: int = 65) -> list[SunSpecPoint]:
        """
        Returns the resolved list of points for this model.
        For variable models (e.g. 160 or 714), expands repeating blocks.
        For Common Model 1, adjusts points based on actual length L (65 vs 66).
        """
        result = list(self.points)

        # Handle Common Model 1 trailing pad register when L=66
        if self.model_id == 1 and l_common == 66:
            # Add pad register at offset 65 if not already present
            if not any(p.symbol == "Pad" for p in result):
                result.append(
                    SunSpecPoint(
                        offset=65,
                        symbol="Pad",
                        data_type="pad",
                        register_count=1,
                        description="SunSpec Common Model 64-bit Alignment Pad",
                    )
                )

        if self.is_variable_length and num_repeats > 0 and self.repeating_points_template:
            base_offset = self.standard_length
            for r in range(1, num_repeats + 1):
                block_offset = base_offset + (r - 1) * self.repeating_block_length
                for pt in self.repeating_points_template:
                    tag = pt.sunpm_tag
                    if tag and "{i}" in tag:
                        tag = tag.format(i=r)
                    elif (
                        tag
                        and not tag.endswith(f"_{r}")
                        and tag not in ("MANUFACTURER", "MODEL", "SERIAL")
                    ):
                        tag = f"{tag}_{r}"

                    desc = pt.description
                    if "{i}" in desc:
                        desc = desc.format(i=r)
                    else:
                        desc = f"{desc} #{r}"

                    expanded_pt = SunSpecPoint(
                        offset=block_offset + pt.offset,
                        symbol=pt.symbol.format(i=r) if "{i}" in pt.symbol else f"{pt.symbol}_{r}",
                        data_type=pt.data_type,
                        register_count=pt.register_count,
                        scale_factor_point=pt.scale_factor_point,
                        unit=pt.unit,
                        access=pt.access,
                        action_code=pt.action_code,
                        sunpm_tag=tag,
                        description=desc,
                    )
                    result.append(expanded_pt)

        return result


_RAW_DATA = json.loads(
    importlib.resources.files(__package__ or "DefFileGenerator.sunspec")
    .joinpath("data/models.json")
    .read_text(encoding="utf-8")
)

_POINT_CONSTANTS: dict[str, list[SunSpecPoint]] = {
    name: [SunSpecPoint(**pt) for pt in pts] for name, pts in _RAW_DATA["point_constants"].items()
}

for _const_name, _const_pts in _POINT_CONSTANTS.items():
    globals()[_const_name] = _const_pts

MODEL_1_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_1_POINTS"]
MODEL_101_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_101_POINTS"]
MODEL_102_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_102_POINTS"]
MODEL_103_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_103_POINTS"]
MODEL_120_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_120_POINTS"]
MODEL_123_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_123_POINTS"]
MODEL_124_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_124_POINTS"]
MODEL_160_HEADER_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_160_HEADER_POINTS"]
MODEL_160_REPEATING_TEMPLATE: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_160_REPEATING_TEMPLATE"]
MODEL_201_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_201_POINTS"]
MODEL_202_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_202_POINTS"]
MODEL_203_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_203_POINTS"]
MODEL_204_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_204_POINTS"]
MODEL_701_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_701_POINTS"]
MODEL_702_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_702_POINTS"]
MODEL_704_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_704_POINTS"]
MODEL_714_HEADER_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_714_HEADER_POINTS"]
MODEL_714_REPEATING_TEMPLATE: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_714_REPEATING_TEMPLATE"]
MODEL_802_POINTS: list[SunSpecPoint] = _POINT_CONSTANTS["MODEL_802_POINTS"]

SUNSPEC_MODELS_REGISTRY: dict[int, SunSpecModelDef] = {}
for _mid_str, _m in _RAW_DATA["models"].items():
    _pts = (
        _POINT_CONSTANTS[_m["points_ref"]]
        if _m["points_ref"] is not None
        else [SunSpecPoint(**pt) for pt in (_m["points"] or [])]
    )
    _rep = (
        _POINT_CONSTANTS[_m["repeating_ref"]]
        if _m["repeating_ref"] is not None
        else [SunSpecPoint(**pt) for pt in (_m["repeating_points_template"] or [])]
    )
    SUNSPEC_MODELS_REGISTRY[int(_mid_str)] = SunSpecModelDef(
        model_id=_m["model_id"],
        name=_m["name"],
        description=_m["description"],
        standard_length=_m["standard_length"],
        points=_pts,
        is_variable_length=_m["is_variable_length"],
        repeating_block_length=_m["repeating_block_length"],
        repeating_points_template=_rep,
    )


def get_sunspec_model(model_id: int) -> SunSpecModelDef | None:
    """Return the SunSpecModelDef for the given model ID, or None if unsupported."""
    return SUNSPEC_MODELS_REGISTRY.get(model_id)


def list_supported_models() -> list[int]:
    """Return sorted list of all supported SunSpec model IDs."""
    return sorted(SUNSPEC_MODELS_REGISTRY.keys())


SUNSPEC_MODELS = SUNSPEC_MODELS_REGISTRY
