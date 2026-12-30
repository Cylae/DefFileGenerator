"""Lower IR models to WebdynSunPM 11-column rows."""

from __future__ import annotations

from DefFileGenerator.core.ir_models import IRModel
from DefFileGenerator.core.sanitization import (
    calculate_coefficients,
)


def ir_to_webdyn_rows(ir_model: IRModel) -> list[dict[str, str]]:
    """Lower an IRModel into 11-column WebdynSunPM row dictionaries."""
    out: list[dict[str, str]] = []
    for reg in ir_model.registers:
        coef_a, coef_b = calculate_coefficients(
            repr(reg.factor), repr(reg.offset), "0", reject_invalid=True
        )
        out.append(
            {
                "Info1": str(reg.read_fc),
                "Info2": reg.webdyn_address(),
                "Info3": reg.webdyn_type(),
                "Info4": reg.info4,
                "Name": reg.name,
                "Tag": reg.tag,
                "CoefA": coef_a,
                "CoefB": coef_b,
                "Unit": reg.unit,
                "Action": reg.webdyn_action,
            }
        )
    return out
