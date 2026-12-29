"""Virtual Modbus Lab loopback simulator and deterministic fault-injection routes."""

from __future__ import annotations

from typing import Any

import anyio
from fastapi import APIRouter, HTTPException
from fastapi.concurrency import run_in_threadpool

from web.middleware import UploadRoute
from web.schemas import LabSimulateRequest, LabSimulateResponse
from web.services import lab as _lab_service

router = APIRouter(route_class=UploadRoute)
_LAB_SIM_LIMITER = anyio.CapacityLimiter(4)
_LAB_SIM_TIMEOUT_S = 15.0


@router.get("/api/lab/fault-modes")
async def get_lab_fault_modes() -> dict[str, Any]:
    """Return available deterministic fault-injection modes for the Virtual Modbus Lab."""
    modes = await run_in_threadpool(_lab_service.list_fault_modes)
    return {"success": True, "modes": modes}


@router.post("/api/lab/simulate", response_model=LabSimulateResponse)
async def simulate_virtual_lab(payload: LabSimulateRequest) -> LabSimulateResponse:
    """Run closed-loop VirtualModbusServer verification strictly on 127.0.0.1 loopback."""
    fault_dict = payload.fault.model_dump() if payload.fault is not None else None
    if fault_dict is not None and fault_dict.get("repeat") is None:
        fault_dict["repeat"] = 20
    try:
        with anyio.fail_after(_LAB_SIM_TIMEOUT_S):
            async with _LAB_SIM_LIMITER:
                result = await run_in_threadpool(
                    _lab_service.run_virtual_lab_simulation,
                    source=payload.source,
                    filename=payload.filename,
                    relative_path=payload.relative_path,
                    csv_content=payload.csv_content,
                    unit_id=payload.unit_id,
                    max_registers=payload.max_registers,
                    verify_ini=payload.verify_ini,
                    fault_spec=fault_dict,
                )
    except TimeoutError as exc:
        raise HTTPException(
            status_code=504,
            detail=f"Virtual Modbus Lab simulation timed out after {_LAB_SIM_TIMEOUT_S:.0f}s.",
        ) from exc
    return LabSimulateResponse(**result)


__all__ = ["get_lab_fault_modes", "router", "simulate_virtual_lab"]
