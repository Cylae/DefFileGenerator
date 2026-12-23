"""Translate Studio settings and SunSpec API routes to validated SunSpec definitions."""

from __future__ import annotations

import os
import tempfile

from fastapi import APIRouter, File, Form, HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool
from pydantic import BaseModel, StrictInt

from DefFileGenerator.io_utils import definition_preview
from DefFileGenerator.sunspec import (
    DER_700_MODELS,
    LEGACY_INVERTER_MODELS,
    METER_MODELS,
    SunSpecGenerationResult,
    SunSpecGenerationTarget,
    SunSpecProfileGeneration,
    SunSpecTopology,
    get_sunspec_model,
)
from web.middleware import UploadRoute, _sanitize_upload_filename
from web.schemas import SunSpecEvaluateResponse, SunSpecGenerateResponse, SunSpecTargetItem


def _key(value: str) -> str:
    return value.strip().lower().replace("_", "").replace("-", "").replace(" ", "")


_PROFILES = {_key(p.value): p for p in SunSpecProfileGeneration}
_PROFILES["700"] = SunSpecProfileGeneration.DER700
_TOPOLOGIES = {
    _key(name): topology for topology in SunSpecTopology for name in (topology.value, topology.name)
}
_TOPOLOGIES.update(
    {
        "single": SunSpecTopology.SINGLE_PHASE,
        "1phase": SunSpecTopology.SINGLE_PHASE,
        "split": SunSpecTopology.SPLIT_PHASE,
        "2phase": SunSpecTopology.SPLIT_PHASE,
        "three": SunSpecTopology.THREE_PHASE,
        "3phase": SunSpecTopology.THREE_PHASE,
        "delta": SunSpecTopology.THREE_PHASE_DELTA,
        "3phasedelta": SunSpecTopology.THREE_PHASE_DELTA,
    }
)
_PREFIXES = {"inverter": "INV", "meter": "MET", "battery": "BAT", "storage": "BAT"}
_SUNSPEC_EVALUATE_ALLOWED_EXTENSIONS = frozenset(
    {".xlsx", ".xlsm", ".xltx", ".xltm", ".csv", ".json"}
)
_INVERTERS = {
    SunSpecTopology.SINGLE_PHASE: 101,
    SunSpecTopology.SPLIT_PHASE: 102,
    SunSpecTopology.THREE_PHASE: 103,
}
_METERS = {
    SunSpecTopology.SINGLE_PHASE: 201,
    SunSpecTopology.SPLIT_PHASE: 202,
    SunSpecTopology.THREE_PHASE: 203,
    SunSpecTopology.THREE_PHASE_DELTA: 204,
}


class SunSpecGenerateRequest(BaseModel):
    manufacturer: str = "Generic"
    model: str = "SunSpec"
    category: str = "Inverter"
    base_address: StrictInt = 40000
    common_model_len: StrictInt = 65
    profile: str = "DER700"
    topology: str = "ThreePhase"
    model_ids: list[StrictInt] = []
    mppt_ports: StrictInt = 0

    def target(self) -> SunSpecGenerationTarget:
        if (
            not 0 <= self.base_address <= 65535
            or not 0 <= self.mppt_ports <= 64
            or self.common_model_len not in (65, 66)
            or len(self.model_ids) > 32
        ):
            raise HTTPException(400, "Invalid SunSpec parameters.")
        prefix = _PREFIXES.get(_key(self.category))
        profile = _PROFILES.get(_key(self.profile))
        topology = _TOPOLOGIES.get(_key(self.topology))
        if not prefix or not profile or not topology:
            raise HTTPException(400, "Unknown SunSpec category, profile or topology.")

        models = self.model_ids
        if not models:
            if profile == SunSpecProfileGeneration.DER700 and prefix == "INV":
                models = [1, 701, 702]
            elif profile == SunSpecProfileGeneration.LEGACY:
                if prefix == "INV" and topology in _INVERTERS:
                    models = [1, _INVERTERS[topology]]
                elif prefix == "MET" and topology in _METERS:
                    models = [1, _METERS[topology]]
                elif prefix == "BAT" and topology == SunSpecTopology.STORAGE:
                    models = [1, 802]

        if (
            not models
            or models[0] != 1
            or len(set(models)) != len(models)
            or any(get_sunspec_model(mid) is None for mid in models)
        ):
            raise HTTPException(
                400, "Provide unique supported SunSpec models starting with Model 1."
            )
        der = profile == SunSpecProfileGeneration.DER700
        if any((mid in DER_700_MODELS) != der for mid in models[1:]):
            raise HTTPException(400, "Conflicting SunSpec profile and models.")
        for mid in models:
            if (
                (
                    mid in LEGACY_INVERTER_MODELS
                    and (prefix != "INV" or _INVERTERS.get(topology) != mid)
                )
                or (mid in METER_MODELS and (prefix != "MET" or _METERS.get(topology) != mid))
                or (mid == 802 and prefix != "BAT")
                or (mid in DER_700_MODELS and prefix != "INV")
            ):
                raise HTTPException(400, "Conflicting SunSpec category, topology or models.")

        return SunSpecGenerationTarget(
            prefix=prefix,
            manufacturer=self.manufacturer,
            model_name=self.model,
            profile=profile,
            topology=topology,
            model_ids=models,
            base_address=self.base_address,
            common_model_length=self.common_model_len,
            repeating_counts={
                mid: self.mppt_ports for mid in models if mid in (160, 714) and self.mppt_ports
            },
        )


def _read_sunspec_output(result: SunSpecGenerationResult) -> str:
    if not result.is_valid or not result.output_path.is_file():
        raise HTTPException(400, "SunSpec generation produced no valid output.")
    with result.output_path.open(encoding="utf-8-sig", newline="") as stream:
        return stream.read()


router = APIRouter(route_class=UploadRoute)


@router.post("/api/sunspec/evaluate", response_model=SunSpecEvaluateResponse)
async def sunspec_evaluate(
    file: UploadFile | None = File(None),
    query: str = Form(""),
    mode: str = Form("auto"),
    manufacturer: str = Form(""),
    model: str = Form(""),
    category: str = Form("Inverter"),
    base_address: int = Form(40000),
    mppt_ports: int = Form(0),
) -> SunSpecEvaluateResponse:
    """Evaluates whether an equipment or documentation qualifies for SunSpec generation."""
    from DefFileGenerator.sunspec import SunSpecCliMode, SunSpecRelevanceEvaluator
    from web.services.library_cache import _save_upload, _upload_workspace

    evaluator = SunSpecRelevanceEvaluator()
    input_path = None
    raw_text = query.strip() if query.strip() else None

    try:
        mode_enum = SunSpecCliMode(mode.lower())
    except ValueError:
        raise HTTPException(400, "Invalid SunSpec mode.") from None
    if not (0 <= base_address <= 65535):
        raise HTTPException(status_code=400, detail="base_address must be between 0 and 65535.")
    if not (0 <= mppt_ports <= 64):
        raise HTTPException(status_code=400, detail="mppt_ports must be between 0 and 64.")

    async with _upload_workspace() as temp_dir:
        if file and file.filename:
            safe_name = _sanitize_upload_filename(file.filename)
            if os.path.splitext(safe_name)[1].lower() not in _SUNSPEC_EVALUATE_ALLOWED_EXTENSIONS:
                raise HTTPException(
                    status_code=400,
                    detail="Unsupported file extension for SunSpec evaluation.",
                )
            input_path = os.path.join(temp_dir, safe_name)
            await _save_upload(file, input_path)

        decision = await run_in_threadpool(
            evaluator.evaluate,
            source_path=input_path,
            raw_text=raw_text,
            cli_mode=mode_enum,
            manufacturer=manufacturer or None,
            model=model or None,
            category=category or None,
            forced_base_address=base_address,
            forced_ports=mppt_ports if mppt_ports > 0 else None,
        )

        target_items = [
            SunSpecTargetItem(
                prefix=t.prefix,
                manufacturer=t.manufacturer,
                model_name=t.model_name,
                profile=t.profile.value,
                topology=t.topology.value,
                model_ids=t.model_ids,
                base_address=t.base_address,
                common_model_length=t.common_model_length,
                functional_scope=t.functional_scope,
                filename=t.output_filename or t.get_default_filename(),
            )
            for t in decision.targets
        ]

        return SunSpecEvaluateResponse(
            success=True,
            should_generate=decision.should_generate,
            is_skipped=decision.is_skipped,
            is_forced=decision.is_forced,
            reason=decision.reason,
            detected_models=decision.detected_models,
            detected_profiles=[p.value for p in decision.detected_profiles],
            targets=target_items,
        )


@router.post("/api/sunspec/generate", response_model=SunSpecGenerateResponse)
def sunspec_generate(payload: SunSpecGenerateRequest) -> SunSpecGenerateResponse:
    """Generates a certified 5-Pillars WebdynSunPM definition from SunSpec models."""
    from DefFileGenerator.sunspec import SunSpecDefinitionGenerator

    target = payload.target()
    with tempfile.TemporaryDirectory() as temp_dir:
        generator = SunSpecDefinitionGenerator()
        try:
            result = generator.generate(target, output_dir=temp_dir, force_overwrite=True)
            csv_content = _read_sunspec_output(result)
        except (ValueError, OSError):
            raise HTTPException(400, "SunSpec generation failed.") from None

        preview_rows = definition_preview(csv_content, limit=500)

        return SunSpecGenerateResponse(
            success=True,
            filename=result.output_path.name,
            register_count=result.register_count,
            is_valid=result.is_valid,
            issues=result.issues,
            csv_content=csv_content,
            preview=preview_rows,
        )


__all__ = [
    "SunSpecGenerateRequest",
    "_read_sunspec_output",
    "router",
    "sunspec_evaluate",
    "sunspec_generate",
]
