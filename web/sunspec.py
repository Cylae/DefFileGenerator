"""Translate Studio settings to a single validated SunSpec generation target."""

from fastapi import HTTPException
from pydantic import BaseModel, StrictInt

from DefFileGenerator.sunspec import (
    DER_700_MODELS,
    LEGACY_INVERTER_MODELS,
    METER_MODELS,
    SunSpecGenerationTarget,
    SunSpecProfileGeneration,
    SunSpecTopology,
    get_sunspec_model,
)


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
