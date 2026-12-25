"""Base contracts and registry for multi-target IR v3 lowering backends."""

from __future__ import annotations

import re
from collections.abc import Iterable
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any, Protocol, runtime_checkable

from DefFileGenerator.core.ir import IRModel

_SAFE_STEM_RE = re.compile(r"[^A-Za-z0-9._-]+")


def safe_filename_stem(ir: IRModel, override: str | None = None) -> str:
    """Build a deterministic, traversal-safe filename stem from an IRModel."""
    if override:
        raw = Path(override).name
        if "." in raw:
            raw = Path(raw).stem
    else:
        raw = f"{ir.manufacturer}_{ir.model}"
    cleaned = _SAFE_STEM_RE.sub("_", raw).strip("._")
    return cleaned or "definition"


@dataclass(frozen=True)
class BackendArtifact:
    """A single output file produced by an export backend."""

    filename: str
    content: str | bytes
    media_type: str
    encoding: str = "utf-8"
    description: str = ""

    def as_bytes(self) -> bytes:
        if isinstance(self.content, bytes):
            return self.content
        return self.content.encode(self.encoding)

    def as_text(self) -> str:
        if isinstance(self.content, str):
            return self.content
        return self.content.decode(self.encoding)


@dataclass
class BackendResult:
    """Result returned by lowering an IRModel through one backend."""

    target: str
    success: bool
    artifacts: list[BackendArtifact] = field(default_factory=list)
    diagnostics: list[dict[str, Any]] = field(default_factory=list)
    metadata: dict[str, Any] = field(default_factory=dict)

    @property
    def primary_artifact(self) -> BackendArtifact | None:
        return self.artifacts[0] if self.artifacts else None

    @property
    def primary_text(self) -> str:
        art = self.primary_artifact
        if art is None:
            return ""
        return art.as_text()

    @property
    def primary_bytes(self) -> bytes:
        art = self.primary_artifact
        if art is None:
            return b""
        return art.as_bytes()


@dataclass
class BackendContext:
    """Optional shared lowering context (precompiled CSV/INI, scorecard, connection hints)."""

    csv_content: str | None = None
    ini_content: str | None = None
    ini_stats: dict[str, Any] | None = None
    scorecard: Any | None = None
    ini_optimize: bool = True
    ini_max_gap: int = 4
    ini_max_read_regs: int = 64
    ini_split_64bit: bool = True
    unit_id: int = 1
    host: str = "192.168.1.100"
    port: int = 502
    include_pdf: bool = False
    filename_stem: str | None = None


@runtime_checkable
class ExportBackend(Protocol):
    """Protocol implemented by every IR v3 lowering backend."""

    name: str
    aliases: tuple[str, ...]

    def export(self, ir: IRModel, context: BackendContext | None = None) -> BackendResult:
        """Lower *ir* into one or more target artifacts."""
        ...


class BackendRegistry:
    """Registry mapping canonical backend names and aliases to ExportBackend instances."""

    def __init__(self) -> None:
        self._backends: dict[str, ExportBackend] = {}
        self._aliases: dict[str, str] = {}

    def register(self, backend: ExportBackend) -> None:
        key = backend.name.strip().lower()
        if not key:
            raise ValueError("Backend name must not be empty")
        self._backends[key] = backend
        self._aliases[key] = key
        for alias in backend.aliases:
            ak = alias.strip().lower()
            if ak:
                self._aliases[ak] = key

    def resolve_name(self, target: str) -> str:
        norm = target.strip().lower().replace("-", "_")
        if norm not in self._aliases:
            supported = ", ".join(sorted(self._backends))
            raise ValueError(f"Unknown export target {target!r}. Supported: {supported}")
        return self._aliases[norm]

    def is_supported(self, target: str) -> bool:
        norm = target.strip().lower().replace("-", "_")
        return norm in self._aliases

    def get(self, target: str) -> ExportBackend:
        canonical = self.resolve_name(target)
        return self._backends[canonical]

    def list_targets(self) -> tuple[str, ...]:
        return tuple(sorted(self._backends.keys()))

    def export(
        self,
        ir: IRModel,
        target: str,
        *,
        context: BackendContext | None = None,
    ) -> BackendResult:
        backend = self.get(target)
        return backend.export(ir, context=context)

    def export_many(
        self,
        ir: IRModel,
        targets: Iterable[str],
        *,
        context: BackendContext | None = None,
    ) -> dict[str, BackendResult]:
        results: dict[str, BackendResult] = {}
        for target in targets:
            canonical = self.resolve_name(target)
            if canonical in results:
                continue
            results[canonical] = self._backends[canonical].export(ir, context=context)
        return results

    @classmethod
    def default(cls) -> BackendRegistry:
        """Return a BackendRegistry preloaded with all 8 standard lowering backends."""
        from DefFileGenerator.core.backends.commissioning_bundle import (
            CommissioningBundleBackend,
        )
        from DefFileGenerator.core.backends.home_assistant import HomeAssistantBackend
        from DefFileGenerator.core.backends.ir_json import IRJsonBackend
        from DefFileGenerator.core.backends.mbpoll import MbpollBackend
        from DefFileGenerator.core.backends.sunspec_json import SunSpecJsonBackend
        from DefFileGenerator.core.backends.telegraf import TelegrafBackend
        from DefFileGenerator.core.backends.webdyn_classic import WebdynClassicBackend
        from DefFileGenerator.core.backends.webdyn_sunpm import WebdynSunPMBackend

        registry = cls()
        for backend in (
            WebdynSunPMBackend(),
            WebdynClassicBackend(),
            SunSpecJsonBackend(),
            CommissioningBundleBackend(),
            MbpollBackend(),
            HomeAssistantBackend(),
            TelegrafBackend(),
            IRJsonBackend(),
        ):
            registry.register(backend)
        return registry


__all__ = [
    "BackendArtifact",
    "BackendContext",
    "BackendRegistry",
    "BackendResult",
    "ExportBackend",
    "safe_filename_stem",
]
