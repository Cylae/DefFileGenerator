"""Core install must not require Pillow; wiring PNG path fails closed without [imaging]."""

from __future__ import annotations

import builtins
from pathlib import Path

import pytest


def test_wiring_module_imports_without_pillow_loaded() -> None:
    import DefFileGenerator.wiring_illustrations as wi

    # Importing the module must not require Pillow at import time.
    assert wi.safe_name(Path("Acme/Range/WebdynSunPM/INV_x.csv")).endswith(".png")


def test_require_imaging_raises_when_pillow_missing(monkeypatch: pytest.MonkeyPatch) -> None:
    import DefFileGenerator.wiring_illustrations as wi

    monkeypatch.setattr(wi, "Image", None)
    monkeypatch.setattr(wi, "ImageDraw", None)
    monkeypatch.setattr(wi, "ImageFont", None)
    monkeypatch.setattr(wi, "PngInfo", None)

    real_import = builtins.__import__

    def _block_pil(name: str, *args: object, **kwargs: object):  # type: ignore[no-untyped-def]
        if name == "PIL" or name.startswith("PIL."):
            raise ImportError("simulated missing Pillow")
        return real_import(name, *args, **kwargs)

    monkeypatch.setattr(builtins, "__import__", _block_pil)
    with pytest.raises(RuntimeError, match=r"\[imaging\]"):
        wi._require_imaging()
