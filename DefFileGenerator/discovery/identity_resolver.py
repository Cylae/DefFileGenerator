"""
Equipment Identity Resolver for Autonomous Modbus Discovery.
Tokenizes queries, reconciles manufacturer aliases, determines equipment category,
and flags model ambiguities requiring variant clarification.
"""

from __future__ import annotations

import json
import logging
import os
import re
from pathlib import Path

from DefFileGenerator.discovery.metadata_detector import MANUFACTURER_ALIASES
from DefFileGenerator.discovery.models import IdentityCandidate

logger = logging.getLogger(__name__)

CATEGORY_CODE_TO_NAME: dict[str, str] = {
    "COM": "Logger",
    "MET": "Meter",
    "BAT": "Battery",
    "SEN": "Sensor",
    "INV": "Inverter",
}

CATEGORY_KEYWORDS: dict[str, str] = {
    "logger": "COM",
    "ailogger": "COM",
    "ai-logger": "COM",
    "ezlogger": "COM",
    "smartlogger": "COM",
    "gateway": "COM",
    "passerelle": "COM",
    "datamanager": "COM",
    "meter": "MET",
    "compteur": "MET",
    "analyser": "MET",
    "analyseur": "MET",
    "energy meter": "MET",
    "power meter": "MET",
    "battery": "BAT",
    "bess": "BAT",
    "batterie": "BAT",
    "storage": "BAT",
    "sensor": "SEN",
    "pyranometer": "SEN",
    "pyranomètre": "SEN",
    "weather": "SEN",
    "temperature": "SEN",
    "sonde": "SEN",
    "inverter": "INV",
    "onduleur": "INV",
    "hybrid": "INV",
    "hybride": "INV",
}


_CATALOG_CACHE_LOCK = __import__("threading").Lock()
_CATALOG_CACHE: dict[str, tuple[int, int, dict[str, list[str]]]] = {}


class IdentityResolver:
    """Resolves and tokenizes equipment references into validated identity candidates."""

    def __init__(self, catalog_path: Path | str | None = None) -> None:
        self.catalog_path = (
            catalog_path
            or Path(__file__).resolve().parent.parent.parent / "production" / "CATALOG.json"
        )
        self._known_models_by_mfg: dict[str, list[str]] = {}
        self._load_catalog()

    def _load_catalog(self) -> None:
        if isinstance(self.catalog_path, (str, Path)) and os.path.exists(self.catalog_path):
            try:
                resolved = os.path.realpath(self.catalog_path)
                st = os.stat(resolved)
                with _CATALOG_CACHE_LOCK:
                    cached = _CATALOG_CACHE.get(resolved)
                    if (
                        cached is not None
                        and cached[0] == st.st_mtime_ns
                        and cached[1] == st.st_size
                    ):
                        self._known_models_by_mfg = {k: list(v) for k, v in cached[2].items()}
                        return

                with open(resolved, encoding="utf-8") as f:
                    data = json.load(f)
                items = data.get("items", []) or data.get("definitions", [])
                loaded: dict[str, list[str]] = {}
                for entry in items:
                    mfg = entry.get("manufacturer", "").strip()
                    model = entry.get("model", "").strip()
                    if mfg and model:
                        models_list = loaded.setdefault(mfg.lower(), [])
                        if model not in models_list:
                            models_list.append(model)
                with _CATALOG_CACHE_LOCK:
                    _CATALOG_CACHE[resolved] = (st.st_mtime_ns, st.st_size, loaded)
                self._known_models_by_mfg = {k: list(v) for k, v in loaded.items()}
            except Exception as exc:
                logger.warning("Failed to load catalog %s: %s", self.catalog_path, exc)

    def resolve(self, query: str) -> list[IdentityCandidate]:
        """
        Parses equipment query and returns ranked candidates.
        """
        raw_query = query.strip()
        if not raw_query:
            return []

        clean = re.sub(r"[^\w\s\-\.\/]", " ", raw_query)
        tokens = clean.split()
        if not tokens:
            return []

        # 1. Identify manufacturer
        matched_mfg: str | None = None
        lower_query = raw_query.lower()

        # Check multi-word manufacturer aliases first using word boundaries
        for alias, canon in sorted(MANUFACTURER_ALIASES.items(), key=lambda x: -len(x[0])):
            if re.search(rf"(?<![a-z0-9]){re.escape(alias)}(?![a-z0-9])", lower_query):
                matched_mfg = canon
                break

        if not matched_mfg:
            # Fallback to first token
            matched_mfg = tokens[0].capitalize()

        # 2. Extract model string by stripping manufacturer token on word/token boundaries
        model_part = raw_query
        for alias in MANUFACTURER_ALIASES:
            if MANUFACTURER_ALIASES[alias] == matched_mfg:
                pattern = re.compile(
                    rf"(?<![A-Za-z0-9]){re.escape(alias)}(?![A-Za-z0-9])",
                    re.IGNORECASE,
                )
                model_part = pattern.sub(" ", model_part)

        model_clean = re.sub(r"\s+", " ", model_part).strip(" -_:/")
        if not model_clean and len(tokens) > 1:
            model_clean = " ".join(tokens[1:])

        # 3. Check for model ambiguities against catalog
        known_models = self._known_models_by_mfg.get(matched_mfg.lower(), [])
        exact_matches = [m for m in known_models if m.lower() == model_clean.lower()]
        if exact_matches:
            matching_known = exact_matches
        else:
            matching_known = [
                m
                for m in known_models
                if model_clean.lower() in m.lower() or m.lower() in model_clean.lower()
            ]

        # Distinguish hardware revisions or variant suffixes (e.g., G2, Pro, Plus, HV)
        is_ambiguous = False
        distinguishing_factors: list[str] = []
        candidates: list[IdentityCandidate] = []

        if len(matching_known) > 1:
            is_ambiguous = True
            distinguishing_factors = matching_known[:5]

        # 4. Infer category from query keywords when present
        detected_category: str | None = None
        for kw, code in sorted(CATEGORY_KEYWORDS.items(), key=lambda item: -len(item[0])):
            if re.search(rf"(?<![a-z0-9]){re.escape(kw)}(?![a-z0-9])", lower_query):
                detected_category = CATEGORY_CODE_TO_NAME.get(code)
                break

        # Primary candidate
        candidates.append(
            IdentityCandidate(
                manufacturer=matched_mfg,
                model_family=tokens[1] if len(tokens) > 1 else model_clean,
                exact_model=model_clean or "Generic",
                category=detected_category,
                confidence_score=0.95 if not is_ambiguous else 0.70,
                is_ambiguous=is_ambiguous,
                distinguishing_factors=distinguishing_factors,
            )
        )

        return candidates
