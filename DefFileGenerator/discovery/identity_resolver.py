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
import threading
from pathlib import Path
from typing import Any

from DefFileGenerator.discovery.metadata_detector import (
    MANUFACTURER_ALIASES,
    extract_revision_tokens,
    normalize_revision_token,
    strip_revision_tokens,
)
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


_CATALOG_CACHE_LOCK = threading.Lock()
_CATALOG_CACHE: dict[
    str, tuple[int, int, dict[str, list[str]], dict[str, list[dict[str, Any]]]]
] = {}


def _format_candidate_factor(entry: dict[str, Any]) -> str:
    """Builds a descriptive distinguishing factor label for an ambiguous catalog entry."""
    parts = [str(entry["model"])]
    details: list[str] = []
    if entry.get("hardware_revision"):
        details.append(f"HW {entry['hardware_revision']}")
    if entry.get("firmware_version"):
        details.append(f"FW {entry['firmware_version']}")
    if entry.get("category"):
        details.append(f"Category {entry['category']}")
    if entry.get("variant"):
        details.append(f"Variant {entry['variant']}")
    if details:
        parts.append(f"[{', '.join(details)}]")
    return " ".join(parts)


class IdentityResolver:
    """Resolves and tokenizes equipment references into validated identity candidates."""

    def __init__(self, catalog_path: Path | str | None = None) -> None:
        self.catalog_path = (
            catalog_path
            or Path(__file__).resolve().parent.parent.parent / "production" / "CATALOG.json"
        )
        self._known_models_by_mfg: dict[str, list[str]] = {}
        self._catalog_entries_by_mfg: dict[str, list[dict[str, Any]]] = {}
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
                        self._catalog_entries_by_mfg = {
                            k: [dict(e) for e in v] for k, v in cached[3].items()
                        }
                        return

                with open(resolved, encoding="utf-8") as f:
                    data = json.load(f)
                items = data.get("items", []) or data.get("definitions", [])
                loaded: dict[str, list[str]] = {}
                loaded_entries: dict[str, list[dict[str, Any]]] = {}
                seen_entry_keys: set[tuple[str, str, str, str, str]] = set()
                for entry in items:
                    mfg = str(entry.get("manufacturer", "")).strip()
                    model = str(entry.get("model", "")).strip()
                    if not (mfg and model):
                        continue
                    models_list = loaded.setdefault(mfg.lower(), [])
                    if model not in models_list:
                        models_list.append(model)

                    inferred_hw, inferred_fw = extract_revision_tokens(
                        model, allow_underscore_version=True
                    )
                    raw_hw = (
                        entry.get("hardware_revision")
                        or (
                            entry.get("hardware_revisions")[0]
                            if isinstance(entry.get("hardware_revisions"), list)
                            and entry.get("hardware_revisions")
                            else None
                        )
                        or inferred_hw
                    )
                    raw_fw = (
                        entry.get("firmware_version")
                        or (
                            entry.get("supported_firmwares")[0]
                            if isinstance(entry.get("supported_firmwares"), list)
                            and entry.get("supported_firmwares")
                            else None
                        )
                        or (
                            entry.get("firmware_versions")[0]
                            if isinstance(entry.get("firmware_versions"), list)
                            and entry.get("firmware_versions")
                            else None
                        )
                        or inferred_fw
                    )
                    raw_cat = entry.get("category") or CATEGORY_CODE_TO_NAME.get(
                        str(entry.get("prefix", "")).upper()
                    )
                    raw_variant = entry.get("variant")
                    dedup_key = (
                        mfg.lower(),
                        model.lower(),
                        str(raw_hw or "").lower(),
                        str(raw_fw or "").lower(),
                        str(raw_variant or "").lower(),
                    )
                    if dedup_key in seen_entry_keys:
                        continue
                    seen_entry_keys.add(dedup_key)
                    loaded_entries.setdefault(mfg.lower(), []).append(
                        {
                            "model": model,
                            "hardware_revision": str(raw_hw).strip() if raw_hw else None,
                            "firmware_version": str(raw_fw).strip() if raw_fw else None,
                            "category": str(raw_cat).strip() if raw_cat else None,
                            "variant": str(raw_variant).strip() if raw_variant else None,
                        }
                    )
                with _CATALOG_CACHE_LOCK:
                    _CATALOG_CACHE[resolved] = (st.st_mtime_ns, st.st_size, loaded, loaded_entries)
                self._known_models_by_mfg = {k: list(v) for k, v in loaded.items()}
                self._catalog_entries_by_mfg = {
                    k: [dict(e) for e in v] for k, v in loaded_entries.items()
                }
            except Exception as exc:
                logger.warning("Failed to load catalog %s: %s", self.catalog_path, exc)

    def resolve(
        self,
        query: str,
        *,
        hardware_revision: str | None = None,
        firmware_version: str | None = None,
        selected_variant: str | None = None,
    ) -> list[IdentityCandidate]:
        """
        Parses equipment query and returns ranked candidates.
        Extracts hardware_revision and firmware_version tokens alongside model families,
        and supports explicit revision/variant selection to resolve AMBIGUOUS_MODEL.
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

        # 2. Extract hardware/firmware revision tokens and strip manufacturer token
        query_hw, query_fw = extract_revision_tokens(raw_query)
        req_hw = (
            hardware_revision.strip()
            if isinstance(hardware_revision, str) and hardware_revision.strip()
            else query_hw
        )
        req_fw = (
            firmware_version.strip()
            if isinstance(firmware_version, str) and firmware_version.strip()
            else query_fw
        )
        req_variant = (
            selected_variant.strip()
            if isinstance(selected_variant, str) and selected_variant.strip()
            else None
        )

        model_part = raw_query
        for alias in MANUFACTURER_ALIASES:
            if MANUFACTURER_ALIASES[alias] == matched_mfg:
                pattern = re.compile(
                    rf"(?<![A-Za-z0-9]){re.escape(alias)}(?![A-Za-z0-9])",
                    re.IGNORECASE,
                )
                model_part = pattern.sub(" ", model_part)

        full_model_clean = re.sub(r"\s+", " ", model_part).strip(" -_:/")
        if not full_model_clean and len(tokens) > 1:
            full_model_clean = " ".join(tokens[1:])

        base_model_clean = strip_revision_tokens(full_model_clean) or full_model_clean

        # 3. Infer category from query keywords when present
        detected_category: str | None = None
        for kw, code in sorted(CATEGORY_KEYWORDS.items(), key=lambda item: -len(item[0])):
            if re.search(rf"(?<![a-z0-9]){re.escape(kw)}(?![a-z0-9])", lower_query):
                detected_category = CATEGORY_CODE_TO_NAME.get(code)
                break

        # 4. Match against catalog entries and handle revision/variant disambiguation
        catalog_entries = self._catalog_entries_by_mfg.get(matched_mfg.lower(), [])
        query_terms = [t.lower() for t in dict.fromkeys((full_model_clean, base_model_clean)) if t]

        exact_entries = [e for e in catalog_entries if str(e["model"]).lower() in query_terms]
        if exact_entries:
            base_q = base_model_clean.lower()
            variant_extensions = [
                e
                for e in catalog_entries
                if e not in exact_entries
                and (
                    str(e["model"]).lower().startswith(f"{base_q}-")
                    or str(e["model"]).lower().startswith(f"{base_q} ")
                    or str(e["model"]).lower().startswith(f"{base_q}_")
                )
            ]
            matching_entries = exact_entries + variant_extensions
        else:
            matching_entries = [
                e
                for e in catalog_entries
                if any(
                    q in str(e["model"]).lower() or str(e["model"]).lower() in q
                    for q in query_terms
                )
            ]

        # Apply explicit variant/hardware/firmware filters when multiple entries match
        if len(matching_entries) > 1 and req_variant:
            var_low = req_variant.lower()
            var_exact = [
                e
                for e in matching_entries
                if str(e["model"]).lower() == var_low
                or str(e.get("variant") or "").lower() == var_low
            ]
            if var_exact:
                matching_entries = var_exact
            else:
                var_sub = [
                    e
                    for e in matching_entries
                    if var_low in str(e["model"]).lower()
                    or var_low in str(e.get("variant") or "").lower()
                ]
                if var_sub:
                    matching_entries = var_sub

        if len(matching_entries) > 1 and req_hw:
            norm_hw = normalize_revision_token(req_hw)
            has_hw_metadata = any(e.get("hardware_revision") for e in matching_entries)
            hw_matched = [
                e
                for e in matching_entries
                if (
                    e.get("hardware_revision")
                    and normalize_revision_token(str(e["hardware_revision"])) == norm_hw
                )
                or norm_hw in str(e["model"]).lower()
            ]
            if hw_matched:
                matching_entries = hw_matched
            elif has_hw_metadata:
                # Catalog distinguishes hardware revisions but none match requested hw
                pass

        if len(matching_entries) > 1 and req_fw:
            norm_fw = normalize_revision_token(req_fw)
            fw_matched = [
                e
                for e in matching_entries
                if (
                    e.get("firmware_version")
                    and normalize_revision_token(str(e["firmware_version"])) == norm_fw
                )
                or norm_fw in str(e["model"]).lower()
            ]
            if fw_matched:
                matching_entries = fw_matched

        model_family_toks = base_model_clean.split()
        model_family = (
            model_family_toks[0]
            if model_family_toks
            else (tokens[1] if len(tokens) > 1 else base_model_clean)
        )

        # Ambiguous multiple variants/revisions
        if len(matching_entries) > 1:
            factors = [_format_candidate_factor(e) for e in matching_entries[:10]]
            candidates: list[IdentityCandidate] = []
            for entry in matching_entries[:10]:
                candidates.append(
                    IdentityCandidate(
                        manufacturer=matched_mfg,
                        model_family=model_family,
                        exact_model=str(entry["model"]),
                        category=detected_category or entry.get("category"),
                        hardware_revision=entry.get("hardware_revision") or req_hw,
                        firmware_version=entry.get("firmware_version") or req_fw,
                        confidence_score=0.70,
                        is_ambiguous=True,
                        distinguishing_factors=factors,
                    )
                )
            return candidates

        # Single resolved match or uncatalogued query
        resolved_entry = matching_entries[0] if len(matching_entries) == 1 else None
        resolved_hw = (
            resolved_entry.get("hardware_revision") if resolved_entry else None
        ) or req_hw
        resolved_fw = (resolved_entry.get("firmware_version") if resolved_entry else None) or req_fw
        resolved_cat = detected_category or (
            resolved_entry.get("category") if resolved_entry else None
        )

        exact_model = base_model_clean or "Generic"
        if resolved_entry is not None:
            entry_model = str(resolved_entry["model"])
            if req_variant or len(entry_model) >= len(exact_model):
                exact_model = entry_model

        return [
            IdentityCandidate(
                manufacturer=matched_mfg,
                model_family=model_family,
                exact_model=exact_model,
                category=resolved_cat,
                hardware_revision=resolved_hw,
                firmware_version=resolved_fw,
                confidence_score=0.95,
                is_ambiguous=False,
                distinguishing_factors=[],
            )
        ]
