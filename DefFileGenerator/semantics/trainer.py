"""DatasetKnowledge training pipeline from CSV, Excel, INI, and XML definition trees."""

from __future__ import annotations

import csv
import logging
import os
import threading
from collections.abc import Callable
from pathlib import Path
from typing import Any

from DefFileGenerator.io_utils import iter_definition_csvs

from .rules import infer_sunpm_tag
from .tags import (
    DEFAULT_EQUIPEMENTIERS_DIR,
    DatasetKnowledge,
    is_canonical_sunpm_tag,
    load_dataset_knowledge,
    normalize_tag_to_sunpm,
)

logger = logging.getLogger(__name__)
ACTIVE_KNOWLEDGE: DatasetKnowledge | None = None
_KNOWLEDGE_LOCK = threading.RLock()


def _mine_csv_directory(
    d_path: Path, knowledge: DatasetKnowledge, seen_files: set[str], recursive: bool
) -> None:
    csv_files = iter_definition_csvs(d_path) if recursive else sorted(d_path.glob("*.csv"))
    for p in csv_files:
        key = str(p.resolve())
        if key in seen_files:
            continue
        seen_files.add(key)
        try:
            with open(p, encoding="utf-8-sig", errors="ignore") as f:
                reader = csv.reader(f, delimiter=";")
                header = next(reader, None)
                if not header or len(header) < 2 or not any(header):
                    continue
                knowledge.total_definitions_mined += 1
                for row in reader:
                    if not row or len(row) < 7:
                        continue
                    knowledge.total_registers_mined += 1
                    dtype = row[3].strip() if len(row) > 3 else ""
                    name = row[5].strip() if len(row) > 5 else ""
                    tag = row[6].strip() if len(row) > 6 else ""
                    unit = row[9].strip() if len(row) > 9 else ""
                    action = row[10].strip() if len(row) > 10 else ""
                    norm_tag = normalize_tag_to_sunpm(tag)
                    if not is_canonical_sunpm_tag(norm_tag):
                        continue
                    knowledge.learn_entry(
                        name=name, tag=norm_tag, dtype=dtype, unit=unit, action=action
                    )
        except Exception as exc:
            logger.debug("Skipping unreadable CSV %s during mining: %s", p, exc)
            continue


def _mine_excel_directory(
    d_path: Path,
    knowledge: DatasetKnowledge,
    seen_files: set[str],
    recursive: bool,
    ext_cls: type[Any],
) -> None:
    try:
        extractor = ext_cls()
        excel_candidates = [
            f
            for pat in ("*.xlsx", "*.xls")
            for f in (iter_definition_csvs(d_path, pat) if recursive else d_path.glob(pat))
            if not f.name.startswith("~$")
        ]
        for ep in sorted(excel_candidates):
            if ep.name in seen_files:
                continue
            seen_files.add(ep.name)
            try:
                raw_data = extractor.extract_from_excel(str(ep))
                mapped = list(extractor.map_and_clean(raw_data))
                if not mapped:
                    continue
                excel_regs = 0
                for reg in mapped:
                    name = str(reg.get("Name") or "").strip()
                    if not name:
                        continue
                    dtype = str(reg.get("Type") or "").strip()
                    unit = str(reg.get("Unit") or "").strip()
                    action = str(reg.get("Action") or "").strip()
                    tag = str(reg.get("Tag") or "").strip()
                    norm_tag = normalize_tag_to_sunpm(tag) or infer_sunpm_tag(
                        name, use_learned_dataset=False
                    )
                    if norm_tag and is_canonical_sunpm_tag(norm_tag):
                        knowledge.learn_entry(
                            name=name, tag=norm_tag, dtype=dtype, unit=unit, action=action
                        )
                    excel_regs += 1
                if excel_regs > 0:
                    knowledge.total_definitions_mined += 1
                    knowledge.total_registers_mined += excel_regs
            except Exception as exc:
                logger.debug("Skipping unreadable Excel %s during mining: %s", ep, exc)
                continue
    except Exception as exc:
        logger.debug("Excel mining aborted for %s: %s", d_path, exc)


def _mine_ini_directory(
    d_path: Path, knowledge: DatasetKnowledge, seen_files: set[str], recursive: bool
) -> None:
    ini_candidates = (
        iter_definition_csvs(d_path, "*.ini") if recursive else sorted(d_path.glob("*.ini"))
    )
    for ip in ini_candidates:
        if ip.name in seen_files:
            continue
        seen_files.add(ip.name)
        try:
            with open(ip, encoding="latin-1", errors="replace") as fp:
                lines = fp.readlines()
            in_modbus_vars = False
            ini_regs = 0
            for line in lines:
                line_str = line.strip()
                if not line_str or line_str.startswith("#"):
                    continue
                if "Modbus_VariablesTables" in line_str:
                    in_modbus_vars = True
                    continue
                if in_modbus_vars and "}" in line_str:
                    in_modbus_vars = False
                    continue

                parts = [x.strip() for x in line_str.split(";")]
                name = ""
                unit = ""
                action = ""
                if in_modbus_vars and len(parts) >= 4:
                    name = parts[2]
                    unit = parts[10] if len(parts) > 10 else ""
                    action = parts[11] if len(parts) > 11 else ""
                elif len(parts) >= 6:
                    for idx in (4, 2, 5):
                        if idx < len(parts) and len(parts[idx]) > 2 and not parts[idx].isdigit():
                            name = parts[idx]
                            if idx + 1 < len(parts):
                                cand_unit = parts[idx + 1]
                                if len(cand_unit) <= 6 and not cand_unit.replace(".", "").isdigit():
                                    unit = cand_unit
                            break

                if name and len(name) > 1 and not name.isdigit():
                    norm_tag = infer_sunpm_tag(name, use_learned_dataset=False)
                    if norm_tag and is_canonical_sunpm_tag(norm_tag):
                        knowledge.learn_entry(name=name, tag=norm_tag, unit=unit, action=action)
                    ini_regs += 1

            if ini_regs > 0:
                knowledge.total_definitions_mined += 1
                knowledge.total_registers_mined += ini_regs
        except Exception as exc:
            logger.debug("Skipping unreadable INI %s during mining: %s", ip, exc)
            continue


def _mine_xml_directory(
    d_path: Path,
    knowledge: DatasetKnowledge,
    seen_files: set[str],
    recursive: bool,
    ext_cls: type[Any],
) -> None:
    try:
        extractor = ext_cls()
        xml_candidates = (
            iter_definition_csvs(d_path, "*.xml") if recursive else sorted(d_path.glob("*.xml"))
        )
        for xp in xml_candidates:
            if xp.name in seen_files:
                continue
            seen_files.add(xp.name)
            try:
                raw_data = extractor.extract_from_xml(str(xp))
                mapped = list(extractor.map_and_clean(raw_data))
                if not mapped:
                    continue
                xml_regs = 0
                for reg in mapped:
                    name = str(reg.get("Name") or "").strip()
                    if not name:
                        continue
                    dtype = str(reg.get("Type") or "").strip()
                    unit = str(reg.get("Unit") or "").strip()
                    action = str(reg.get("Action") or "").strip()
                    tag = str(reg.get("Tag") or "").strip()
                    norm_tag = normalize_tag_to_sunpm(tag) or infer_sunpm_tag(
                        name, use_learned_dataset=False
                    )
                    if norm_tag and is_canonical_sunpm_tag(norm_tag):
                        knowledge.learn_entry(
                            name=name, tag=norm_tag, dtype=dtype, unit=unit, action=action
                        )
                    xml_regs += 1
                if xml_regs > 0:
                    knowledge.total_definitions_mined += 1
                    knowledge.total_registers_mined += xml_regs
            except Exception as exc:
                logger.debug("Skipping unreadable XML %s during mining: %s", xp, exc)
                continue
    except Exception as exc:
        logger.debug("XML mining aborted for %s: %s", d_path, exc)


def train_knowledge_from_definitions(
    directories: list[str | Path] | str | Path | None = None,
    auto_activate: bool = True,
    force_retrain: bool = False,
    recursive: bool = True,
    include_excel: bool = False,
    include_ini: bool = False,
    include_xml: bool = False,
    *,
    load_fn: Callable[[], DatasetKnowledge | None] | None = None,
) -> DatasetKnowledge:
    """Train a DatasetKnowledge model from definition CSV/Excel/INI/XML directories."""
    global ACTIVE_KNOWLEDGE

    if ACTIVE_KNOWLEDGE is not None and not force_retrain and directories is None:
        return ACTIVE_KNOWLEDGE

    loader = load_fn or load_dataset_knowledge
    if directories is None and not force_retrain:
        preloaded = loader()
        if preloaded is not None:
            if auto_activate:
                ACTIVE_KNOWLEDGE = preloaded
            return preloaded

    if directories is None:
        candidates = [
            Path("production"),
            Path(__file__).resolve().parent.parent.parent / "production",
        ]
        env_share = os.environ.get("EQUIPEMENTIERS_DIR", "").strip()
        if env_share:
            candidates.append(Path(env_share))
        elif os.environ.get("ENABLE_NETWORK_SHARE_TESTS") == "1":
            candidates.append(Path(DEFAULT_EQUIPEMENTIERS_DIR))
        resolved_dirs = [p for p in candidates if p.is_dir()]
    elif isinstance(directories, (str, Path)):
        resolved_dirs = [Path(directories)]
    else:
        resolved_dirs = [Path(d) for d in directories]

    knowledge = DatasetKnowledge()
    seen_files: set[str] = set()

    ext_cls: type[Any] | None = None
    if include_excel or include_xml:
        from DefFileGenerator.extractor import Extractor as ext_cls

    for d_path in resolved_dirs:
        if not d_path.is_dir():
            continue
        _mine_csv_directory(d_path, knowledge, seen_files, recursive)
        if include_excel and ext_cls is not None:
            _mine_excel_directory(d_path, knowledge, seen_files, recursive, ext_cls)
        if include_ini:
            _mine_ini_directory(d_path, knowledge, seen_files, recursive)
        if include_xml and ext_cls is not None:
            _mine_xml_directory(d_path, knowledge, seen_files, recursive, ext_cls)

    if auto_activate:
        ACTIVE_KNOWLEDGE = knowledge
    return knowledge


def get_active_knowledge(
    *,
    load_fn: Callable[[], DatasetKnowledge | None] | None = None,
    train_fn: Callable[..., DatasetKnowledge] | None = None,
) -> DatasetKnowledge:
    """Return the active trained DatasetKnowledge instance (loading/training lazily)."""
    global ACTIVE_KNOWLEDGE
    with _KNOWLEDGE_LOCK:
        if ACTIVE_KNOWLEDGE is None:
            loader = load_fn or load_dataset_knowledge
            ACTIVE_KNOWLEDGE = loader()
            if ACTIVE_KNOWLEDGE is None:
                trainer = train_fn or train_knowledge_from_definitions
                ACTIVE_KNOWLEDGE = trainer(auto_activate=False)
        return ACTIVE_KNOWLEDGE
