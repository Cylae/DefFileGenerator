"""Definition CSV enrichment, semantic audit, and auto-correction engine."""

from __future__ import annotations

import bisect
import csv
import io
import os
import re
import sys
import threading
from collections import OrderedDict
from collections.abc import Callable
from concurrent.futures import ProcessPoolExecutor, ThreadPoolExecutor
from dataclasses import dataclass, field
from functools import lru_cache
from pathlib import Path
from typing import Any

from DefFileGenerator.core.models import MAX_DOCUMENT_INPUT_BYTES, _EXACT_REG_COUNTS
from DefFileGenerator.core.types_and_addresses import (
    bit_slice,
    get_register_count,
    normalize_address_val,
)
from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import iter_definition_csvs, staged_text_output

from . import rules as _rules_mod
from .metrology import validate_tag_metrology
from .packs import (
    match_bess_bms,
    match_command,
    match_drives_io,
    match_evse,
    match_hvac_thermal,
    match_identity_and_status,
    match_meters_pq,
    match_pv_inverter,
    match_weather_sensors,
)
from .rules import _filter_learned_tag, infer_sunpm_tag
from .tags import (
    SCALE_FACTOR_RE,
    SUNPM_LEGACY_TO_CANONICAL,
    DatasetKnowledge,
    clean_variable_key,
    clean_variable_label,
    is_canonical_sunpm_tag,
    normalize_multilingual_text,
    normalize_tag_to_sunpm,
)
from .trainer import get_active_knowledge

_WHOLE_PARENT_BASES = frozenset({"U16", "I16", "U32", "I32"})
_VALID_MODBUS_FCS = frozenset({"1", "2", "3", "4"})
_EXOTIC_LINE_BREAKS = "\x0b\x0c\x1c\x1d\x1e\x85\u2028\u2029"

_DEFAULT_GENERATOR = Generator()
_ORIG_VALIDATE_CSV_TEXT_DETAILED = Generator.validate_csv_text_detailed
_ORIG_ITER_DEFINITION_CSVS = iter_definition_csvs
_ORIG_RULES_INFER = _rules_mod.infer_sunpm_tag
_ORIG_RULES_EXPLAINED = _rules_mod.infer_sunpm_tag_explained
_ORIG_GET_ACTIVE_KNOWLEDGE = get_active_knowledge
_ORIG_PACK_FNS = (
    _rules_mod.match_command,
    _rules_mod.match_evse,
    _rules_mod.match_hvac_thermal,
    _rules_mod.match_drives_io,
    _rules_mod.match_pv_inverter,
    _rules_mod.match_bess_bms,
    _rules_mod.match_meters_pq,
    _rules_mod.match_weather_sensors,
    _rules_mod.match_identity_and_status,
)

_AUDIT_CACHE_MAX = 4096
_AUDIT_CACHE_LOCK = threading.Lock()
_AUDIT_FILE_CACHE: OrderedDict[tuple[Any, ...], DefinitionAuditReport] = OrderedDict()

# Pre-compiled clean_variable_key helpers and trie pre-filters (must stay 100% parity-exact)
_RE_CK_1 = re.compile(r"^[0-9]+#\s*")
_RE_CK_2 = re.compile(r"^[a-z0-9_-]+\s*-\s*")
_RE_CK_3 = re.compile(
    r"^(?:inverter|onduleur|inv|wechselrichter|nibianqi|inversor|convertitore)[\s_]+"
)
_RE_CK_4 = re.compile(r"[\(\[\{][^\)\]\}]*[\)\]\}]")
_RE_CK_5 = re.compile(r"[^\w\s]")
_RE_WS = re.compile(r"\s+")


def _build_trie_regex(words: tuple[str, ...]) -> re.Pattern[str]:
    root: dict[str, Any] = {}
    for w in words:
        node = root
        for ch in w:
            node = node.setdefault(ch, {})
        node[""] = True

    def _build(node: dict[str, Any]) -> str:
        if "" in node and len(node) == 1:
            return ""
        alts: list[str] = []
        has_end = "" in node
        for ch in sorted(k for k in node if k != ""):
            sub = _build(node[ch])
            alts.append(re.escape(ch) + sub)
        if not alts:
            return ""
        res = alts[0] if len(alts) == 1 else "(?:" + "|".join(alts) + ")"
        if has_end:
            res = "(?:" + res + ")?"
        return res

    return re.compile(_build(root))


_CMD_STEMS = (
    "start",
    "turn",
    "demarr",
    "mise",
    "einschalt",
    "wechselrichter",
    "arrancar",
    "encender",
    "iniciar",
    "avvio",
    "accensione",
    "kaiji",
    "power",
    "stop",
    "arret",
    "ausschalt",
    "detener",
    "apagar",
    "parar",
    "arresto",
    "spegnimento",
    "tingji",
    "guanji",
    "wmaxlim",
    "ctrlpwr",
    "varpct",
    "reacti",
    "blindleistung",
    "cmd",
    "consign",
    "setpoint",
    "ramp",
    "rampe",
    "rampa",
    "revert",
    "timeout",
    "commit",
)
_EVSE_STEMS = (
    "evse",
    "charger",
    "charging",
    "wallbox",
    "borne",
    "ladestation",
    "cargador",
    "colonnina",
    "connector",
    "socket",
    "cable",
    "rfid",
    "session",
)
_HVAC_GUARD_AND_POS_STEMS = (
    "temp",
    "tmp",
    "hot water",
    "dhw",
    "boiler",
    "condenser",
    "evaporator",
    "dew point",
    "heating curve",
    "degree",
    "compressor",
    "fan speed",
    "humid",
    "pressur",
    "pression",
    "druck",
    "presion",
    "pressione",
    "outdoor",
    "outside",
    "aussen",
    "exterieur",
    "exterior",
    "esterna",
)
_HVAC_POS_STEMS = (
    "outdoor",
    "outside",
    "aussen",
    "exterieur",
    "exterior",
    "esterna",
    "humid",
    "pressur",
    "pression",
    "druck",
    "presion",
    "pressione",
)
_DRV_GUARD_AND_POS_STEMS = (
    "value",
    "status",
    "channel",
    "clear gcl",
    "efb",
    "reference",
    "control word",
    "dc link",
    "dc-link",
    "tension bus",
    "zwischenkreis",
    "enlace cc",
    "bus cc",
    "heatsink",
    "igbt",
    "kuhlkorper",
    "radiateur",
    "fault",
    "alarm",
    "internal temp",
)
_DRV_POS_STEMS = (
    "dc link",
    "dc-link",
    "tension bus",
    "zwischenkreis",
    "enlace cc",
    "bus cc",
    "heatsink",
    "igbt",
    "internal temp",
    "kuhlkorper",
    "radiateur",
    "status word",
    "drive status",
    "drive fault",
    "alarm word",
    "fault word",
)
_PV_STEMS = (
    "nominal",
    "rated",
    "nenn",
    "eding",
    "assignee",
    "maximum",
    "wmaxoutrtg",
    "plimit",
    "plant capacity",
    "p_rated",
    "prated",
    "q_rated",
    "qrated",
    "mppt",
    "entree",
    "entrada",
    "ingresso",
    "dc",
    "pv",
    "string",
    "chaine",
    "strang",
    "cadena",
    "stringa",
    "bus",
    "intermediaire",
    "zwischenkreis",
    "gleich",
    "zhiliu",
    "continu",
    "insul",
    "isole",
    "r_iso",
    "isol",
    "aisl",
    "jueyuan",
    "operating",
    "service",
    "betriebsstunden",
    "funcionamiento",
    "funzionamento",
    "temp",
    "wendu",
)
_BESS_STEMS = (
    "cmd_battery",
    "battery",
    "batteri",
    "bateria",
    "dianchi",
    "bms",
    "state of",
    "soc",
    "soh",
    "etat",
    "estado",
    "stato",
    "ladezustand",
    "alterungs",
    "gesundheit",
    "shengyu",
    "jiankang",
    "cell",
    "temp",
    "wendu",
)
_PQ_STEMS = (
    "volt",
    "tension",
    "tensione",
    "u_",
    "v_",
    "spann",
    "dianya",
    "vac",
    "uac",
    "uab",
    "ubc",
    "uca",
    "vab",
    "vbc",
    "vca",
    "current",
    "courant",
    "corrient",
    "corrente",
    "i_ac",
    "iac",
    "strom",
    "dianliu",
    "reacti",
    "qac",
    "blind",
    "wugong",
    "power",
    "puiss",
    "poten",
    "pac",
    "activepow",
    "p_total",
    "wirk",
    "yougong",
    "sac",
    "s_ac",
    "appar",
    "aparent",
    "schein",
    "shizai",
    "freq",
    "frec",
    "pinlv",
    "fac",
    "cos",
    "verschieb",
    "gonglv",
    "energ",
    "yield",
    "ertrag",
    "dianliang",
    "generation",
    "import",
    "export",
    "forward",
    "reverse",
    "bezug",
    "einspeis",
    "prelev",
    "feed",
    "inject",
    "immessa",
    "avoid",
    "evite",
    "co2",
    "conso",
    "display",
)
_WX_STEMS = (
    "ghi",
    "horizont",
    "orizzont",
    "globalstrahl",
    "poa",
    "irrad",
    "pyran",
    "ensoleil",
    "einstrahl",
    "wind",
    "vent",
    "vient",
    "fengsu",
    "fengxiang",
    "humid",
    "shidu",
    "press",
    "qiya",
    "rain",
    "pluie",
    "lluv",
    "piogg",
    "niederschlag",
    "jiangyu",
    "temp",
    "wendu",
)
_ID_STEMS = (
    "etat",
    "state",
    "status",
    "zustand",
    "estado",
    "stato",
    "zhuangtai",
    "fault",
    "error",
    "defaut",
    "erreur",
    "fallo",
    "guasto",
    "fehler",
    "guzhang",
    "serial",
    "serie",
    "sn",
    "s/n",
    "serien",
    "xuliehao",
    "matric",
    "model",
    "xinghao",
    "manuf",
    "construct",
    "fabric",
    "produtt",
    "costrutt",
    "herstell",
    "changjia",
    "zhizao",
    "modbus",
    "slave",
    "adresse",
    "gerate",
    "direccion",
    "esclavo",
    "indirizzo",
    "shebei",
)
_ANY_POS_RE = _build_trie_regex(
    tuple(
        dict.fromkeys(
            _CMD_STEMS
            + _EVSE_STEMS
            + ("ricarica", "laden", "carga")
            + _HVAC_POS_STEMS
            + _DRV_POS_STEMS
            + _PV_STEMS
            + _BESS_STEMS
            + _PQ_STEMS
            + _WX_STEMS
            + _ID_STEMS
        )
    )
)
_CMD_RE = _build_trie_regex(_CMD_STEMS)
_EVSE_RE = _build_trie_regex(_EVSE_STEMS)
_HVAC_RE = _build_trie_regex(_HVAC_GUARD_AND_POS_STEMS)
_DRV_RE = _build_trie_regex(_DRV_GUARD_AND_POS_STEMS)
_PV_RE = _build_trie_regex(_PV_STEMS)
_BESS_RE = _build_trie_regex(_BESS_STEMS)
_PQ_RE = _build_trie_regex(_PQ_STEMS)
_WX_RE = _build_trie_regex(_WX_STEMS)
_ID_RE = _build_trie_regex(_ID_STEMS)

_PF_TAGS = frozenset({"PF", "PF_1", "PF_2", "PF_3"})


def clear_audit_cache() -> None:
    """Clear the stat-keyed definition audit cache."""
    with _AUDIT_CACHE_LOCK:
        _AUDIT_FILE_CACHE.clear()


def _fast_clean_variable_key(name: str) -> str:
    if not name:
        return ""
    if not name.isascii():
        return clean_variable_key(name)
    n = name.strip().lower()
    if "#" in n:
        n = _RE_CK_1.sub("", n)
    if "-" in n:
        n = _RE_CK_2.sub("", n)
    if n.startswith(("inv", "ond", "wec", "nib", "con")):
        n = _RE_CK_3.sub("", n)
    if "(" in n or "[" in n or "{" in n:
        n = _RE_CK_4.sub("", n)
    if "_" in n:
        n = n.replace("_", " ")
    n = _RE_CK_5.sub(" ", n)
    if "  " in n or "\t" in n or "\n" in n:
        n = _RE_WS.sub(" ", n)
    return n.strip()


def _fast_infer_sunpm_tag(
    name: str,
    eq_type: str,
    kb: DatasetKnowledge | None,
    *,
    explicit_knowledge: bool,
) -> str:
    """Fast-path SunPM tag inference parity-identical to infer_sunpm_tag(..., unit='', dtype='', fc='', action='')."""
    if not name:
        return ""
    if name.isascii():
        clean_n = (
            (_RE_WS.sub(" ", name) if ("  " in name or "\t" in name or "\n" in name) else name)
            .strip()
            .lower()
        )
    else:
        clean_n = normalize_multilingual_text(name)
    if (
        not clean_n
        or clean_n
        in (
            "reserved",
            "reserve",
            "not used",
            "notused",
            "unused",
            "nu",
            "n.u.",
            "none",
            "-",
            "--",
        )
        or clean_n.startswith(("reserved_", "reserve_"))
        or SCALE_FACTOR_RE.search(clean_n)
    ):
        return ""

    if kb:
        k = _fast_clean_variable_key(name)
        learned = kb.name_to_tag.get(k, "")
        if learned:
            active_kb = None if explicit_knowledge else kb
            filtered = _filter_learned_tag(learned, name, kb if explicit_knowledge else None, active_kb)
            if filtered:
                if filtered.upper() in _PF_TAGS:
                    if validate_tag_metrology(
                        filtered, unit="", dtype="", fc="", action="", name=name
                    ).is_valid:
                        return filtered
                else:
                    return filtered

    clean_name = clean_variable_label(name)
    if clean_name.isascii():
        low = (
            (
                _RE_WS.sub(" ", clean_name)
                if ("  " in clean_name or "\t" in clean_name or "\n" in clean_name)
                else clean_name
            )
            .strip()
            .lower()
        )
    else:
        low = normalize_multilingual_text(clean_name)

    if not _ANY_POS_RE.search(low):
        return ""

    eq_low = eq_type.lower()
    cand = None
    if _CMD_RE.search(low):
        cand = match_command(clean_name, low, eq_type, unit="")
    if cand is None and (eq_low in ("evse", "charger") or _EVSE_RE.search(low)):
        cand = match_evse(low, eq_type)
    if cand is None and _HVAC_RE.search(low):
        cand = match_hvac_thermal(low, eq_type)
    if cand is None and _DRV_RE.search(low):
        cand = match_drives_io(low, eq_type)
    if cand is None and _PV_RE.search(low):
        cand = match_pv_inverter(low, eq_type)
    if cand is None and _BESS_RE.search(low):
        cand = match_bess_bms(low, eq_type)
    if cand is None and _PQ_RE.search(low):
        cand = match_meters_pq(low, eq_type)
    if cand is None and _WX_RE.search(low):
        cand = match_weather_sensors(low, eq_type)
    if cand is None and _ID_RE.search(low):
        cand = match_identity_and_status(low, eq_type)

    if cand is None or not cand.tag:
        return ""
    if cand.tag.upper() in _PF_TAGS and not validate_tag_metrology(
        cand.tag, unit="", dtype="", fc="", action="", name=name
    ).is_valid:
        return ""
    return cand.tag


def _infer_is_unpatched(infer_fn: Callable[..., str] | None) -> bool:
    if (
        _rules_mod.infer_sunpm_tag is not _ORIG_RULES_INFER
        or _rules_mod.infer_sunpm_tag_explained is not _ORIG_RULES_EXPLAINED
        or get_active_knowledge is not _ORIG_GET_ACTIVE_KNOWLEDGE
        or Generator.validate_csv_text_detailed is not _ORIG_VALIDATE_CSV_TEXT_DETAILED
    ):
        return False
    current_packs = (
        _rules_mod.match_command,
        _rules_mod.match_evse,
        _rules_mod.match_hvac_thermal,
        _rules_mod.match_drives_io,
        _rules_mod.match_pv_inverter,
        _rules_mod.match_bess_bms,
        _rules_mod.match_meters_pq,
        _rules_mod.match_weather_sensors,
        _rules_mod.match_identity_and_status,
    )
    if current_packs != _ORIG_PACK_FNS:
        return False
    if infer_fn is None or infer_fn is _ORIG_RULES_INFER:
        return True
    km_mod = sys.modules.get("DefFileGenerator.knowledge_miner")
    if km_mod is not None:
        km_orig = getattr(km_mod, "_sem_infer_sunpm_tag", None)
        km_infer = getattr(km_mod, "infer_sunpm_tag", None)
        # knowledge_miner.infer_sunpm_tag wraps _sem_infer_sunpm_tag; ensure it wasn't mocked
        if infer_fn is km_infer and km_orig is _ORIG_RULES_INFER and type(infer_fn).__name__ == "function":
            return True
    return False


_WORKER_KB: DatasetKnowledge | None = None


def _init_infer_worker(kb: DatasetKnowledge | None) -> None:
    global _WORKER_KB
    _WORKER_KB = kb if kb is not None else get_active_knowledge()


def _infer_worker_chunk(
    args: tuple[list[tuple[str, str]], bool],
) -> list[tuple[str, str, str]]:
    pairs, explicit_kb = args
    kb = _WORKER_KB
    return [
        (name, eq_type, _fast_infer_sunpm_tag(name, eq_type, kb, explicit_knowledge=explicit_kb))
        for name, eq_type in pairs
    ]


@dataclass
class DefinitionAuditIssue:
    line: int
    severity: str
    code: str
    field: str
    message: str
    suggestion: str = ""


@dataclass
class DefinitionAuditReport:
    filepath: str
    is_valid: bool
    register_count: int
    issues: list[DefinitionAuditIssue] = field(default_factory=list)
    stats: dict[str, int] = field(default_factory=dict)

    @property
    def errors(self) -> list[DefinitionAuditIssue]:
        return [i for i in self.issues if i.severity == "ERROR"]

    @property
    def warnings(self) -> list[DefinitionAuditIssue]:
        return [i for i in self.issues if i.severity == "WARNING"]

    @property
    def infos(self) -> list[DefinitionAuditIssue]:
        return [i for i in self.issues if i.severity == "INFO"]


def _fast_iter_csvs(root: Path) -> list[Path]:
    """Parallel os.scandir CSV discovery matching iter_definition_csvs(root) order and safety."""
    if iter_definition_csvs is not _ORIG_ITER_DEFINITION_CSVS:
        return iter_definition_csvs(root)
    if not root.is_dir():
        return []
    root_resolved = root.resolve()

    def _scan_dir(start: Path) -> list[Path]:
        found: list[Path] = []
        stack: list[Path] = [start]
        while stack:
            current = stack.pop()
            try:
                with os.scandir(current) as it:
                    for entry in it:
                        name = entry.name
                        if name == "sources":
                            continue
                        try:
                            if name.lower().endswith(".csv"):
                                if entry.is_symlink():
                                    cand = Path(entry.path)
                                    if cand.is_file() and cand.resolve().is_relative_to(root_resolved):
                                        found.append(cand)
                                elif entry.is_file(follow_symlinks=False):
                                    found.append(Path(entry.path))
                            elif entry.is_dir(follow_symlinks=False):
                                stack.append(Path(entry.path))
                            elif entry.is_symlink():
                                cand = Path(entry.path)
                                if cand.is_dir() and cand.resolve().is_relative_to(root_resolved):
                                    stack.append(cand)
                        except OSError:
                            continue
            except OSError:
                continue
        return found

    top_dirs: list[Path] = []
    results: list[Path] = []
    try:
        with os.scandir(root) as it:
            for entry in it:
                name = entry.name
                if name == "sources":
                    continue
                try:
                    if name.lower().endswith(".csv"):
                        if entry.is_symlink():
                            cand = Path(entry.path)
                            if cand.is_file() and cand.resolve().is_relative_to(root_resolved):
                                results.append(cand)
                        elif entry.is_file(follow_symlinks=False):
                            results.append(Path(entry.path))
                    elif entry.is_dir(follow_symlinks=False):
                        top_dirs.append(Path(entry.path))
                    elif entry.is_symlink():
                        cand = Path(entry.path)
                        if cand.is_dir() and cand.resolve().is_relative_to(root_resolved):
                            top_dirs.append(cand)
                except OSError:
                    continue
    except OSError:
        return []

    if len(top_dirs) >= 4:
        with ThreadPoolExecutor(max_workers=min(8, len(top_dirs))) as ex:
            for sub in ex.map(_scan_dir, top_dirs):
                results.extend(sub)
    else:
        for td in top_dirs:
            results.extend(_scan_dir(td))

    results.sort(key=lambda p: p.as_posix())
    return results


def _decode_csv_bytes(raw_bytes: bytes) -> str:
    if raw_bytes.startswith((b"\xff\xfe", b"\xfe\xff")):
        return raw_bytes.decode("utf-16", errors="replace")
    try:
        return raw_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        return raw_bytes.decode("windows-1252", errors="replace")


def _parse_nonempty_csv_rows(text: str) -> list[list[str]]:
    if '"' not in text and "\x00" not in text and not any(ch in text for ch in _EXOTIC_LINE_BREAKS):
        norm = text.replace("\r\n", "\n").replace("\r", "\n")
        return [
            line.split(";")
            for line in norm.split("\n")
            if line and line.strip(";")
        ]
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=";")
    return [r for r in reader if r and any(r)]


def _read_definition_csv_rows(path: Path) -> list[list[str]]:
    return _parse_nonempty_csv_rows(_decode_csv_bytes(path.read_bytes()))


def enrich_definition_rows(
    rows: list[dict[str, Any]],
    equipment_type: str = "Inverter",
    overwrite_existing: bool = False,
    normalize_legacy: bool = True,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> int:
    """Enrich definition register dictionaries by populating or normalizing 'Tag'."""
    infer_cb = infer_fn or infer_sunpm_tag
    modified_count = 0
    seen_tags: set[str] = set()
    for row in rows:
        var_name = str(row.get("Name", "") or row.get("Variable", "")).strip()
        existing_tag = str(row.get("Tag", "")).strip()

        if existing_tag and not overwrite_existing:
            if normalize_legacy:
                normalized = normalize_tag_to_sunpm(existing_tag)
                if normalized != existing_tag:
                    row["Tag"] = normalized
                    seen_tags.add(normalized)
                    modified_count += 1
                    continue
            seen_tags.add(existing_tag)
            continue

        inferred = infer_cb(
            variable_name=var_name,
            existing_tag=existing_tag if not overwrite_existing else "",
            equipment_type=equipment_type,
            normalize_existing=normalize_legacy,
        )
        fc = str(row.get("RegisterType") or row.get("Info1") or "").strip()
        dtype = str(row.get("Type") or row.get("Info3") or "").strip()
        unit = str(row.get("Unit") or "").strip()
        action = str(row.get("Action") or "").strip()
        if inferred.startswith("CMD_") and not (
            fc in {"1", "3", "Coil", "Holding Register"} and action in {"", "0", "1"}
        ):
            inferred = ""
        if (
            inferred
            and not validate_tag_metrology(
                inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=var_name
            ).is_valid
        ):
            inferred = ""
        if inferred and inferred not in seen_tags and inferred != existing_tag:
            row["Tag"] = inferred
            seen_tags.add(inferred)
            modified_count += 1

    return modified_count


def enrich_definition_file(
    input_path: str,
    output_path: str | None = None,
    equipment_type: str = "",
    overwrite_existing: bool = False,
    normalize_legacy: bool = True,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> int:
    """Read a WebdynSunPM definition CSV, infer missing/legacy tags, and write atomically."""
    infer_cb = infer_fn or infer_sunpm_tag
    in_p = Path(input_path)
    out_p = Path(output_path) if output_path else in_p

    lines = _read_definition_csv_rows(in_p)
    if not lines:
        return 0

    header = lines[0]
    detected_type = equipment_type or (header[1] if len(header) > 1 else "Inverter")

    modified = 0
    seen_tags: set[str] = set()
    rows_out = [header, *[list(row) for row in lines[1:]]]

    if not overwrite_existing:
        for row in rows_out[1:]:
            if len(row) < 7:
                continue
            existing_tag = row[6].strip()
            if not existing_tag:
                continue
            target_tag = existing_tag
            if normalize_legacy:
                norm_tag = normalize_tag_to_sunpm(existing_tag)
                if norm_tag and norm_tag not in seen_tags:
                    target_tag = norm_tag
                    seen_tags.add(target_tag)
                elif norm_tag == existing_tag and existing_tag not in seen_tags:
                    target_tag = existing_tag
                    seen_tags.add(target_tag)
                else:
                    target_tag = ""
            else:
                if existing_tag not in seen_tags:
                    seen_tags.add(existing_tag)
                else:
                    target_tag = ""
            if target_tag != existing_tag:
                row[6] = target_tag
                modified += 1

    for row in rows_out[1:]:
        if len(row) < 7:
            continue
        existing_tag = row[6].strip()
        if existing_tag and not overwrite_existing:
            continue
        fc = row[1].strip() if len(row) > 1 else ""
        dtype = row[3].strip() if len(row) > 3 else ""
        var_name = row[5].strip() if len(row) > 5 else ""
        unit = row[9].strip() if len(row) > 9 else ""
        action = row[10].strip() if len(row) > 10 else ""
        inferred = infer_cb(
            variable_name=var_name,
            existing_tag="" if overwrite_existing else existing_tag,
            equipment_type=detected_type,
            normalize_existing=normalize_legacy,
        )
        if inferred.startswith("CMD_") and not (fc in {"1", "3"} and action in {"0", "1"}):
            inferred = ""
        if (
            inferred
            and not validate_tag_metrology(
                inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=var_name
            ).is_valid
        ):
            inferred = ""
        target_tag = ""
        if inferred and inferred not in seen_tags:
            target_tag = inferred
            seen_tags.add(target_tag)
        if target_tag != existing_tag:
            row[6] = target_tag
            modified += 1

    with staged_text_output(str(out_p)) as out_f:
        writer = csv.writer(out_f, delimiter=";", lineterminator="\r\n")
        writer.writerows(rows_out)

    return modified


def audit_csv_overlaps(
    rows: list[list[str]],
    *,
    strict_overlap: bool = False,
) -> list[DefinitionAuditIssue]:
    """Classify register address overlaps into genuine ADDRESS_OVERLAP vs VALID_BITFIELD_VIEW."""
    if not rows or len(rows) < 2:
        return []

    usage_by_fc: dict[str, dict[str, Any]] = {}
    overlap_issues: list[DefinitionAuditIssue] = []

    for line_num, row in enumerate(rows[1:], start=2):
        if not row or not any(row) or len(row) != 11:
            continue
        fc = row[1].strip()
        if fc not in _VALID_MODBUS_FCS:
            continue
        addr_str = row[2].strip()
        dtype_u = row[3].strip().upper()
        name = row[5].strip()
        if addr_str.isascii() and addr_str.isdigit() and (addr_str == "0" or addr_str[0] != "0"):
            start_addr = int(addr_str)
            has_underscore = False
        else:
            has_underscore = "_" in addr_str
            try:
                start_addr = int(normalize_address_val(addr_str.split("_")[0]))
            except (ValueError, TypeError):
                continue
            if start_addr < 0:
                continue
        reg_count = _EXACT_REG_COUNTS.get(dtype_u)
        if reg_count is None:
            reg_count = get_register_count(dtype_u, addr_str)
        if reg_count <= 0:
            continue
        end_addr = start_addr + reg_count - 1

        if dtype_u == "BITS" or dtype_u.startswith(("U8", "I8")):
            bs = bit_slice(addr_str, dtype_u)
            is_subword = (bs is not None) and ((bs[1] - bs[0] + 1) < 16)
        else:
            bs = None
            is_subword = False
        base_dtype = dtype_u.removesuffix("_WB").removesuffix("_W").removesuffix("_B")
        is_whole_parent = (
            (bs is None) and (base_dtype in _WHOLE_PARENT_BASES) and (not has_underscore)
        )

        usage = usage_by_fc.setdefault(fc, {"intervals": [], "max_len": 0})
        intervals: list[tuple[Any, ...]] = usage["intervals"]
        max_len: int = usage["max_len"]

        idx = bisect.bisect_left(intervals, (start_addr,))
        candidates: list[tuple[Any, ...]] = []
        for j in range(idx, len(intervals)):
            entry = intervals[j]
            if entry[0] > end_addr:
                break
            candidates.append(entry)
        for j in range(idx - 1, -1, -1):
            entry = intervals[j]
            if start_addr - entry[0] > max_len:
                break
            candidates.append(entry)

        genuine_hits: list[tuple[int, str, str]] = []
        bitfield_hits: list[tuple[int, str, str]] = []

        for entry in candidates:
            u_start, u_end, u_line, u_name, u_addr, u_bs, u_sub, u_whole = entry
            if max(start_addr, u_start) > min(end_addr, u_end):
                continue
            if is_subword and u_sub:
                assert bs is not None and u_bs is not None
                if start_addr == u_start and max(bs[0], u_bs[0]) <= min(bs[1], u_bs[1]):
                    genuine_hits.append((u_line, u_name, u_addr))
                continue
            if (is_subword and u_whole) or (is_whole_parent and u_sub):
                bitfield_hits.append((u_line, u_name, u_addr))
            else:
                genuine_hits.append((u_line, u_name, u_addr))

        if genuine_hits:
            u_line, u_name, u_addr = min(genuine_hits, key=lambda item: item[0])
            overlap_issues.append(
                DefinitionAuditIssue(
                    line=line_num,
                    severity="ERROR" if strict_overlap else "WARNING",
                    code="ADDRESS_OVERLAP",
                    field="Info2",
                    message=(
                        f"Line {line_num}: Address overlap detected for '{name}' at {addr_str} "
                        f"(collides with '{u_name}' at {u_addr}, line {u_line})."
                    ),
                )
            )
        elif bitfield_hits:
            u_line, u_name, u_addr = min(bitfield_hits, key=lambda item: item[0])
            overlap_issues.append(
                DefinitionAuditIssue(
                    line=line_num,
                    severity="INFO",
                    code="VALID_BITFIELD_VIEW",
                    field="Info2",
                    message=(
                        f"Line {line_num}: Bitfield/byte view '{name}' ({addr_str}) shares base "
                        f"register with '{u_name}' ({u_addr}, line {u_line})."
                    ),
                )
            )

        bisect.insort(
            intervals,
            (
                start_addr,
                end_addr,
                line_num,
                name,
                addr_str,
                bs,
                is_subword,
                is_whole_parent,
            ),
        )
        if reg_count > max_len:
            usage["max_len"] = reg_count

    return overlap_issues


def _clone_audit_report(report: DefinitionAuditReport, filepath_str: str) -> DefinitionAuditReport:
    return DefinitionAuditReport(
        filepath=filepath_str,
        is_valid=report.is_valid,
        register_count=report.register_count,
        issues=list(report.issues),
        stats=dict(report.stats),
    )


def _audit_file_stage1(
    p: Path,
    *,
    strict_overlap: bool,
    strict_actions: bool,
    gen: Generator,
) -> tuple[
    str,
    int,
    list[DefinitionAuditIssue],
    list[tuple[int, int, str, str, str, str, str, str]],
    bool,
]:
    """Read, parse, validate schema/overlaps/tagged-metrology once and collect untagged rows.

    Returns ``(filepath_str, total_registers, issues, untagged_slots, early_return)`` where
    each item in ``untagged_slots`` is ``(insert_idx, line_num, name, eq_type, unit, dtype, fc, action)``.
    """
    issues: list[DefinitionAuditIssue] = []
    seen_rows: dict[tuple[str, str, str, str], int] = {}
    untagged_slots: list[tuple[int, int, str, str, str, str, str, str]] = []
    total_registers = 0

    try:
        file_size = p.stat().st_size
        if file_size > MAX_DOCUMENT_INPUT_BYTES:
            msg = (
                f"Input file exceeds maximum size of {MAX_DOCUMENT_INPUT_BYTES} bytes: {p}"
            )
            issues.append(
                DefinitionAuditIssue(
                    line=0,
                    severity="ERROR",
                    code="IO_ERROR",
                    field="file",
                    message=msg,
                )
            )
            return str(p), 0, issues, untagged_slots, True

        raw_bytes = p.read_bytes()
        text = _decode_csv_bytes(raw_bytes)

        gen_report = gen.validate_csv_text_detailed(
            text, filename=str(p), strict=False, strict_overlap=False, check_overlap=False
        )
        for issue in gen_report.issues:
            issues.append(
                DefinitionAuditIssue(
                    line=issue.line,
                    severity=issue.severity,
                    code=issue.code,
                    field=issue.field,
                    message=issue.message,
                )
            )
        total_registers = gen_report.register_count

        rows = _parse_nonempty_csv_rows(text)
        if not rows or not any(rows[0]) or len(rows[0]) < 2:
            return str(p), 0, issues, untagged_slots, True

        issues.extend(audit_csv_overlaps(rows, strict_overlap=strict_overlap))
        header = rows[0]
        eq_type = header[1].strip() if len(header) > 1 else "Inverter"

        for line_num, row in enumerate(rows[1:], start=2):
            if not row or not any(row) or len(row) < 7:
                continue

            fc = row[1].strip() if len(row) > 1 else ""
            addr = row[2].strip() if len(row) > 2 else ""
            dtype = row[3].strip().upper() if len(row) > 3 else ""
            name = row[5].strip() if len(row) > 5 else ""
            tag = row[6].strip() if len(row) > 6 else ""
            unit = row[9].strip() if len(row) > 9 else ""
            action = row[10].strip() if len(row) > 10 else ""

            row_key = (fc, addr, dtype, name)
            if row_key in seen_rows:
                issues.append(
                    DefinitionAuditIssue(
                        line=line_num,
                        severity="WARNING",
                        code="DUPLICATE_ROW",
                        field="row",
                        message=f"Line {line_num}: Duplicate register entry (previously at line {seen_rows[row_key]}).",
                    )
                )
            else:
                seen_rows[row_key] = line_num

            if tag:
                if tag in SUNPM_LEGACY_TO_CANONICAL:
                    canonical = SUNPM_LEGACY_TO_CANONICAL[tag]
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="WARNING",
                            code="LEGACY_TAG",
                            field="Tag",
                            message=f"Line {line_num}: Legacy tag '{tag}' should be normalized to SunPM '{canonical}'.",
                            suggestion=canonical,
                        )
                    )
                elif not is_canonical_sunpm_tag(tag):
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity="INFO",
                            code="CUSTOM_TAG",
                            field="Tag",
                            message=f"Line {line_num}: Non-canonical SunPM tag '{tag}'.",
                        )
                    )
                met = validate_tag_metrology(
                    tag,
                    unit=unit,
                    dtype=dtype,
                    fc=fc,
                    action=action,
                    name=name,
                )
                if not met.is_valid:
                    severity = (
                        "ERROR"
                        if (met.code == "INCOHERENT_ACTION" and strict_actions)
                        else "WARNING"
                    )
                    issues.append(
                        DefinitionAuditIssue(
                            line=line_num,
                            severity=severity,
                            code=met.code,
                            field=met.field,
                            message=f"Line {line_num}: {met.message}",
                            suggestion=met.suggestion,
                        )
                    )
            else:
                untagged_slots.append(
                    (len(issues), line_num, name, eq_type, unit, dtype, fc, action)
                )

    except Exception as e:
        issues.append(
            DefinitionAuditIssue(
                line=0,
                severity="ERROR",
                code="READ_ERROR",
                field="file",
                message=f"Error reading definition file: {e}",
            )
        )
        return str(p), total_registers, issues, untagged_slots, True

    return str(p), total_registers, issues, untagged_slots, False


def _finalize_audit_report(
    filepath_str: str,
    total_registers: int,
    base_issues: list[DefinitionAuditIssue],
    untagged_slots: list[tuple[int, int, str, str, str, str, str, str]],
    infer_lookup: Callable[[str, str], str],
    *,
    early_return: bool = False,
) -> DefinitionAuditReport:
    if early_return:
        errs = sum(1 for i in base_issues if i.severity == "ERROR")
        return DefinitionAuditReport(
            filepath=filepath_str,
            is_valid=errs == 0 and total_registers > 0 if base_issues else False,
            register_count=total_registers,
            issues=base_issues,
            stats={"errors": errs, "warnings": 0, "infos": 0, "registers": total_registers},
        )

    if not untagged_slots:
        final_issues = base_issues
    else:
        final_issues = []
        last_idx = 0
        for insert_idx, line_num, name, eq_type, unit, dtype, fc, action in untagged_slots:
            if insert_idx > last_idx:
                final_issues.extend(base_issues[last_idx:insert_idx])
                last_idx = insert_idx
            inferred = infer_lookup(name, eq_type)
            if (
                inferred
                and validate_tag_metrology(
                    inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=name
                ).is_valid
            ):
                final_issues.append(
                    DefinitionAuditIssue(
                        line=line_num,
                        severity="INFO",
                        code="UNTAGGED_VARIABLE",
                        field="Tag",
                        message=f"Line {line_num}: Untagged variable '{name}' matches SunPM tag '{inferred}'.",
                        suggestion=inferred,
                    )
                )
        if last_idx < len(base_issues):
            final_issues.extend(base_issues[last_idx:])

    errs = sum(1 for i in final_issues if i.severity == "ERROR")
    warns = sum(1 for i in final_issues if i.severity == "WARNING")
    infos = sum(1 for i in final_issues if i.severity == "INFO")

    return DefinitionAuditReport(
        filepath=filepath_str,
        is_valid=errs == 0,
        register_count=total_registers,
        issues=final_issues,
        stats={"errors": errs, "warnings": warns, "infos": infos, "registers": total_registers},
    )


def audit_definition_file(
    filepath: str | Path,
    strict_overlap: bool = False,
    strict_actions: bool = False,
    knowledge: DatasetKnowledge | None = None,
    *,
    _infer: Callable[[str, str], str] | None = None,
) -> DefinitionAuditReport:
    """Audit a WebdynSunPM definition CSV file for schema, tags, units, and actions."""
    p = Path(filepath)
    if not p.is_file():
        return DefinitionAuditReport(
            filepath=str(p),
            is_valid=False,
            register_count=0,
            issues=[
                DefinitionAuditIssue(
                    line=0,
                    severity="ERROR",
                    code="FILE_NOT_FOUND",
                    field="filepath",
                    message=f"Definition file not found: {p}",
                )
            ],
            stats={"errors": 1, "warnings": 0, "infos": 0, "registers": 0},
        )

    use_fast = _infer_is_unpatched(_infer) if _infer is None else False
    cache_key: tuple[Any, ...] | None = None
    kb_snapshot: DatasetKnowledge | None = None

    if use_fast:
        try:
            st = p.stat()
            kb_snapshot = knowledge if knowledge is not None else get_active_knowledge()
            cache_key = (
                os.path.normcase(os.path.abspath(os.fspath(p))),
                st.st_dev,
                st.st_ino,
                st.st_mtime_ns,
                st.st_size,
                strict_overlap,
                strict_actions,
                id(kb_snapshot),
                len(kb_snapshot.name_to_tag),
                kb_snapshot.total_registers_mined,
            )
            with _AUDIT_CACHE_LOCK:
                cached = _AUDIT_FILE_CACHE.get(cache_key)
                if cached is not None:
                    _AUDIT_FILE_CACHE.move_to_end(cache_key)
                    return _clone_audit_report(cached, str(p))
        except OSError:
            cache_key = None

    fp_str, total_registers, base_issues, untagged_slots, early_return = _audit_file_stage1(
        p,
        strict_overlap=strict_overlap,
        strict_actions=strict_actions,
        gen=_DEFAULT_GENERATOR,
    )

    if _infer is not None:
        infer_cb = _infer
    elif use_fast:
        explicit_kb = knowledge is not None
        active_kb = kb_snapshot if kb_snapshot is not None else get_active_knowledge()

        def infer_cb(name: str, eq_type: str) -> str:
            return _fast_infer_sunpm_tag(name, eq_type, active_kb, explicit_knowledge=explicit_kb)

    else:

        def infer_cb(name: str, eq_type: str) -> str:
            return infer_sunpm_tag(
                name,
                equipment_type=eq_type,
                knowledge=knowledge,
                get_active_knowledge_fn=get_active_knowledge,
            )

    report = _finalize_audit_report(
        fp_str,
        total_registers,
        base_issues,
        untagged_slots,
        infer_cb,
        early_return=early_return,
    )
    if cache_key is not None:
        with _AUDIT_CACHE_LOCK:
            _AUDIT_FILE_CACHE[cache_key] = _clone_audit_report(report, fp_str)
            _AUDIT_FILE_CACHE.move_to_end(cache_key)
            if len(_AUDIT_FILE_CACHE) > _AUDIT_CACHE_MAX:
                _AUDIT_FILE_CACHE.popitem(last=False)
    return report


def audit_definitions_directory(
    directory: str | Path,
    strict_overlap: bool = False,
    strict_actions: bool = False,
    knowledge: DatasetKnowledge | None = None,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> dict[str, DefinitionAuditReport]:
    """Batch audit all WebdynSunPM definition files inside a directory."""
    d_path = Path(directory)
    reports: dict[str, DefinitionAuditReport] = {}
    if not d_path.is_dir():
        return reports

    snapshot = knowledge if knowledge is not None else get_active_knowledge()
    infer_cb = infer_fn or infer_sunpm_tag
    csv_files = _fast_iter_csvs(d_path)
    if not csv_files:
        return reports

    if not _infer_is_unpatched(infer_fn):

        @lru_cache(maxsize=131072)
        def infer(name: str, equipment: str) -> str:
            return infer_cb(
                name,
                equipment_type=equipment,
                knowledge=snapshot,
            )

        for csv_file in csv_files:
            reports[str(csv_file)] = audit_definition_file(
                csv_file,
                strict_overlap=strict_overlap,
                strict_actions=strict_actions,
                knowledge=knowledge,
                _infer=infer,
            )
        return reports

    explicit_kb = knowledge is not None
    kb_sig = (id(snapshot), len(snapshot.name_to_tag), snapshot.total_registers_mined)

    # Probe stat-keyed cache first
    miss_entries: list[tuple[Path, tuple[Any, ...] | None]] = []

    def _probe(
        csv_file: Path,
    ) -> tuple[str, DefinitionAuditReport | None, tuple[Any, ...] | None]:
        fp_str = str(csv_file)
        try:
            st = csv_file.stat()
            ck: tuple[Any, ...] | None = (
                os.path.normcase(os.path.abspath(fp_str)),
                st.st_dev,
                st.st_ino,
                st.st_mtime_ns,
                st.st_size,
                strict_overlap,
                strict_actions,
                *kb_sig,
            )
        except OSError:
            ck = None
        if ck is not None:
            with _AUDIT_CACHE_LOCK:
                cached = _AUDIT_FILE_CACHE.get(ck)
                if cached is not None:
                    _AUDIT_FILE_CACHE.move_to_end(ck)
                    return fp_str, _clone_audit_report(cached, fp_str), ck
        return fp_str, None, ck

    if len(csv_files) >= 32:
        with ThreadPoolExecutor(max_workers=min(os.cpu_count() or 4, 8)) as tex:
            probes = list(tex.map(_probe, csv_files))
    else:
        probes = [_probe(f) for f in csv_files]

    for fp_str, cached_rep, ck in probes:
        if cached_rep is not None:
            reports[fp_str] = cached_rep
        else:
            miss_entries.append((Path(fp_str), ck))

    if not miss_entries:
        return reports

    # Stage 1: Parallel read/parse/schema/overlap/tagged-metrology across threads
    if len(miss_entries) >= 16:
        with ThreadPoolExecutor(max_workers=min(os.cpu_count() or 4, 12)) as tex:
            stage1_results = list(
                tex.map(
                    lambda item: _audit_file_stage1(
                        item[0],
                        strict_overlap=strict_overlap,
                        strict_actions=strict_actions,
                        gen=_DEFAULT_GENERATOR,
                    ),
                    miss_entries,
                )
            )
    else:
        stage1_results = [
            _audit_file_stage1(
                item[0],
                strict_overlap=strict_overlap,
                strict_actions=strict_actions,
                gen=_DEFAULT_GENERATOR,
            )
            for item in miss_entries
        ]

    # Collect unique (name, eq_type) pairs across all untagged rows
    unique_pairs: set[tuple[str, str]] = set()
    for _fp, _regs, _iss, untagged_slots, early in stage1_results:
        if not early:
            for _idx, _ln, name, eq_type, _u, _dt, _fc, _act in untagged_slots:
                unique_pairs.add((name, eq_type))

    inferred_map: dict[tuple[str, str], str] = {}
    if len(unique_pairs) >= 500:
        pair_list = list(unique_pairs)
        n_workers = min(os.cpu_count() or 4, 16)
        chunks = [(pair_list[i::n_workers], explicit_kb) for i in range(n_workers)]
        try:
            with ProcessPoolExecutor(
                max_workers=n_workers,
                initializer=_init_infer_worker,
                initargs=(snapshot if explicit_kb else None,),
            ) as pex:
                for sub in pex.map(_infer_worker_chunk, chunks):
                    for name, eq_type, tag in sub:
                        inferred_map[(name, eq_type)] = tag
        except Exception:
            inferred_map.clear()

    if len(inferred_map) < len(unique_pairs):
        for name, eq_type in unique_pairs:
            if (name, eq_type) not in inferred_map:
                inferred_map[(name, eq_type)] = _fast_infer_sunpm_tag(
                    name, eq_type, snapshot, explicit_knowledge=explicit_kb
                )

    def _lookup_inferred(name: str, eq_type: str) -> str:
        return inferred_map.get((name, eq_type), "")

    # Stage 2: Finalize reports and populate stat-keyed cache
    built_reports: dict[str, DefinitionAuditReport] = {}
    new_cache_items: list[tuple[tuple[Any, ...], DefinitionAuditReport]] = []
    for (_path, ck), (fp_str, total_regs, base_iss, untagged_slots, early) in zip(
        miss_entries, stage1_results, strict=True
    ):
        rep = _finalize_audit_report(
            fp_str,
            total_regs,
            base_iss,
            untagged_slots,
            _lookup_inferred,
            early_return=early,
        )
        built_reports[fp_str] = rep
        if ck is not None:
            new_cache_items.append((ck, _clone_audit_report(rep, fp_str)))

    if new_cache_items:
        with _AUDIT_CACHE_LOCK:
            for ck, cached_copy in new_cache_items:
                _AUDIT_FILE_CACHE[ck] = cached_copy
                _AUDIT_FILE_CACHE.move_to_end(ck)
                if len(_AUDIT_FILE_CACHE) > _AUDIT_CACHE_MAX:
                    _AUDIT_FILE_CACHE.popitem(last=False)

    # Preserve deterministic csv_files order in returned dict
    ordered_reports: dict[str, DefinitionAuditReport] = {}
    for csv_file in csv_files:
        fp_str = str(csv_file)
        if fp_str in reports:
            ordered_reports[fp_str] = reports[fp_str]
        elif fp_str in built_reports:
            ordered_reports[fp_str] = built_reports[fp_str]
    return ordered_reports


def auto_fix_definition_file(
    input_path: str | Path,
    output_path: str | Path | None = None,
    auto_tag: bool = True,
    normalize_legacy: bool = True,
    deduplicate: bool = True,
    *,
    infer_fn: Callable[..., str] | None = None,
) -> dict[str, int]:
    """Auto-repair legacy tags, missing canonical tags, and duplicate rows."""
    infer_cb = infer_fn or infer_sunpm_tag
    in_p = Path(input_path)
    out_p = Path(output_path) if output_path else in_p

    lines = _read_definition_csv_rows(in_p)
    if not lines:
        return {"tags_normalized": 0, "tags_inferred": 0, "duplicates_removed": 0}

    header = lines[0]
    detected_type = header[1].strip() if len(header) > 1 else "Inverter"

    counts = {"tags_normalized": 0, "tags_inferred": 0, "duplicates_removed": 0}
    new_lines: list[list[str]] = [header]
    seen_rows: set[tuple[str, str, str, str]] = set()
    seen_tags: set[str] = set()
    untagged_rows: list[list[str]] = []

    for row in lines[1:]:
        if len(row) < 7:
            new_lines.append(list(row))
            continue

        row_copy = list(row)
        fc = row_copy[1].strip() if len(row_copy) > 1 else ""
        addr = row_copy[2].strip() if len(row_copy) > 2 else ""
        dtype = row_copy[3].strip().upper() if len(row_copy) > 3 else ""
        var_name = row_copy[5].strip() if len(row_copy) > 5 else ""
        existing_tag = row_copy[6].strip()

        row_key = (fc, addr, dtype, var_name)
        if deduplicate and row_key in seen_rows:
            counts["duplicates_removed"] += 1
            continue
        seen_rows.add(row_key)

        if existing_tag:
            norm = normalize_tag_to_sunpm(existing_tag) if normalize_legacy else existing_tag
            if norm and norm not in seen_tags:
                row_copy[6] = norm
                seen_tags.add(norm)
                if norm != existing_tag:
                    counts["tags_normalized"] += 1
            elif (not normalize_legacy or norm == existing_tag) and existing_tag not in seen_tags:
                row_copy[6] = existing_tag
                seen_tags.add(existing_tag)
            else:
                row_copy[6] = ""
                if normalize_legacy and norm != existing_tag:
                    counts["tags_normalized"] += 1
        else:
            untagged_rows.append(row_copy)

        new_lines.append(row_copy)

    if auto_tag:
        for row_copy in untagged_rows:
            fc = row_copy[1].strip() if len(row_copy) > 1 else ""
            dtype = row_copy[3].strip() if len(row_copy) > 3 else ""
            var_name = row_copy[5].strip() if len(row_copy) > 5 else ""
            unit = row_copy[9].strip() if len(row_copy) > 9 else ""
            action = row_copy[10].strip() if len(row_copy) > 10 else ""
            inferred = infer_cb(
                variable_name=var_name,
                existing_tag="",
                equipment_type=detected_type,
                normalize_existing=normalize_legacy,
            )
            if inferred.startswith("CMD_") and not (fc in {"1", "3"} and action in {"0", "1"}):
                inferred = ""
            if (
                inferred
                and not validate_tag_metrology(
                    inferred, unit=unit, dtype=dtype, fc=fc, action=action, name=var_name
                ).is_valid
            ):
                inferred = ""
            if inferred and inferred not in seen_tags:
                row_copy[6] = inferred
                seen_tags.add(inferred)
                counts["tags_inferred"] += 1

    for seq_idx, row in enumerate(new_lines[1:], start=1):
        if row:
            row[0] = str(seq_idx)

    with staged_text_output(str(out_p)) as out_f:
        writer = csv.writer(out_f, delimiter=";", lineterminator="\r\n")
        writer.writerows(new_lines)

    return counts
