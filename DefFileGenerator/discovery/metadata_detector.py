"""
Source Document Metadata Detector for Autonomous Modbus Discovery.
Automatically detects manufacturer, equipment model, category, protocol transport,
firmware/hardware revisions, endianness hints, and serial parameters from raw
document text, filenames, worksheet names, and extracted register names.
"""

from __future__ import annotations

import re

from pydantic import BaseModel, Field

from DefFileGenerator.discovery.models import Endianness, ProtocolTransport

MAX_SCAN_CHARS = 40_000

MANUFACTURER_ALIASES: dict[str, str] = {
    "aiswei": "Solplanet",
    "solplanet": "Solplanet",
    "huawei": "Huawei",
    "sma solar": "SMA",
    "sma": "SMA",
    "sungrow": "Sungrow",
    "goodwe": "GoodWe",
    "foxess": "FoxESS",
    "fox ess": "FoxESS",
    "fox-ess": "FoxESS",
    "dyness": "Dyness",
    "cyberpower": "CyberPower",
    "cyber power": "CyberPower",
    "abb": "ABB",
    "solax power": "Solax",
    "solax": "Solax",
    "ginlong": "Solis",
    "solis": "Solis",
    "sofarsolar": "SofarSolar",
    "sofar solar": "SofarSolar",
    "sofar": "SofarSolar",
    "fronius": "Fronius",
    "kaco": "KACO",
    "schneider electric": "Schneider",
    "schneider": "Schneider",
    "socomec": "Socomec",
    "carlo gavazzi": "CarloGavazzi",
    "carlogavazzi": "CarloGavazzi",
    "alground": "Algodue",
    "algodue": "Algodue",
    "chint power": "ChintPower",
    "chint": "CHINT",
    "kipp & zonen": "KippZonen",
    "kippzonen": "KippZonen",
    "hukseflux": "Hukseflux",
    "webdyn": "Webdyn",
    "janitza": "Janitza",
    "eastron": "Eastron",
    "acrel": "Acrel",
    "lufft": "Lufft",
    "delta ohm": "DeltaOhm",
    "deltaohm": "DeltaOhm",
    "growatt": "Growatt",
    "deye": "Deye",
    "solaredge": "SolarEdge",
    "enphase": "Enphase",
    "victron": "Victron",
    "kostal": "Kostal",
    "pylontech": "Pylontech",
    "byd": "BYD",
    "iskra": "Iskra",
    "finder": "Finder",
    "ime": "IME",
}

CATEGORY_SIGNAL_WEIGHTS: dict[str, list[tuple[str, int]]] = {
    "Logger": [
        ("smartlogger", 5),
        ("ailogger", 5),
        ("ai-logger", 5),
        ("ezlogger", 5),
        ("datamanager", 5),
        ("data logger", 4),
        ("datalogger", 4),
        ("gateway", 3),
        ("passerelle", 3),
        ("webdynsun", 5),
    ],
    "Meter": [
        ("energy meter", 5),
        ("power meter", 5),
        ("smart meter", 5),
        ("power analyzer", 5),
        ("power analyser", 5),
        ("multimeter", 4),
        ("compteur", 4),
        ("analyseur", 4),
        ("dtsu666", 5),
        ("ddsu666", 5),
        ("sdm630", 5),
        ("sdm120", 5),
        ("em24", 4),
        ("em340", 4),
        ("umg", 4),
        ("diris", 4),
        ("mccb", 4),
        ("circuit breaker", 4),
        ("ct ratio", 3),
        ("pt ratio", 3),
        ("vt ratio", 3),
    ],
    "Battery": [
        ("battery", 4),
        ("batterie", 4),
        ("bess", 5),
        ("bms", 4),
        ("energy storage", 4),
        ("state of charge", 4),
        ("state of health", 4),
        ("cell voltage", 4),
        ("pack voltage", 4),
        ("rack voltage", 4),
        ("pylontech", 5),
        ("dyness", 4),
    ],
    "Sensor": [
        ("pyranometer", 5),
        ("pyranomètre", 5),
        ("weather station", 5),
        ("station météo", 5),
        ("irradiance", 4),
        ("anemometer", 5),
        ("wind speed", 3),
        ("ambient temp", 3),
        ("module temp", 3),
        ("smp10", 5),
        ("sr20", 5),
        ("rt1", 4),
    ],
    "Inverter": [
        ("inverter", 4),
        ("onduleur", 4),
        ("hybrid inverter", 5),
        ("string inverter", 5),
        ("photovoltaic", 3),
        ("mppt", 4),
        ("pv1", 3),
        ("pv2", 3),
        ("sun2000", 5),
        ("sg110cx", 5),
        ("h3-pro", 5),
        ("p3-h3", 5),
    ],
}

# Known model regex patterns ordered from most specific to generic
MODEL_PATTERNS: tuple[re.Pattern[str], ...] = (
    re.compile(r"\b(SUN2000-[A-Z0-9\-]+|SUN2000)\b", re.IGNORECASE),
    re.compile(r"\b(P3[-\s]?H3[-\s]?Pro|H3[-\s]?Pro|H3[-\s]?Smart|P3[-\s]?Smart)\b", re.IGNORECASE),
    re.compile(r"\b(D[DT]SU666(?:-[A-Z0-9]+)?)\b", re.IGNORECASE),
    re.compile(r"\b(NM8N(?:-[A-Z0-9]+)?)\b", re.IGNORECASE),
    re.compile(r"\b(CPS\s+SC[A-Z0-9\-/]+)\b", re.IGNORECASE),
    re.compile(r"\b(SG\d{2,4}[A-Z0-9\-]*)\b", re.IGNORECASE),
    re.compile(r"\b(SDM\d{3}[A-Z0-9\-]*)\b", re.IGNORECASE),
    re.compile(r"\b(UMG\s?\d{2,4}[A-Z0-9\-]*)\b", re.IGNORECASE),
    re.compile(r"\b(EM\d{2,3}[A-Z0-9\-]*)\b", re.IGNORECASE),
    re.compile(r"\b(SmartLogger\d{3,4}[A-Z0-9\-]*)\b", re.IGNORECASE),
    re.compile(r"\b(Ai-?Logger(?:\s?\d+[A-Z0-9\-]*)?)\b", re.IGNORECASE),
    re.compile(r"\b(SMP\d{1,2}|RT1|SR20)\b", re.IGNORECASE),
)

FIRMWARE_PATTERN = re.compile(
    r"(?<![a-z0-9])(?:firmware|fw|software|sw|protocol\s+version|version)"
    r"[\s_]*(?:rev(?:ision)?\.?|ver(?:sion)?\.?)?\s*[:=\-_]?\s*"
    r"(V?\d+(?:\.\d+){1,3}[A-Z0-9\-_]*|R\d+[A-Z0-9.\-_]*)(?![a-z0-9])",
    re.IGNORECASE,
)
FILENAME_VERSION_PATTERN = re.compile(
    r"(?<![A-Za-z0-9])(V\d+(?:[._]\d+){1,3}[A-Z0-9\-]*)(?![A-Za-z0-9])",
    re.IGNORECASE,
)
STANDALONE_VERSION_PATTERN = re.compile(
    r"(?<![A-Za-z0-9])(V\d+(?:\.\d+){1,3}[A-Z0-9\-]*)(?![A-Za-z0-9])",
    re.IGNORECASE,
)
HARDWARE_PATTERN = re.compile(
    r"(?<![a-z0-9])(?:hardware[\s_]*(?:rev(?:ision)?\.?|ver(?:sion)?\.?)?|"
    r"hw[\s_]*(?:rev(?:ision)?\.?|ver(?:sion)?\.?)?)\s*[:=\-_]?\s*"
    r"([A-Z0-9][A-Z0-9.\-_]*)",
    re.IGNORECASE,
)
BAUDRATE_PATTERN = re.compile(
    r"\b(4800|9600|19200|38400|57600|115200)\s*(?:bps|baud)?\b", re.IGNORECASE
)
SLAVE_ID_PATTERN = re.compile(
    r"(?:slave\s*(?:id|addr|address)|modbus\s*id|device\s*address)\s*[:=\-]?\s*(\d{1,3})\b",
    re.IGNORECASE,
)


def normalize_revision_token(token: str) -> str:
    """Normalizes hardware/firmware revision tokens for case-insensitive comparison."""
    cleaned = re.sub(
        r"^(?:hardware|hw|firmware|fw|software|sw|protocol\s+version|version|rev(?:ision)?|ver)\.?\s*[:=\-_]?\s*",
        "",
        token.strip(),
        flags=re.IGNORECASE,
    )
    cleaned = re.sub(r"^(?:rev(?:ision)?|ver)\.?\s*[:=\-_]?\s*", "", cleaned, flags=re.IGNORECASE)
    return re.sub(r"[\s_]+", ".", cleaned).strip(".-_ ").lower()


def extract_revision_tokens(
    text: str, *, allow_underscore_version: bool = False
) -> tuple[str | None, str | None]:
    """
    Extracts (hardware_revision, firmware_version) tokens from text or query strings.
    Handles patterns such as 'V1.18', 'V2.2', 'HW Rev B', 'FW R023', and 'Protocol Version: V1.02.00'.
    """
    if not text:
        return None, None

    hardware_revision: str | None = None
    remaining_text = text
    hw_match = HARDWARE_PATTERN.search(text)
    if hw_match:
        hardware_revision = hw_match.group(1).strip(" ._-") or None
        remaining_text = f"{text[: hw_match.start()]} {text[hw_match.end() :]}"

    firmware_version: str | None = None
    fw_match = FIRMWARE_PATTERN.search(remaining_text)
    if fw_match:
        firmware_version = fw_match.group(1).strip(" ._-") or None
    else:
        ver_pat = (
            FILENAME_VERSION_PATTERN if allow_underscore_version else STANDALONE_VERSION_PATTERN
        )
        ver_match = ver_pat.search(remaining_text)
        if ver_match:
            raw_ver = ver_match.group(1).strip(" ._-")
            if allow_underscore_version and "_" in raw_ver:
                raw_ver = raw_ver.replace("_", ".")
            firmware_version = raw_ver or None

    return hardware_revision, firmware_version


def strip_revision_tokens(text: str) -> str:
    """Removes extracted hardware/firmware revision phrases from a model/query string."""
    if not text:
        return ""
    stripped = HARDWARE_PATTERN.sub(" ", text)
    stripped = FIRMWARE_PATTERN.sub(" ", stripped)
    stripped = STANDALONE_VERSION_PATTERN.sub(" ", stripped)
    return re.sub(r"\s+", " ", stripped).strip(" -_:/")


class DocumentMetadata(BaseModel):
    """Structured equipment and protocol metadata detected from source documents."""

    manufacturer: str | None = None
    model: str | None = None
    category: str | None = None
    transport: ProtocolTransport = ProtocolTransport.MODBUS
    firmware_version: str | None = None
    hardware_revision: str | None = None
    default_endianness: Endianness | None = None
    address_base_hint: str | None = None
    sunspec_base_address: int | None = None
    baudrate: int | None = None
    slave_id: int | None = None
    detected_signals: list[str] = Field(default_factory=list)


def _match_manufacturer(text: str) -> str | None:
    lower = text.lower()
    for alias, canon in sorted(MANUFACTURER_ALIASES.items(), key=lambda item: -len(item[0])):
        pattern = rf"(?<![a-z0-9]){re.escape(alias)}(?![a-z0-9])"
        if re.search(pattern, lower):
            return canon
    return None


def _has_word(text: str, term: str) -> bool:
    return bool(re.search(rf"(?<![a-z0-9]){re.escape(term)}(?![a-z0-9])", text))


def _detect_category(
    combined_text: str, register_names: list[str] | None
) -> tuple[str | None, list[str]]:
    scores: dict[str, int] = {cat: 0 for cat in CATEGORY_SIGNAL_WEIGHTS}
    signals: list[str] = []
    lower_text = combined_text.lower()

    for category, weighted_keywords in CATEGORY_SIGNAL_WEIGHTS.items():
        for kw, weight in weighted_keywords:
            if _has_word(lower_text, kw):
                scores[category] += weight
                signals.append(f"cat:{category}={kw}")

    if register_names:
        joined_regs = " ".join(register_names[:200]).lower()
        if any(_has_word(joined_regs, k) for k in ("mppt", "pv1", "pv2", "string1")):
            scores["Inverter"] += 3
            signals.append("regs:Inverter=mppt/pv")
        if any(_has_word(joined_regs, k) for k in ("soc", "soh", "cell voltage", "bms")):
            scores["Battery"] += 3
            signals.append("regs:Battery=soc/bms")
        if any(_has_word(joined_regs, k) for k in ("irradiance", "pyranometer", "wind speed")):
            scores["Sensor"] += 3
            signals.append("regs:Sensor=irradiance/wind")
        if any(
            _has_word(joined_regs, k)
            for k in ("total active energy", "import active energy", "ct ratio")
        ):
            scores["Meter"] += 2
            signals.append("regs:Meter=energy/ct")

    best_cat, best_score = max(scores.items(), key=lambda item: item[1])
    if best_score <= 0:
        return None, signals
    return best_cat, signals


def detect_source_metadata(
    *,
    filename: str = "",
    text_sample: str = "",
    sheet_names: list[str] | None = None,
    register_names: list[str] | None = None,
) -> DocumentMetadata:
    """
    Infers manufacturer, model, category, protocol transport, revisions, and RS485 hints
    from document text, filename, worksheet names, and register names.
    """
    bounded_text = text_sample[:MAX_SCAN_CHARS]
    raw_stem = filename.rsplit(".", 1)[0] if filename else ""
    clean_filename = re.sub(r"[_\-]+", " ", raw_stem) if raw_stem else ""
    sheets_text = " ".join(sheet_names or [])
    combined_text = "\n".join(part for part in (clean_filename, bounded_text, sheets_text) if part)

    signals: list[str] = []

    # 1. Manufacturer detection (document text first, then filename/sheets)
    manufacturer = _match_manufacturer(bounded_text) or _match_manufacturer(
        f"{clean_filename} {sheets_text}"
    )
    if manufacturer:
        signals.append(f"manufacturer:{manufacturer}")

    # 2. Model detection (check raw filename stem before replacing hyphens with spaces)
    model: str | None = None
    for pat in MODEL_PATTERNS:
        m = pat.search(bounded_text) or pat.search(raw_stem) or pat.search(clean_filename)
        if m:
            model = re.sub(r"\s+", "-", m.group(1).strip())
            signals.append(f"model:{model}")
            break

    # 3. Category detection
    category, cat_signals = _detect_category(combined_text, register_names)
    signals.extend(cat_signals[:6])

    # 4. Firmware & hardware revision
    text_hw, text_fw = extract_revision_tokens(bounded_text)
    file_hw, file_fw = extract_revision_tokens(raw_stem, allow_underscore_version=True)
    firmware_version = text_fw or file_fw
    if firmware_version:
        signals.append(f"firmware:{firmware_version}")

    hardware_revision = text_hw or file_hw
    if hardware_revision:
        signals.append(f"hardware:{hardware_revision}")

    # 5. Protocol transport & SunSpec detection
    lower_all = combined_text.lower()
    transport = ProtocolTransport.MODBUS
    sunspec_base_address: int | None = None
    if re.search(r"\bsunspec\b|0x53756e53|\bsuns\b", lower_all):
        is_tcp = any(tok in lower_all for tok in ("modbus tcp", "modbus/tcp", "tcp/ip", "port 502"))
        transport = ProtocolTransport.SUNSPEC_TCP if is_tcp else ProtocolTransport.SUNSPEC_RTU
        sunspec_base_address = (
            40000 if "40000" in lower_all else (40001 if "40001" in lower_all else 40000)
        )
        signals.append(f"transport:{transport.value}")

    # 6. Endianness hint (only when unambiguous)
    default_endianness: Endianness | None = None
    has_le = bool(re.search(r"\b(?:cdab|little[\s\-]?endian|low\s+word\s+first)\b", lower_all))
    has_be = bool(re.search(r"\b(?:abcd|big[\s\-]?endian|high\s+word\s+first)\b", lower_all))
    if has_le and not has_be:
        default_endianness = Endianness.LITTLE_ENDIAN
        signals.append("endianness:LE")
    elif has_be and not has_le:
        default_endianness = Endianness.BIG_ENDIAN
        signals.append("endianness:BE")

    # 7. Addressing base hint
    address_base_hint: str | None = None
    if re.search(r"\b(?:0[\-\s]?based|protocol\s+address|pdu\s+address)\b", lower_all):
        address_base_hint = "0-based"
    elif re.search(r"\b(?:1[\-\s]?based|plc\s+address)\b", lower_all):
        address_base_hint = "1-based"

    # 8. RS485 serial parameters
    baudrate: int | None = None
    baud_match = BAUDRATE_PATTERN.search(bounded_text)
    if baud_match:
        baudrate = int(baud_match.group(1))
        signals.append(f"baudrate:{baudrate}")

    slave_id: int | None = None
    slave_match = SLAVE_ID_PATTERN.search(bounded_text)
    if slave_match:
        candidate_id = int(slave_match.group(1))
        if 1 <= candidate_id <= 247:
            slave_id = candidate_id
            signals.append(f"slave_id:{slave_id}")

    return DocumentMetadata(
        manufacturer=manufacturer,
        model=model,
        category=category,
        transport=transport,
        firmware_version=firmware_version,
        hardware_revision=hardware_revision,
        default_endianness=default_endianness,
        address_base_hint=address_base_hint,
        sunspec_base_address=sunspec_base_address,
        baudrate=baudrate,
        slave_id=slave_id,
        detected_signals=signals,
    )
