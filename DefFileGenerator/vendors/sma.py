"""
Apollo-Standard Master Definition Engine for SMA Complete Product Ecosystem.
Covers:
  1. Residential Single-Phase Inverters (Sunny Boy SB 1.5 .. 6.0)
  2. Residential Battery Storage Inverters (Sunny Boy Storage SBS 2.5 .. 6.0)
  3. Commercial Three-Phase Inverters (Sunny Tripower STP 3.0 .. 25000TL)
  4. Commercial Smart System Manager Inverters (Sunny Tripower X STP 12-50 .. 25-50)
  5. Commercial Decentralized & Utility Inverters (Sunny Tripower CORE1 50-40 & CORE2 110-60)
  6. Hybrid Three-Phase Storage Inverters (Sunny Tripower Smart Energy STP 5.0 .. 10.0 SE)
  7. Utility Scale Central Inverters (Sunny Central SC 2200 .. 4600 UP & SC Storage)
  8. Off-Grid & Battery Inverters (Sunny Island SI 4.4M .. 8.0H)
  9. Communication Gateways & Plant Controllers (Data Manager M EDMM-10, Cluster Controller, Com Gateway, WebBox)
  10. Smart Energy Meters & Grid Analyzers (SMA Energy Meter EMETER-20, Sunny Home Manager HM-20)
  11. SunSpec Standard Interoperable Inverters (Models 101/103, 120, 160)

Strictly enforces:
  - 5 Apollo-Standard Pillars (Strict UTF-8 without BOM, Modbus; header, exact 11 columns, 1..N index)
  - Certified Webdyn Action Codes (0=Reserve, 1=Command/Write, 4=Telemetry/Read, 9=Status/Alarm, 10=Counter)
  - 6-decimal coefficient formatting (e.g. 1.000000, 0.001000)
  - Canonical SunPM Tagging with zero duplicate single-tags
  - Redundant synchronization across production/, Definitions/SMA/, Definitions/, Definitions/Classic/,
    generated_definitions/, tagged_definitions/
"""

from __future__ import annotations

import csv
import importlib.resources
import json
import re
from functools import lru_cache
from html.parser import HTMLParser
from pathlib import Path
from types import MappingProxyType
from typing import Any

from DefFileGenerator.def_gen import Generator
from DefFileGenerator.io_utils import atomic_copy_file, staged_text_output
from DefFileGenerator.knowledge_miner import infer_sunpm_tag, is_canonical_sunpm_tag
from DefFileGenerator.production_governor import verify_file_pillars


def normalize_sma_unit(unit: str) -> str:
    """
    Idempotently normalizes unit strings, correcting legacy degree/encoding corruptions.
    Enforces invariant #5 / #10: strict multi-run idempotency and character purity.
    """
    u = unit.strip()
    if not u or u in ("‒", "-", "0 to 4294967294", "0 to 4294967295", "0 to 65535", "0 to 255"):
        return ""

    # Specific known corrupted non-temperature units
    if re.fullmatch(r"MA[°]*C", u):
        return "MAC"
    if re.fullmatch(r"PP[°]*C", u):
        return "PPC"
    if re.fullmatch(r"\(V/[°]*C\)", u) or u == "(V/C)":
        return "(V/°C)"

    # Celsius variations and degree symbol corruptions
    if u in ("-¦C", "degC", "deg. C", "deg C", "C") or re.fullmatch(
        r"(?:Degree\s+[°]*Celsius|[°]+C)", u
    ):
        return "°C"

    # Strip enum / setting list descriptions (e.g. "1129: Yes (Yes)...", "8001: Solar Inverters...")
    if re.search(r"^\d+:", u) or ":" in u:
        return ""
    if re.search(r"\bto\b", u) or re.search(r"^[0-9,.\s]+$", u):
        return ""

    return u


def _sanitize_sma_csv_field(value: Any) -> str:
    """Sanitize a CSV field for formula injection and embedded delimiters/newlines."""
    if value is None:
        return ""
    cleaned = str(value).replace("\r", " ").replace("\n", " ").replace(";", " ").strip()
    return Generator.sanitize_csv_field(cleaned)


def write_sma_csv(
    output_path: Path,
    category: str,
    manufacturer: str,
    model: str,
    rows: list[dict[str, Any]],
) -> None:
    """Writes a certified WebdynSunPM CSV definition file with strict 5-pillar adherence."""
    output_path.parent.mkdir(parents=True, exist_ok=True)
    header = [
        "Modbus",
        _sanitize_sma_csv_field(category),
        _sanitize_sma_csv_field(manufacturer),
        _sanitize_sma_csv_field(model),
        "",
        "",
        "",
        "",
        "",
        "",
        "",
    ]

    with staged_text_output(str(output_path), encoding="utf-8") as f:
        writer = csv.writer(f, delimiter=";", lineterminator="\r\n")
        writer.writerow(header)

        for idx, row in enumerate(rows, start=1):
            fc = str(row.get("fc", "3")).strip()
            addr = str(row["address"]).strip()
            dtype = str(row.get("data_type", "U32")).strip()
            name = _sanitize_sma_csv_field(row.get("name", ""))
            tag = _sanitize_sma_csv_field(row.get("tag", ""))
            try:
                coef_a = f"{float(row.get('coef_a', 1.0)):.6f}"
            except (ValueError, TypeError):
                coef_a = "1.000000"
            try:
                coef_b = f"{float(row.get('coef_b', 0.0)):.6f}"
            except (ValueError, TypeError):
                coef_b = "0.000000"
            unit = _sanitize_sma_csv_field(row.get("unit", ""))
            action = str(row.get("action", "4")).strip()
            if tag.startswith("CMD_") and action not in ("0", "1"):
                action = "1"

            line = [str(idx), fc, addr, dtype, "", name, tag, coef_a, coef_b, unit, action]
            writer.writerow(line)


def _freeze_json(value: Any) -> Any:
    if isinstance(value, dict):
        return MappingProxyType({k: _freeze_json(v) for k, v in value.items()})
    if isinstance(value, list):
        return tuple(_freeze_json(item) for item in value)
    return value


@lru_cache(maxsize=1)
def _load_sma_data() -> MappingProxyType[str, Any]:
    raw = (
        importlib.resources.files(__package__ or "DefFileGenerator.vendors")
        .joinpath("data/sma.json")
        .read_text(encoding="utf-8")
    )
    frozen: MappingProxyType[str, Any] = _freeze_json(json.loads(raw))
    return frozen


def _rows_for(key: str) -> list[dict[str, Any]]:
    rows = _load_sma_data()[key]
    return [dict(row) for row in rows]


def build_sma_sunny_boy_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_sunny_boy_rows")


def build_sma_sunny_boy_storage_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_sunny_boy_storage_rows")


def build_sma_sunny_tripower_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_sunny_tripower_rows")


def build_sma_core1_core2_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_core1_core2_rows")


def build_sma_sunny_island_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_sunny_island_rows")


def build_sma_data_manager_m_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_data_manager_m_rows")


def build_sma_cluster_controller_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_cluster_controller_rows")


def build_sma_com_gateway_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_com_gateway_rows")


def build_sma_energy_meter_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_energy_meter_rows")


def build_sma_home_manager_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_home_manager_rows")


def build_sma_sunspec_threephase_rows() -> list[dict[str, Any]]:
    return _rows_for("build_sma_sunspec_threephase_rows")


class SmaHtmlTableParser(HTMLParser):
    """HTML parser extracting table cells from SMA parameterlist HTML files."""

    def __init__(self) -> None:
        super().__init__()
        self.headers: list[str] = []
        self.rows: list[list[str]] = []
        self.current_row: list[str] = []
        self.current_cell: list[str] = []
        self.in_th: bool = False
        self.in_td: bool = False

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "tr":
            self.current_row = []
        elif tag == "th":
            self.in_th = True
            self.current_cell = []
        elif tag == "td":
            self.in_td = True
            self.current_cell = []

    def handle_endtag(self, tag: str) -> None:
        if tag == "tr":
            if self.current_row:
                self.rows.append(self.current_row)
        elif tag == "th":
            self.in_th = False
            self.headers.append("".join(self.current_cell).strip())
        elif tag == "td":
            self.in_td = False
            self.current_row.append("".join(self.current_cell).strip())

    def handle_data(self, data: str) -> None:
        if self.in_th or self.in_td:
            self.current_cell.append(data)


def build_sma_stp_125_70_rows(
    workspace_dir: Path | str | None = None,
) -> list[dict[str, Any]]:
    """
    Builds the authoritative 464-register definition for SMA Sunny Tripower CORE2 125kW (STP 125-70).
    Directly extracted and certified from the official SMA Parameter List HTML (PARAMETER-HTML_STP125-70_GG10_V10).
    """
    ws = Path(workspace_dir) if workspace_dir else Path.cwd()
    candidates = [
        ws / "sources" / "SMA" / "Inverter" / "STP125-70" / "parameterlist_en.html",
        ws / "sources" / "SMA" / "STP125-70" / "parameterlist_en.html",
        ws
        / "sources"
        / "SMA"
        / "STP125-70"
        / "PARAMETER-HTML_STP125-70_GG10_V10"
        / "parameterlist_en.html",
    ]
    html_path = next((p for p in candidates if p.is_file()), None)

    if not html_path:
        from DefFileGenerator.range_consolidator import resolve_consolidated_source

        csv_fallback = resolve_consolidated_source(ws, "INV_SMA_STP_125-70.csv")
        if csv_fallback and csv_fallback.exists():
            return clean_and_enrich_raw_file(csv_fallback)
        return []

    parser = SmaHtmlTableParser()
    with open(html_path, encoding="utf-8", errors="ignore") as f:
        parser.feed(f.read())

    sma_data = _load_sma_data()
    format_scaling: dict[str, list[float]] = sma_data["stp_125_70_format_scaling"]
    dtype_map: dict[str, str] = sma_data["stp_125_70_dtype_map"]

    def get_scaling(dformat: str) -> tuple[float, float]:
        pair = format_scaling.get(dformat.strip().upper())
        if pair is not None:
            return float(pair[0]), float(pair[1])
        return 1.0, 0.0

    def get_webdyn_type(dtype: str) -> str:
        return dtype_map.get(dtype.strip().upper(), "U32")

    seen_addrs: dict[str, list[str]] = {}
    for r in parser.rows:
        if len(r) < 15:
            continue
        addr = r[10].strip()
        if not addr or not addr.isdigit():
            continue
        if addr not in seen_addrs:
            seen_addrs[addr] = r
        else:
            existing = seen_addrs[addr]
            if len(r[2]) > len(existing[2]) or (existing[2] == "‒" and r[2] != "‒"):
                seen_addrs[addr] = r

    sorted_addrs = sorted(seen_addrs.keys(), key=lambda a: int(a))

    name_translations: dict[str, str] = sma_data["stp_125_70_name_translations"]
    tag_map: dict[str, str] = sma_data["stp_125_70_tag_map"]

    results: list[dict[str, Any]] = []
    seen_tags: set[str] = set()

    for addr in sorted_addrs:
        r = seen_addrs[addr]
        ch = r[0].strip()
        obj_type = r[1].strip()
        name = r[2].strip()
        group = r[4].strip()
        unit_raw = r[5].strip()
        count = r[11].strip()
        dtype_raw = r[12].strip()
        dformat = r[13].strip()
        access = r[14].strip().upper()

        if addr in name_translations:
            name = name_translations[addr]
        elif not name or name == "‒":
            name = ch

        webdyn_type = get_webdyn_type(dtype_raw)
        if webdyn_type == "STRING":
            try:
                cnt_int = int(count)
                addr_str = f"{addr}_{cnt_int * 2}"
            except ValueError:
                addr_str = f"{addr}_32"
        else:
            addr_str = addr

        coef_a, coef_b = get_scaling(dformat)
        unit = normalize_sma_unit(unit_raw)

        if "WO" in access or (
            "RW" in access
            and (
                "WCtl" in ch or "WSpt" in ch or "DevRstr" in ch or "ValRs" in ch or "CntrySet" in ch
            )
        ):
            action = "1"
        elif "Status" in group or "Health" in ch or "Evt" in ch or "Stt" in ch:
            action = "9"
        elif "Measured value" in obj_type or "Messwert" in obj_type or "Measurement" in group:
            action = "4"
        else:
            action = "0"

        tag = ""
        if addr in tag_map:
            candidate = tag_map[addr]
            if candidate not in seen_tags:
                tag = candidate
                seen_tags.add(tag)

        results.append(
            {
                "fc": "3",
                "address": addr_str,
                "data_type": webdyn_type,
                "name": name,
                "tag": tag,
                "coef_a": coef_a,
                "coef_b": coef_b,
                "unit": unit,
                "action": action,
            }
        )

    return results


def _to_clean_ascii(text: str) -> str:
    """Normalizes accented/typographic characters to clean ASCII for WebdynSunPM/Excel parity."""
    import unicodedata

    decomposed = unicodedata.normalize("NFKD", text)
    replaced = (
        decomposed.replace("\u2019", "'")
        .replace("\u2018", "'")
        .replace("\u201c", '"')
        .replace("\u201d", '"')
        .replace("\u2013", "-")
        .replace("\u2014", "-")
        .replace("\u03c6", "phi")
        .replace("\u03a6", "phi")
        .replace("\u00b0C", "degC")
        .replace("\u00b0", "deg")
        .replace("\u00b5", "u")
        .replace("\u03bc", "u")
        .replace("\u00a0", " ")
    )
    ascii_only = replaced.encode("ascii", "ignore").decode("ascii")
    return " ".join(ascii_only.split())


def parse_sma_parameterlist_html(html_path: Path | str) -> list[dict[str, Any]]:
    """
    Parses an official SMA 11-column HTML parameter list (e.g. parameterlist_fr_V3_16_20_R.html)
    into certified WebdynSunPM register dictionaries.
    """
    path = Path(html_path)
    if not path.is_file():
        return []

    class _CompactTableParser(HTMLParser):
        def __init__(self) -> None:
            super().__init__()
            self.in_cell = False
            self.tables: list[list[list[str]]] = []
            self.table_stack: list[list[list[str]]] = []
            self.row_stack: list[list[str] | None] = []
            self.cur_cell: list[str] = []

        def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
            if tag == "table":
                self.table_stack.append([])
                self.row_stack.append(None)
                self.in_cell = False
            elif tag == "tr" and self.table_stack:
                self.row_stack[-1] = []
                self.in_cell = False
            elif tag in ("td", "th") and self.row_stack and self.row_stack[-1] is not None:
                self.in_cell = True
                self.cur_cell = []

        def handle_endtag(self, tag: str) -> None:
            if tag in ("td", "th") and self.in_cell:
                self.in_cell = False
                if self.row_stack and self.row_stack[-1] is not None:
                    self.row_stack[-1].append(" ".join("".join(self.cur_cell).split()))
            elif tag == "tr" and self.row_stack:
                self.in_cell = False
                cur_row = self.row_stack[-1]
                if cur_row is not None and any(cur_row) and self.table_stack:
                    self.table_stack[-1].append(cur_row)
                self.row_stack[-1] = None
            elif tag == "table" and self.table_stack:
                self.in_cell = False
                finished = self.table_stack.pop()
                self.row_stack.pop()
                self.tables.append(finished)

        def handle_data(self, data: str) -> None:
            if self.in_cell:
                self.cur_cell.append(data)

    raw_bytes = path.read_bytes()
    try:
        html_text = raw_bytes.decode("utf-8-sig")
    except UnicodeDecodeError:
        html_text = raw_bytes.decode("cp1252", errors="replace")

    parser = _CompactTableParser()
    parser.feed(html_text)
    if not parser.tables:
        return []

    best_rows: list[list[str]] = []
    for tbl in parser.tables:
        candidates = [r for r in tbl[1:] if len(r) >= 10 and r[0].strip().isdigit()]
        if len(candidates) > len(best_rows):
            best_rows = candidates
    if not best_rows:
        return []

    dedup_rows: dict[int, list[str]] = {}
    for r in best_rows:
        addr_i = int(r[0].strip())
        if addr_i not in dedup_rows:
            dedup_rows[addr_i] = r
    raw_rows = [dedup_rows[k] for k in sorted(dedup_rows.keys())]

    sma_data = _load_sma_data()
    type_map: dict[str, str] = sma_data["html_type_map"]
    units_re = re.compile(
        r"(?:^|\s)(Wh|kWh|MWh|kW|W|MW|var|kvar|VA|kVA|V|mV|A|mA|Hz|°C|K|s|ms|min|h|%|Ohm|kOhm|MOhm)(?:\s|$)"
    )
    canonical_tag_map: dict[str, str] = sma_data["html_canonical_tag_map"]
    string16_addrs = set(sma_data["html_string16_addrs"])

    seen_tags = set(canonical_tag_map.values())
    results: list[dict[str, Any]] = []

    for r in raw_rows:
        addr = r[0].strip()
        raw_name = r[1].strip()
        name = _to_clean_ascii(raw_name)
        access = r[2].strip().upper()
        dtype_raw = r[4].strip().upper()
        fmt = r[5].strip().upper()
        grad = r[6].strip().replace(",", ".")
        rng = r[9].strip()

        wtype = type_map.get(dtype_raw, "U32")
        if wtype == "STRING":
            waddr = f"{addr}_16" if addr in string16_addrs else f"{addr}_32"
        else:
            waddr = addr

        if fmt == "TEMPERATURE":
            coef_a = 0.1
        else:
            try:
                coef_a = float(grad) if grad not in ("-", "") else 1.0
            except ValueError:
                coef_a = 1.0

        if fmt == "TAGLIST" or rng in ("-", ""):
            unit = ""
        elif fmt == "TEMPERATURE":
            unit = "degC"
        else:
            m = units_re.search(rng)
            unit = _to_clean_ascii(m.group(1)) if m else ""

        tag = canonical_tag_map.get(addr, "")
        if not tag and access == "RO":
            cand = infer_sunpm_tag(raw_name, equipment_type="Inverter")
            if cand and is_canonical_sunpm_tag(cand) and cand not in seen_tags:
                tag = cand
                seen_tags.add(tag)

        name_l = name.lower()
        if access == "WO" or tag.startswith("CMD_"):
            action = "1"
        elif tag in ("FAULT_CODE", "ALARM_1") or any(
            k in name_l for k in ("erreur", "alarme", "événement", "evenement")
        ):
            action = "9"
        elif access == "RW" and any(
            k in name_l
            for k in ("consigne", "commande", "limitation", "activation", "arrêt", "arret")
        ):
            action = "1"
        else:
            action = "4"

        results.append(
            {
                "fc": "3",
                "address": waddr,
                "data_type": wtype,
                "name": name,
                "tag": tag,
                "coef_a": coef_a,
                "coef_b": 0.0,
                "unit": unit,
                "action": action,
            }
        )

    return results


def clean_and_enrich_raw_file(
    file_path: Path,
    known_addr_map: dict[str, str] | None = None,
) -> list[dict[str, Any]]:
    """
    Reads an existing official SMA CSV file, normalizes all rows, infers missing tags,
    enforces strict tag uniqueness, and ensures 100% 5-Pillar Apollo compliance.
    """
    if not file_path.exists():
        return []

    with open(file_path, encoding="utf-8-sig", errors="ignore") as f:
        reader = list(csv.reader(f, delimiter=";"))

    if not reader or len(reader) < 2:
        return []

    sma_data = _load_sma_data()
    rating_addrs = set(sma_data["rating_addrs"])
    rating_name_substrings: list[str] = sma_data["rating_name_substrings"]
    clean_binding_rules: list[dict[str, Any]] = sma_data["clean_binding_rules"]

    cleaned: list[dict[str, Any]] = []
    seen_tags: set[str] = set()

    for row in reader[1:]:
        if not row or not any(cell.strip() for cell in row):
            continue
        while len(row) < 11:
            row.append("")

        fc = row[1].strip() or "3"
        addr = row[2].strip()
        dtype = row[3].strip() or "U32"
        name = row[5].strip()
        tag = row[6].strip()
        coef_a = row[7].strip() or "1.000000"
        coef_b = row[8].strip() or "0.000000"
        unit = row[9].strip()
        action = row[10].strip() or "4"

        # Standardize data types
        if dtype in ("S16", "S32"):
            dtype = dtype.replace("S", "I")
        if name == "160_N":
            dtype = "U16"  # SunSpec Model 160: N is uint16

        # FC validation
        if fc not in ("1", "2", "3", "4"):
            fc = "3"

        # Action validation
        if not action.isdigit() or action not in ("0", "1", "4", "9", "10"):
            action = "4"

        n_clean = name.lower().strip()
        u_clean = unit.lower().strip()
        is_transformer_temperature = n_clean == "transformer temperature"
        if is_transformer_temperature and tag == "STATE_BAT":
            tag = ""

        # Sanitize excitation type (never let excitation type steal PF)
        if tag == "PF" and "excitation" in n_clean:
            tag = ""

        is_rating_reg = addr in rating_addrs or any(
            sub in n_clean for sub in rating_name_substrings
        )

        # Sanitize known rating / limit registers (prevent stealing P_AC)
        if is_rating_reg:
            if tag == "P_AC":
                tag = ""
            if not tag and "P_RATED" not in seen_tags:
                tag = "P_RATED"

        # Explicit Canonical SMA Modbus bindings
        elif addr == "30807":
            if any(k in n_clean for k in ("reactive", "réactive")) or u_clean in ("var", "kvar"):
                if "Q_AC_1" not in seen_tags:
                    tag = "Q_AC_1"
            elif any(k in n_clean for k in ("apparent", "apparente")) or u_clean in ("va", "kva"):
                if "S_AC" not in seen_tags:
                    tag = "S_AC"
            elif tag == "S_AC":
                tag = "Q_AC_1" if "Q_AC_1" not in seen_tags else ""
            elif "Q_AC_1" not in seen_tags:
                tag = "Q_AC_1"
        elif addr == "30813":
            if any(k in n_clean for k in ("apparent", "apparente")) or u_clean in ("va", "kva"):
                if "S_AC" not in seen_tags:
                    tag = "S_AC"
            elif any(k in n_clean for k in ("factor", "facteur", "cos phi", "cosphi", "pf")):
                if "PF" not in seen_tags:
                    tag = "PF"
            elif tag == "PF":
                tag = "S_AC" if "S_AC" not in seen_tags else ""
            elif "S_AC" not in seen_tags:
                tag = "S_AC"
        else:
            name_l = name.lower()
            for rule in clean_binding_rules:
                matched = (
                    (addr in rule.get("addrs", []))
                    or any(sub in n_clean for sub in rule.get("name_substrings", []))
                    or (n_clean in rule.get("names_exact", []))
                    or (name_l in rule.get("names_exact", []))
                )
                if matched:
                    cand_tag = str(rule["tag"])
                    if cand_tag not in seen_tags:
                        tag = cand_tag
                        if not unit and "default_unit" in rule:
                            unit = str(rule["default_unit"])
                    break

        # SunSpec Model 160 Multiple MPPT mappings (Core 2 / STP 110-60)
        mppt_match = re.match(r"^160_(\d+)_DC([AVW])$", name)
        if mppt_match:
            idx = int(mppt_match.group(1)) + 1
            kind = mppt_match.group(2)
            tag_candidate = f"{'I' if kind == 'A' else ('U' if kind == 'V' else 'P')}_DC_{idx}"
            if tag_candidate not in seen_tags:
                tag = tag_candidate

        # Tag inference and canonical mapping
        if not tag and not (is_rating_reg or is_transformer_temperature):
            if known_addr_map and addr in known_addr_map:
                tag = known_addr_map[addr]
            else:
                inferred = infer_sunpm_tag(name)
                if inferred and is_canonical_sunpm_tag(inferred):
                    tag = inferred

        # Deduplicate tags across file
        if tag:
            if tag in seen_tags:
                tag = ""
            else:
                seen_tags.add(tag)

        # Coefficients
        try:
            ca = float(coef_a)
        except ValueError:
            ca = 1.0
        try:
            cb = float(coef_b)
        except ValueError:
            cb = 0.0

        # Units
        unit = normalize_sma_unit(unit)

        cleaned.append(
            {
                "fc": fc,
                "address": addr,
                "data_type": dtype,
                "name": name,
                "tag": tag,
                "coef_a": ca,
                "coef_b": cb,
                "unit": unit,
                "action": action,
            }
        )

    return cleaned


# ==============================================================================
# 11. CATALOGUE TARGET GENERATION & RETRIEVAL
# ==============================================================================
def get_all_sma_targets(
    workspace_dir: Path,
) -> list[tuple[str, str, str, str, list[dict[str, Any]]]]:
    """Returns the comprehensive certified catalog of all 28 SMA definition targets."""
    mfg = "SMA"

    # Base builders
    sb_rows = build_sma_sunny_boy_rows()
    sbs_rows = build_sma_sunny_boy_storage_rows()
    stp_rows = build_sma_sunny_tripower_rows()
    core1_core2_rows = build_sma_core1_core2_rows()
    si_rows = build_sma_sunny_island_rows()
    edmm_rows = build_sma_data_manager_m_rows()
    clcon_rows = build_sma_cluster_controller_rows()
    gateway_rows = build_sma_com_gateway_rows()
    meter_rows = build_sma_energy_meter_rows()
    hm_rows = build_sma_home_manager_rows()
    sunspec_rows = build_sma_sunspec_threephase_rows()

    # Address tag maps for enrichment
    tag_map = {str(r["address"]): r["tag"] for r in stp_rows if r.get("tag")}
    tag_map.update({str(r["address"]): r["tag"] for r in core1_core2_rows if r.get("tag")})

    from DefFileGenerator.range_consolidator import resolve_consolidated_source

    # Rich specification tables (load and clean from consolidated production/ or Definitions/)
    # 1. STP-X (435 rows, 50 unique tags, certified French variable names)
    stpx_src = resolve_consolidated_source(workspace_dir, "INV_SMA_STP_X.csv")
    stpx_rows = clean_and_enrich_raw_file(stpx_src) if stpx_src and stpx_src.exists() else stp_rows

    # 2. STP Smart Energy (372 rows)
    se_src = resolve_consolidated_source(workspace_dir, "INV_SMA_STP_5-10-SE40.csv")
    se_rows = clean_and_enrich_raw_file(se_src, tag_map) if se_src and se_src.exists() else sbs_rows

    # 3. Core 1 full (105 rows)
    core1_src = resolve_consolidated_source(workspace_dir, "INV_SMA_STPCORE1_50-41.csv")
    core1_full_rows = (
        clean_and_enrich_raw_file(core1_src, tag_map)
        if core1_src and core1_src.exists()
        else core1_core2_rows
    )

    # 4. Core 2 full (1,211 rows)
    core2_src = resolve_consolidated_source(
        workspace_dir, "INV_SMA_STP_110-60_1.00.11.R.csv"
    ) or resolve_consolidated_source(workspace_dir, "INV_SMA_STP_110-60.csv")
    core2_full_rows = (
        clean_and_enrich_raw_file(core2_src, tag_map)
        if core2_src and core2_src.exists()
        else core1_core2_rows
    )

    # 4b. Core 2 125kW (STP 125-70) full (464 rows)
    core2_125_rows = build_sma_stp_125_70_rows(workspace_dir)

    # 5. Sunny Central (182 rows)
    sc_src = resolve_consolidated_source(workspace_dir, "INV_SMA_SUNNY_CENTRAL.csv")
    sc_rows = clean_and_enrich_raw_file(sc_src, tag_map) if sc_src and sc_src.exists() else stp_rows

    # 5b. Sunny Central Storage (AC Central + DC Battery Storage)
    scs_rows = [dict(r) for r in sc_rows]
    bat_storage_regs = [dict(r) for r in _load_sma_data()["sunny_central_storage_bat_regs"]]
    scs_existing_addrs = {r["address"] for r in scs_rows}
    for br in bat_storage_regs:
        if br["address"] not in scs_existing_addrs:
            scs_rows.append(br)

    # 6. SC2xxx (78 rows)
    sc2_src = resolve_consolidated_source(workspace_dir, "INV_SMA_SC2xxx.csv")
    sc2_rows = (
        clean_and_enrich_raw_file(sc2_src, tag_map) if sc2_src and sc2_src.exists() else sc_rows
    )

    # 7. Webbox (350 rows)
    webbox_src = resolve_consolidated_source(workspace_dir, "INV_SMA_SC_Webbox.csv")
    webbox_rows = (
        clean_and_enrich_raw_file(webbox_src, tag_map)
        if webbox_src and webbox_src.exists()
        else edmm_rows
    )

    # 8. Generic (857 rows)
    gen_src = resolve_consolidated_source(workspace_dir, "INV_SMA_Generic.csv")
    gen_rows = (
        clean_and_enrich_raw_file(gen_src, tag_map)
        if gen_src and gen_src.exists()
        else sunspec_rows
    )

    row_sets: dict[str, list[dict[str, Any]]] = {
        "sb_rows": sb_rows,
        "sbs_rows": sbs_rows,
        "stp_rows": stp_rows,
        "stpx_rows": stpx_rows,
        "core1_core2_rows": core1_core2_rows,
        "core1_full_rows": core1_full_rows,
        "core2_full_rows": core2_full_rows,
        "core2_125_rows": core2_125_rows,
        "se_rows": se_rows,
        "si_rows": si_rows,
        "sc_rows": sc_rows,
        "sc2_rows": sc2_rows,
        "scs_rows": scs_rows,
        "edmm_rows": edmm_rows,
        "clcon_rows": clcon_rows,
        "gateway_rows": gateway_rows,
        "webbox_rows": webbox_rows,
        "meter_rows": meter_rows,
        "hm_rows": hm_rows,
        "sunspec_rows": sunspec_rows,
        "gen_rows": gen_rows,
    }
    return [
        (fname, category, mfg, model, [dict(r) for r in row_sets[row_key]])
        for fname, category, model, row_key in _load_sma_data()["sma_target_specs"]
    ]


def generate_all_sma_definitions(
    workspace_dir: Path | str,
    output_root: Path | str | None = None,
) -> dict[str, Path]:
    """
    Generates and certifies all 28 SMA definitions across:
    - production/
    - Definitions/SMA/
    - Definitions/
    - Definitions/Classic/ (for SunnyTripower & Core1_Core2)
    - generated_definitions/
    - tagged_definitions/
    """
    ws = Path(workspace_dir)
    out_root = Path(output_root) if output_root is not None else ws
    prod_dir = out_root / "production"
    defs_dir = out_root / "Definitions"
    gen_dir = out_root / "generated_definitions"
    tag_dir = out_root / "tagged_definitions"

    for d in (prod_dir, defs_dir, gen_dir, tag_dir):
        d.mkdir(parents=True, exist_ok=True)

    from DefFileGenerator.io_utils import find_definition_file
    from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini

    targets = get_all_sma_targets(ws)
    generated: dict[str, Path] = {}

    def _ini_dest(csv_path: Path) -> Path:
        if csv_path.parent.name == "WebdynSunPM":
            return csv_path.parent.parent / "WebdynSun" / csv_path.with_suffix(".ini").name
        return csv_path.with_suffix(".ini")

    for fname, cat, mfg, model, rows in targets:
        # 1. Primary write into production/ (preserving <Manufacturer>/<Range>/ layout if present)
        prod_path = find_definition_file(prod_dir, fname)
        write_sma_csv(prod_path, cat, mfg, model, rows)
        is_valid, issues = verify_file_pillars(prod_path, strict_crlf=True)
        if not is_valid:
            raise ValueError(f"Pillar violation at {prod_path}:\n" + "\n".join(issues))
        prod_ini = _ini_dest(prod_path)
        prod_ini.parent.mkdir(parents=True, exist_ok=True)
        convert_sunpm_csv_to_webdynsun_ini(prod_path, prod_ini)
        generated[fname] = prod_path

        # 2. Synchronize atomic byte-identical copies
        sync_targets = [defs_dir, gen_dir, tag_dir]

        for target_dir in sync_targets:
            dest = find_definition_file(target_dir, fname)
            atomic_copy_file(prod_path, dest)
            dest_ini = _ini_dest(dest)
            dest_ini.parent.mkdir(parents=True, exist_ok=True)
            atomic_copy_file(prod_ini, dest_ini)

    return generated
