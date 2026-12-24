"""Certified Industrial I/O, Relays, Gateways & EVSE definitions (Wave 6).

Covers primary manufacturer documentation archived in ``sources/``:
- Waveshare Modbus RTU Modules (5 official Wiki HTMLs):
  Relay 8CH, Analog Input 8CH, IO 8CH, Relay 16CH, Relay 32CH
- Teltonika Networks (3 official Wiki HTMLs):
  RUT241, RUT956, TRB145
- Moxa ioLogik E1200 Series (``Moxa_ioLogik_E1200_User_Manual.pdf``):
  E1210, E1212, E1213, E1214, E1240, E1241, E1260, E1262
- go-e (``go-eCharger_API_v2_modbus-en.md``, ``go-eController_modbus-en.md``)
- Ingeteam Rapid Fusion EVSE (``Modbus_Map_Rapid_Fusion_EN.xlsx``)
"""

from __future__ import annotations

import hashlib
import io
import json
import re
from html.parser import HTMLParser
from pathlib import Path
from tempfile import TemporaryDirectory
from typing import Any, NamedTuple

import openpyxl
import pdfplumber

from DefFileGenerator.def_gen import CSVHeaderConfig, Generator
from DefFileGenerator.extractor import _check_excel_archive, _read_excel_data
from DefFileGenerator.io_utils import staged_bytes_output, staged_text_output
from DefFileGenerator.versioning import update_range_versions
from DefFileGenerator.webdynsun_ini import convert_sunpm_csv_to_webdynsun_ini


class IoPoint(NamedTuple):
    address: int
    fc: int
    name: str
    dtype: str
    size: int = 1
    gain: float = 1.0
    unit: str = ""
    tag: str = ""


class IoProfileSpec(NamedTuple):
    vendor: str
    range_name: str
    eq_type: str
    source_rel: str
    description: str
    model_hint: str = ""


IO_EVSE_SPECS: tuple[IoProfileSpec, ...] = (
    IoProfileSpec(
        "Waveshare",
        "Modbus_RTU_Relay_8CH",
        "OTH",
        "sources/Waveshare/Waveshare_Modbus_RTU_Relay.html",
        "Waveshare 8-CH Modbus RTU Relay Module",
    ),
    IoProfileSpec(
        "Waveshare",
        "Modbus_RTU_Analog_Input_8CH",
        "SEN",
        "sources/Waveshare/Waveshare_Modbus_RTU_Analog_Input_8CH.html",
        "Waveshare 8-CH Modbus RTU Analog Input Module",
    ),
    IoProfileSpec(
        "Waveshare",
        "Modbus_RTU_IO_8CH",
        "OTH",
        "sources/Waveshare/Waveshare_Modbus_RTU_IO_8CH.html",
        "Waveshare 8-CH Modbus RTU Digital I/O Module",
    ),
    IoProfileSpec(
        "Waveshare",
        "Modbus_RTU_Relay_16CH",
        "OTH",
        "sources/Waveshare/Waveshare_Modbus_RTU_Relay_16CH.html",
        "Waveshare 16-CH Modbus RTU Relay Module",
    ),
    IoProfileSpec(
        "Waveshare",
        "Modbus_RTU_Relay_32CH",
        "OTH",
        "sources/Waveshare/Waveshare_Modbus_RTU_Relay_32CH.html",
        "Waveshare 32-CH Modbus RTU Relay Module",
    ),
    IoProfileSpec(
        "Teltonika",
        "RUT241",
        "COM",
        "sources/Teltonika/Teltonika_RUT241_Monitoring_via_Modbus.html",
        "Teltonika RUT241 Industrial Cellular Router (Modbus TCP)",
    ),
    IoProfileSpec(
        "Teltonika",
        "RUT956",
        "COM",
        "sources/Teltonika/Teltonika_RUT956_Monitoring_via_Modbus.html",
        "Teltonika RUT956 Industrial Cellular Router (Modbus TCP)",
    ),
    IoProfileSpec(
        "Teltonika",
        "TRB145",
        "COM",
        "sources/Teltonika/Teltonika_TRB145_Monitoring_via_Modbus.html",
        "Teltonika TRB145 Industrial LTE Gateway (Modbus RTU/TCP)",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1210",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1210 16-DI Remote Ethernet I/O",
        model_hint="E1210",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1212",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1212 8-DI 8-DIO Remote Ethernet I/O",
        model_hint="E1212",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1213",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1213 8-DI 4-DO 4-DIO Remote Ethernet I/O",
        model_hint="E1213",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1214",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1214 6-DI 6-Relay Remote Ethernet I/O",
        model_hint="E1214",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1240",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1240 8-AI Remote Ethernet I/O",
        model_hint="E1240",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1241",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1241 4-AO Remote Ethernet I/O",
        model_hint="E1241",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1260",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1260 6-RTD Remote Ethernet I/O",
        model_hint="E1260",
    ),
    IoProfileSpec(
        "Moxa",
        "ioLogik_E1262",
        "OTH",
        "sources/Moxa/Moxa_ioLogik_E1200_User_Manual.pdf",
        "Moxa ioLogik E1262 8-Thermocouple Remote Ethernet I/O",
        model_hint="E1262",
    ),
    IoProfileSpec(
        "go-e",
        "go_eCharger_API_v2",
        "OTH",
        "sources/go-e/go-eCharger_API_v2_modbus-en.md",
        "go-eCharger V3/V4/Pro Modbus TCP API v2 (FC 03/04/16)",
    ),
    IoProfileSpec(
        "go-e",
        "go_eController",
        "MET",
        "sources/go-e/go-eController_modbus-en.md",
        "go-eController Energy Meter Modbus TCP (FC 03/04)",
    ),
    IoProfileSpec(
        "Ingeteam",
        "Rapid_Fusion_EVSE",
        "OTH",
        "sources/Ingeteam/Modbus_Map_Rapid_Fusion_EN.xlsx",
        "Ingeteam Rapid Fusion DC Fast Charger EVSE",
    ),
)


def _clean_cell(val: Any) -> str:
    if val is None:
        return ""
    return re.sub(r"\s+", " ", str(val)).strip()


def _clean_name(raw: str, max_len: int = 64) -> str:
    txt = re.sub(r"\s+", " ", raw).strip().replace(";", ",")
    if len(txt) > max_len:
        txt = txt[:max_len].rstrip(" ,-_")
    return txt


def _dedupe_and_sort(points: list[IoPoint]) -> tuple[IoPoint, ...]:
    by_fc_addr: dict[tuple[int, int], IoPoint] = {}
    used_names: set[str] = set()
    used_tags: set[str] = set()
    for pt in sorted(points, key=lambda p: (p.fc, p.address, p.name)):
        if pt.address < 0 or pt.address > 65535:
            continue
        if (pt.fc, pt.address) in by_fc_addr:
            continue
        overlap = any(
            existing.fc == pt.fc
            and existing.address < pt.address < existing.address + existing.size
            for existing in by_fc_addr.values()
        ) or any((pt.fc, pt.address + off) in by_fc_addr for off in range(1, pt.size))
        if overlap:
            continue
        name = pt.name
        if name in used_names:
            name = f"{name[:55]}_{pt.address}"
        used_names.add(name)
        tag = pt.tag
        if tag:
            if tag in used_tags:
                tag = ""
            else:
                used_tags.add(tag)
        by_fc_addr[(pt.fc, pt.address)] = pt._replace(name=name, tag=tag)
    return tuple(by_fc_addr.values())


class _HtmlTableParser(HTMLParser):
    def __init__(self) -> None:
        super().__init__()
        self.tables: list[list[list[str]]] = []
        self._cur_tbl: list[list[str]] | None = None
        self._cur_row: list[str] | None = None
        self._cur_cell: list[str] | None = None

    def handle_starttag(self, tag: str, attrs: list[tuple[str, str | None]]) -> None:
        if tag == "table":
            self._cur_tbl = []
        elif tag == "tr" and self._cur_tbl is not None:
            self._cur_row = []
        elif tag in ("td", "th") and self._cur_row is not None:
            self._cur_cell = []

    def handle_endtag(self, tag: str) -> None:
        if tag in ("td", "th") and self._cur_cell is not None and self._cur_row is not None:
            self._cur_row.append(_clean_cell("".join(self._cur_cell)))
            self._cur_cell = None
        elif tag == "tr" and self._cur_row is not None and self._cur_tbl is not None:
            if any(self._cur_row):
                self._cur_tbl.append(self._cur_row)
            self._cur_row = None
        elif tag == "table" and self._cur_tbl is not None:
            if self._cur_tbl:
                self.tables.append(self._cur_tbl)
            self._cur_tbl = None

    def handle_data(self, data: str) -> None:
        if self._cur_cell is not None:
            self._cur_cell.append(data)


# ---------------------------------------------------------------------------
# 1. Waveshare Wiki HTMLs
# ---------------------------------------------------------------------------
def _parse_waveshare(html_path: Path) -> tuple[IoPoint, ...]:
    tp = _HtmlTableParser()
    tp.feed(html_path.read_text(encoding="utf-8", errors="replace"))
    points: list[IoPoint] = []
    for tbl in tp.tables:
        if not tbl or not tbl[0] or "Address (HEX)" not in tbl[0][0]:
            continue
        for row in tbl[1:]:
            if len(row) < 5:
                continue
            addr_raw = row[0]
            desc = _clean_name(row[1])
            fc_raw = row[4]
            if not desc:
                continue
            if "0x04" in fc_raw or "3x" in addr_raw:
                fc = 4
            elif "0x03" in fc_raw or "4x" in addr_raw:
                fc = 3
            elif "0x02" in fc_raw or "1x" in addr_raw:
                fc = 2
            elif "0x01" in fc_raw:
                fc = 1
            else:
                continue

            m_range = re.search(
                r"(?:0x|[134]x)([0-9a-fA-F]{4})[….~\-]+(?:0x|[134]x)([0-9a-fA-F]{4})",
                addr_raw,
            )
            if m_range:
                start = int(m_range.group(1), 16)
                end = int(m_range.group(2), 16)
                if 0 <= start <= end and (end - start) <= 64:
                    for offset in range(end - start + 1):
                        points.append(
                            IoPoint(
                                start + offset, fc, _clean_name(f"{desc} CH{offset + 1}"), "U16"
                            )
                        )
                continue

            m_single = re.search(r"(?:0x|[134]x)([0-9a-fA-F]{4})", addr_raw)
            if m_single:
                points.append(IoPoint(int(m_single.group(1), 16), fc, desc, "U16"))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 2. Teltonika Wiki HTMLs
# ---------------------------------------------------------------------------
def _parse_teltonika(html_path: Path) -> tuple[IoPoint, ...]:
    tp = _HtmlTableParser()
    tp.feed(html_path.read_text(encoding="utf-8", errors="replace"))
    points: list[IoPoint] = []
    if not tp.tables:
        return ()
    for row in tp.tables[0][1:]:
        if len(row) < 5 or not row[1].isdigit() or not row[3].isdigit():
            continue
        name = _clean_name(row[0])
        addr = int(row[1])
        size = int(row[3])
        rep = row[4].lower()
        if "text" in rep or "ascii" in rep or size not in (1, 2):
            continue
        if size == 2:
            dtype = "I32" if ("signed" in rep and "unsigned" not in rep) else "U32"
        else:
            dtype = "I16" if ("signed" in rep and "unsigned" not in rep) else "U16"
        points.append(IoPoint(addr, 3, name, dtype, size=size))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 3. Moxa ioLogik E1200 Appendices
# ---------------------------------------------------------------------------
def _parse_moxa_e1200(pdf_path: Path, model_hint: str) -> tuple[IoPoint, ...]:
    points: list[IoPoint] = []
    collecting = False
    with pdfplumber.open(str(pdf_path)) as pdf:
        for pno in range(85, min(105, len(pdf.pages))):
            txt = pdf.pages[pno].extract_text() or ""
            m_hdr = re.search(r"ioLogik (E12\d{2}) Modbus Address and Register", txt)
            if m_hdr:
                collecting = m_hdr.group(1) == model_hint
            elif "ioLogik E1200 EtherNet/IP Map" in txt:
                collecting = False
            if not collecting:
                continue

            for tbl in pdf.pages[pno].extract_tables():
                for row in tbl:
                    if not row or len(row) < 6:
                        continue
                    param = _clean_cell(row[0])
                    addr_raw = _clean_cell(row[2])
                    pt_type = _clean_cell(row[3]).upper()
                    if not param or not addr_raw.isdigit() or param.lower().startswith("parameter"):
                        continue
                    addr = int(addr_raw)
                    if "COIL" in pt_type:
                        fc, dtype, size = 1, "U16", 1
                    elif "INPUT" in pt_type and "REGISTER" not in pt_type:
                        fc, dtype, size = 2, "U16", 1
                    elif "HOLDING" in pt_type:
                        fc = 3
                        len_raw = _clean_cell(row[5]).lower()
                        size = (
                            2
                            if ("2 word" in len_raw or "dword" in len_raw or "float" in len_raw)
                            else 1
                        )
                        dtype = "U32" if size == 2 else "U16"
                    elif "INPUT" in pt_type:
                        fc = 4
                        len_raw = _clean_cell(row[5]).lower()
                        size = (
                            2
                            if ("2 word" in len_raw or "dword" in len_raw or "float" in len_raw)
                            else 1
                        )
                        dtype = "U32" if size == 2 else "U16"
                    else:
                        continue
                    points.append(IoPoint(addr, fc, _clean_name(param), dtype, size=size))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 4. go-e Markdown Tables
# ---------------------------------------------------------------------------
def _parse_goe_md(md_path: Path, is_controller: bool) -> tuple[IoPoint, ...]:
    points: list[IoPoint] = []
    dt_map = {
        "uint16_t": ("U16", 1),
        "uint16": ("U16", 1),
        "int16_t": ("I16", 1),
        "int16": ("I16", 1),
        "uint32_t": ("U32", 2),
        "uint32": ("U32", 2),
        "int32_t": ("I32", 2),
        "int32": ("I32", 2),
        "float32": ("F32", 2),
        "float": ("F32", 2),
        "float64": ("F64", 4),
    }
    for raw_ln in md_path.read_text(encoding="utf-8").splitlines():
        if not raw_ln.strip().startswith("|"):
            continue
        cells = [_clean_cell(c) for c in raw_ln.strip().strip("|").split("|")]
        if len(cells) < 4:
            continue
        # Extract first zero-based "(N)" address from col 0
        m_addr = re.search(r"\((\d+)\)", cells[0])
        if not m_addr:
            continue
        addr = int(m_addr.group(1))
        if is_controller:
            reg_type, dt_raw, name_raw = cells[1].lower(), cells[2].lower(), cells[3]
        else:
            name_raw, reg_type, dt_raw = cells[1], cells[2].lower(), cells[3].lower()
        if dt_raw not in dt_map:
            continue
        dtype, size = dt_map[dt_raw]
        fc = 4 if "input" in reg_type else 3
        name = _clean_name(re.sub(r"[*`]", "", name_raw))
        if not name:
            continue
        points.append(IoPoint(addr, fc, name, dtype, size=size))
    return _dedupe_and_sort(points)


# ---------------------------------------------------------------------------
# 5. Ingeteam Rapid Fusion EVSE XLSX
# ---------------------------------------------------------------------------
def _parse_ingeteam_rapid_fusion(xlsx_path: Path) -> tuple[IoPoint, ...]:
    points: list[IoPoint] = []
    raw_bytes = _read_excel_data(str(xlsx_path))
    _check_excel_archive(raw_bytes)
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    try:
        ws = wb.active
        for row in ws.iter_rows(min_row=1, values_only=True):
            if not row or len(row) < 8:
                continue
            name_raw = _clean_cell(row[4])
            addr_raw = row[5]
            len_raw = row[6]
            fmt_raw = _clean_cell(row[7]).lower()
            if not isinstance(addr_raw, (int, float)) or not isinstance(len_raw, (int, float)):
                continue
            addr = int(addr_raw)
            size = int(len_raw)
            if size not in (1, 2) or not name_raw:
                continue
            if "float" in fmt_raw:
                dtype, size = "F32", 2
            elif "int32" in fmt_raw and "uint" not in fmt_raw:
                dtype, size = "I32", 2
            elif "uint32" in fmt_raw:
                dtype, size = "U32", 2
            elif "int16" in fmt_raw and "uint" not in fmt_raw:
                dtype, size = "I16", 1
            else:
                dtype, size = "U16", 1
            points.append(IoPoint(addr, 4, _clean_name(name_raw), dtype, size=size))
    finally:
        wb.close()
    return _dedupe_and_sort(points)


def extract_profile_points(root: Path, spec: IoProfileSpec) -> tuple[IoPoint, ...]:
    src = root / spec.source_rel
    if not src.is_file():
        raise FileNotFoundError(f"Missing archived source: {src}")
    if spec.vendor == "Waveshare":
        return _parse_waveshare(src)
    if spec.vendor == "Teltonika":
        return _parse_teltonika(src)
    if spec.vendor == "Moxa":
        return _parse_moxa_e1200(src, spec.model_hint)
    if spec.vendor == "go-e":
        return _parse_goe_md(src, is_controller=(spec.range_name == "go_eController"))
    if spec.vendor == "Ingeteam":
        return _parse_ingeteam_rapid_fusion(src)
    raise ValueError(f"Unsupported Wave 6 vendor: {spec.vendor}")


class IoEvseUpsEngine:
    """Deterministic generator for Wave 6 Industrial I/O, Gateways & EVSE definitions."""

    def __init__(self, root: Path) -> None:
        self.root = root

    def generate_all(self, output_root: Path | None = None) -> dict[str, Path]:
        target_root = output_root or (self.root / "production")
        generated: dict[str, Path] = {}
        gen = Generator()
        category_map = {"SEN": "Sensor", "COM": "Logger", "MET": "Meter", "OTH": "Other"}

        for spec in IO_EVSE_SPECS:
            points = extract_profile_points(self.root, spec)
            if not points:
                raise ValueError(f"No points extracted for {spec.vendor}/{spec.range_name}")
            rows: list[dict[str, Any]] = []
            for pt in points:
                coef_a = (
                    f"{pt.gain:.6f}".rstrip("0").rstrip(".")
                    if pt.gain != int(pt.gain)
                    else str(int(pt.gain))
                )
                rows.append(
                    {
                        "Info1": str(pt.fc),
                        "Info2": str(pt.address),
                        "Info3": pt.dtype,
                        "Info4": "",
                        "Name": pt.name,
                        "Tag": pt.tag,
                        "CoefA": coef_a,
                        "CoefB": "0",
                        "Unit": pt.unit,
                        "Action": "0",
                    }
                )
            cfg = CSVHeaderConfig(
                manufacturer=spec.vendor,
                model=spec.range_name,
                protocol="Modbus",
                category=category_map.get(spec.eq_type, "Other"),
            )
            range_dir = target_root / spec.vendor / spec.range_name
            sunpm_dir = range_dir / "WebdynSunPM"
            sun_dir = range_dir / "WebdynSun"
            sunpm_dir.mkdir(parents=True, exist_ok=True)
            sun_dir.mkdir(parents=True, exist_ok=True)

            csv_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.csv"
            csv_path = sunpm_dir / csv_name
            with TemporaryDirectory() as tmp_dir:
                tmp_csv = Path(tmp_dir) / csv_name
                gen.write_output_csv(tmp_csv, rows, config=cfg)
                with staged_bytes_output(str(csv_path)) as fp:
                    fp.write(tmp_csv.read_bytes())

            src_path = self.root / spec.source_rel
            src_bytes = src_path.read_bytes()
            versions_path = range_dir / "VERSIONS.json"
            versions_payload = {
                "schema_version": "1.0",
                "manufacturer": spec.vendor,
                "range": spec.range_name,
                "sources": [
                    {
                        "filename": src_path.name,
                        "size_bytes": len(src_bytes),
                        "sha256": hashlib.sha256(src_bytes).hexdigest(),
                    }
                ],
                "description": spec.description,
            }
            with staged_text_output(str(versions_path)) as fp:
                fp.write(json.dumps(versions_payload, indent=2) + "\n")

            ini_name = f"{spec.eq_type}_{spec.vendor}_{spec.range_name}_Generic.ini"
            ini_path = sun_dir / ini_name
            with TemporaryDirectory() as tmp_ini_dir:
                tmp_ini = Path(tmp_ini_dir) / ini_name
                convert_sunpm_csv_to_webdynsun_ini(csv_path, tmp_ini)
                with staged_bytes_output(str(ini_path)) as fp:
                    fp.write(tmp_ini.read_bytes())

            update_range_versions(range_dir)
            generated[f"{spec.vendor}/{spec.range_name}"] = csv_path
        return generated
