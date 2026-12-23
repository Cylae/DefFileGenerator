"""Generate deterministic wiring-overview illustrations for every production range.

These are catalog navigation and topology illustrations — not pinout authority.
Exact terminal assignments, voltage ratings, and UART settings remain in the
manufacturer source manuals and the certified definition files.
"""

from __future__ import annotations

import csv
import hashlib
import os
import re
import textwrap
from concurrent.futures import ProcessPoolExecutor
from functools import lru_cache
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
PRODUCTION = ROOT / "production"
OUTPUT = ROOT / "docs" / "images" / "ranges"
SIZE = (1200, 700)

# Curated verified transport hints for Ethernet / Modbus TCP :502 equipment families.
TCP_VENDORS = {
    "shelly",
    "keba",
    "hypercharger",
    "alpitronic",
    "sigenergy",
    "x7",
    "marsrenewable",
    "solarlog",
    "victron",
    "advantech",
    "wago",
    "beckhoff",
    "elgris",
    "meteocontrol",
    "enphase",
    "teltonika",
    "moxa",
    "stiebeletron",
    "nibe",
    "go-e",
}

TCP_MODEL_HINTS = (
    "tcp",
    "port502",
    "ethernet",
    "logger",
    "smartlogger",
    "datamanager",
    "clustercontroller",
    "g_max",
    "g-max",
    "localcontroller",
    "sigenstor",
    "pro_3em",
    "kecontact",
    "terra_ac",
    "lc300",
    "gen24",
    "tauro",
    "smartmeter_ts",
    "sunny_tripower",
    "core1",
    "core2",
    "sunny_central",
    "sunny_boy_storage",
    "neteco",
    "vsn",
    "ccgx",
    "cerbo",
    "envoy",
    "bluelog",
    "pac3200",
    "pac4200",
    "umg604",
    "umg509",
    "umg512",
    "sicam",
    "pro_em_50",
    "e1242",
    "rutx11",
    "rut241",
    "rut956",
    "trb145",
    "isg_",
    "go_echarger",
    "go_econtroller",
    "savecair",
    "s1155",
    "f2040",
    "smo_s40",
    "rapid_fusion",
)

# Verified commissioning notes drawn directly from archived manuals & official vendor docs.
VENDOR_NOTES: dict[str, str] = {
    "abb": "Terra AC: poll >=1 reg every 30-90s (watchdog). ACS580 EFB: RS-485 9600 8N1 (400001 -> 0).",
    "alphaess": "SMILE-T30: RS-485 9600 8N1 · FC 03 Big-Endian ABCD · Unique Slave ID.",
    "carlogavazzi": "RS-485 9600 8N1 · B(+)/A(-)/GND · Fit 120 Ohm EOL resistor on last meter.",
    "chint": "9600 bps 8N1 · Pin 2=A(+), Pin 1=B(-) · Verify CT ratio & current polarity.",
    "circutor": "Verify CT S2 earth rule: earth S2 on ITF (5A), NEVER earth S2 on MC (0.25A)!",
    "cyberpower": "RS-485 RTU only (no ASCII) · 9600 bps 8N1 · 1/8 UL transceiver · FC 03/04.",
    "danfoss": "VLT FC: RS-485 9600 8N1 · 0-based PDU · Params mapped as (param * 10) - 1.",
    "deltaohm": "19200 bps 8E1 (shared weather bus) · RS-485 2-wire + 12-24 VDC PSU.",
    "dent": "PowerScout 3037: RS-485 9600/19200 8N1 · Offset = 40001+ minus 40001 · FC 03.",
    "dyness": "Isolate Port 502 on WebdynSunPM LAN1 OT VLAN · RTU 9600/19200 8N1 option.",
    "eastron": "RS-485 9600 8N1 · Pin 14=A(+), 13=B(-), 12=GND · FC 04 IEEE 754 F32 ABCD.",
    "ee_elektronik": "EE210: RS-485 9600 8E1 (EVEN) · F32 CDAB at 0x19 or I16 (1:100) at 0x12C.",
    "finder": "7M24/7M38: RS-485 9600/19200 8N1 · Verify CT ratio & terminal polarity.",
    "foxess": "G-MAX: TCP :502 FC 02/03/04 · P3/H3 Pro: RS-485 9600 8N1 or Ethernet TCP.",
    "fronius": "SunSpec TCP :502 (Meter ID 240 / Inv ID 1) or RS-485 9600 8N1 · Big-Endian.",
    "go-e": "LAN1 TCP :502 · Unit ID 1 · Enable Modbus in app · Writes require FC 16 (no FC 06).",
    "goodwe": "RS-485 9600 8N1 daisy-chain (120 Ohm EOL) or LAN1 TCP :502 via SEC1000/EzLogger.",
    "growatt": "RS-485 9600 8N1 · A(+)/B(-) · FC 04 telemetry + FC 03 settings · Unique IDs.",
    "hager": "ECR140D/ECR380D/ECR180T: RS-485 9600/19200 8N1 · FC 03 at 0xB000..0xB080.",
    "huawei": "SmartLogger TCP :502 on LAN1 or SUN2000 direct RS-485 9600 8N1 daisy-chain.",
    "hukseflux": "19200 bps 8E1 · Compatible on Serial 1 weather bus · Verify Slave ID first.",
    "hypercharger": "LAN1 TCP :502 · Enable ModBus in WebUI + reset · FC 04 Big-Endian blocks.",
    "hyxi": "Default 115200 bps 8N1 — isolate on dedicated serial port (never mix 9600!).",
    "janitza": "RS-485: use Lapp Li2YCY(TP) cable (no CAT!) + 120 Ohm EOL, or LAN1 TCP :502.",
    "kaco": "SunSpec TCP :502 (Base 40001, 0-based wire PDU) or RS-485 9600 8N1 (ID 1..99).",
    "kamstrup": "MULTICAL 403/603/803: RTU 9600 8N1 or TCP :502 · 0-based hex addr · IEEE F32.",
    "keba": "LAN1 TCP :502 · Unit ID 255 · Set DIP DSW1.3=ON & reboot · Poll interval >0.5s.",
    "kippzonen": "19200 bps 8E1 · Yellow=B(+), Grey=A(-) · Assign unique IDs before bus wiring!",
    "kostal": "PIKO CI requires 19200 bps 8N2 (2 stop bits!) — isolate from 8N1 devices!",
    "lambrecht": "RS-485 19200 8E1 · Big-Endian FC 04 (30001+) & FC 03 (40050+) · -9999=Error.",
    "legrand": "RS-485 9600/19200 8N1 · Set Modbus timeout >=500 ms on CS141M / EMDX3.",
    "lovato": "DMG: RS-485 9600/19200 8N1 or TCP :502 · Wire addr = Table Hex - 1 · FC 04.",
    "lufft": "19200 bps 8N1 · Dedicated 24 VDC DIN PSU (>=35 W required for heated WS10).",
    "marsrenewable": "LAN1 OT VLAN TCP :502 · Configure separate devices per Slave ID (247 / 1 / 2..N).",
    "mitsubishielectric": "FR-E800: RS-485 9600/19200 8E1 (Pr.549=1) or TCP :502 · FC 03 0-based.",
    "moxa": "ioLogik E1200: LAN1 TCP :502 · Default Unit ID 1 · FC 01/02/03/04.",
    "nibe": "S-Series: LAN1 TCP :502 (enable menu 7.5.9) · FC 04 input & FC 03 holding.",
    "orno": "OR-WE-514/515: RS-485 9600 8N1 · FC 03 Big-Endian · Hex PDU 0x0130+ & 0xA000+.",
    "panasonic": "KW8M: Pin 10 (E) is NOT GND — jumper 10<->9 ONLY for 120 Ohm EOL termination!",
    "schneider": "Verify exact UART framing (9600/19200, 8E1 vs 8N1) & parity per meter/inverter.",
    "shelly": "LAN1 Ethernet TCP :502 · FC 04 EM (31000+) / Switch (33000+) · CDAB Word-Swap!",
    "siemens": "SENTRON PAC / SICAM: LAN1 TCP :502 or RS-485 9600/19200 · Verify CT shorting block.",
    "sigenergy": "LAN1 OT VLAN TCP :502 · Plant Slave ID 247 · FC 04 (30000+) & FC 03 (40000+).",
    "sma": "LAN1 Speedwire TCP :502 · Unit ID 3 (Inverter) / 1-2 (EDMM) / 126 (SunSpec).",
    "smappee": "RS-485 38400/115200 8N1 · ID 61 · FC 03 CRITICAL: Low-Word-First (F32_W/I32_W)!",
    "socomec": "DIRIS/COUNTIS: RS-485 9600/19200/38400 8N1 or LAN1 TCP :502 · Verify CT polarity.",
    "sofar": "RS-485 9600 8N1 · Unique Modbus IDs (1..32 per bus) · Fit 120 Ohm EOL on last unit.",
    "solaredge": "Default 115200 bps 8N1 (isolate from 9600 bus!) or LAN1 SunSpec TCP :502.",
    "solax": "RS-485 9600/19200 8N1 · Verify exact RJ45 Pin 4/5 or Pin 7/8 pair per generation.",
    "solis": "RS-485 9600 8N1 · Mandatory >300 ms inter-frame gap between WebdynSunPM polls!",
    "solplanet": "Ai-Logger LAN1 TCP :502 or Inverter RS-485 9600 8N1 · Static LAN1 IP recommended.",
    "stiebeletron": "ISG: LAN1 TCP :502 · 1-based ISG addr -> 0-based PDU (addr - 1) · FC 03/04.",
    "sungrow": "Logger1000/3000 TCP :502 (ID 247) or RS-485 9600 8N1 · Do NOT poll iHomeManager.",
    "systemair": "SAVE / SAVECair: RS-485 9600 8N1 or IAM TCP :502 · FC 03/04.",
    "teltonika": "RUT/TRB: LAN1 TCP :502 · FC 03 0-based addr · 32-bit Big-Endian.",
    "vaisala": "WXT530: RS-485 19200 8N1 (or 8E1) · Verify SDI-12/Modbus mode & heater PSU.",
    "waveshare": "Modbus RTU Relay/AI/IO: RS-485 9600 8N1 · FC 01/02/03/04 hex PDU 0x0000+.",
    "webdyn": "WebdynSunPM / Sens'IO: 2-wire RS-485 requires Tx+<->Rx+ and Tx-<->Rx- jumpers.",
    "x7": "LAN1 OT VLAN TCP :502 · Slave ID 1 · FC 02 cabinet safety DI + FC 03/04 BMS.",
}

DEVICE_LABELS = {
    "INV": "Inverter / Power Plant",
    "INVERTER": "Inverter / Power Plant",
    "MET": "Smart Energy Meter",
    "METER": "Smart Energy Meter",
    "BAT": "BESS / Battery Storage",
    "BATTERY": "BESS / Battery Storage",
    "SEN": "Weather / Irradiance Sensor",
    "SENSOR": "Weather / Irradiance Sensor",
    "COM": "Gateway / Plant Controller",
    "COMMUNICATION": "Gateway / Plant Controller",
    "GATEWAY": "Gateway / Plant Controller",
    "IO": "I/O Acquisition Module",
    "OTH": "EVSE / Auxiliary Equipment",
    "OTHER": "EVSE / Auxiliary Equipment",
}


def _canonical_category(header_category: str, stem: str) -> str:
    raw = header_category.strip().upper()
    if raw in DEVICE_LABELS:
        if raw in ("SEN", "SENSOR"):
            return "SENSOR"
        if raw in ("MET", "METER"):
            return "METER"
        if raw in ("INV", "INVERTER"):
            return "INVERTER"
        if raw in ("BAT", "BATTERY"):
            return "BATTERY"
        if raw in ("COM", "COMMUNICATION", "GATEWAY"):
            return "COM"
        if raw == "IO":
            return "IO"
        return "OTHER"
    prefix = stem.split("_", 1)[0].upper()
    if prefix == "SEN":
        return "SENSOR"
    if prefix == "MET":
        return "METER"
    if prefix == "INV":
        return "INVERTER"
    if prefix == "BAT":
        return "BATTERY"
    if prefix == "COM":
        return "COM"
    return "OTHER"


@lru_cache(maxsize=32)
def font(size: int, bold: bool = False) -> ImageFont.FreeTypeFont | ImageFont.ImageFont:
    candidates = (
        r"C:\Windows\Fonts\segoeuib.ttf" if bold else r"C:\Windows\Fonts\segoeui.ttf",
        r"C:\Windows\Fonts\arialbd.ttf" if bold else r"C:\Windows\Fonts\arial.ttf",
    )
    for candidate in candidates:
        path = Path(candidate)
        if path.exists():
            return ImageFont.truetype(str(path), size)
    return ImageFont.load_default()


def safe_name(relative: Path) -> str:
    value = "__".join(relative.with_suffix("").parts)
    value = re.sub(r"[^A-Za-z0-9._-]+", "_", value)
    digest = hashlib.sha1(value.encode("utf-8"), usedforsecurity=False).hexdigest()[:10]
    return f"{value[:90].rstrip('_')}_{digest}.png"


def _normalize_key(text: str) -> str:
    return re.sub(r"[^a-z0-9]+", "", text.lower())


def _detect_transport(
    manufacturer: str, model: str, device_type: str, rows: list[list[str]], rel_posix: str
) -> str:
    header_blob = " ".join(cell.upper() for row in rows[:8] for cell in row)
    if "TCP" in header_blob or "PORT 502" in header_blob or "PORT502" in header_blob:
        return "TCP"

    vendor_key = _normalize_key(manufacturer)
    path_lower = f"{manufacturer} {model} {rel_posix}".lower()
    if vendor_key in TCP_VENDORS:
        return "TCP"
    if any(hint in path_lower for hint in TCP_MODEL_HINTS):
        return "TCP"
    if device_type.upper() in ("SEN", "SENSOR"):
        return "SENSOR_RS485"
    return "RS485"


def _draw_node_box(
    draw: ImageDraw.ImageDraw,
    box: tuple[int, int, int, int],
    title: str,
    subtitle: str,
    header_bg: str,
    accent: str,
    badge_text: str,
    lines: list[tuple[str, str]],
) -> None:
    x1, y1, x2, y2 = box
    draw.rounded_rectangle(box, radius=16, fill="#ffffff", outline="#1e293b", width=3)
    draw.rounded_rectangle((x1, y1, x2, y1 + 58), radius=16, fill=header_bg)
    draw.rectangle((x1, y1 + 38, x2, y1 + 58), fill=header_bg)
    draw.rectangle((x1, y1 + 56, x2, y1 + 60), fill=accent)
    draw.text((x1 + 18, y1 + 12), title[:26], fill="#ffffff", font=font(22, True))
    draw.text((x1 + 18, y1 + 70), subtitle[:34], fill="#1e3a8a", font=font(15, True))

    # Pill badge
    draw.rounded_rectangle(
        (x1 + 18, y1 + 98, x2 - 18, y1 + 126),
        radius=8,
        fill="#f1f5f9",
        outline="#cbd5e1",
        width=1,
    )
    draw.text((x1 + 28, y1 + 103), badge_text[:34], fill="#334155", font=font(13, True))

    y_cursor = y1 + 146
    for label, color in lines:
        draw.rounded_rectangle(
            (x1 + 18, y_cursor, x2 - 18, y_cursor + 34),
            radius=6,
            fill="#f8fafc",
            outline=color,
            width=2,
        )
        draw.text((x1 + 30, y_cursor + 7), label[:32], fill="#0f172a", font=font(14, True))
        y_cursor += 46
        if y_cursor + 34 > y2 - 12:
            break


def _draw_tcp_corridor(draw: ImageDraw.ImageDraw) -> None:
    # Central managed OT switch
    sx1, sy1, sx2, sy2 = 505, 250, 695, 396
    # Link Webdyn LAN1 -> OT Switch
    draw.line((360, 323, sx1, 323), fill="#ffffff", width=12)
    draw.line((360, 323, sx1, 323), fill="#2563eb", width=6)
    draw.ellipse((352, 315, 368, 331), fill="#2563eb", outline="#0f172a", width=2)
    draw.text((385, 294), "LAN1 CAT6", fill="#1e40af", font=font(15, True))

    # Link OT Switch -> Target Equipment
    draw.line((sx2, 323, 840, 323), fill="#ffffff", width=12)
    draw.line((sx2, 323, 840, 323), fill="#2563eb", width=6)
    draw.ellipse((832, 315, 848, 331), fill="#2563eb", outline="#0f172a", width=2)
    draw.text((714, 294), "TCP Port 502", fill="#1e40af", font=font(15, True))

    # Switch card
    draw.rounded_rectangle(
        (sx1, sy1, sx2, sy2), radius=14, fill="#1d4ed8", outline="#0f172a", width=3
    )
    draw.text((sx1 + 26, sy1 + 22), "OT LAN Switch", fill="#ffffff", font=font(19, True))
    draw.text((sx1 + 24, sy1 + 56), "Isolated OT VLAN", fill="#dbeafe", font=font(14, True))
    draw.text((sx1 + 24, sy1 + 80), "Static IP Subnet", fill="#bfdbfe", font=font(14))
    draw.text((sx1 + 24, sy1 + 104), "Modbus TCP :502", fill="#fde68a", font=font(14, True))

    # Top WAN segregation banner
    draw.rounded_rectangle(
        (435, 168, 765, 224), radius=10, fill="#fef2f2", outline="#ef4444", width=2
    )
    draw.text((454, 177), "OT Segregation Best Practice", fill="#991b1b", font=font(14, True))
    draw.text((454, 198), "Keep LAN1 (:502) isolated from LAN2 WAN", fill="#7f1d1d", font=font(13))

    # Bottom Ethernet cable specs banner
    draw.rounded_rectangle(
        (435, 424, 765, 480), radius=10, fill="#eff6ff", outline="#60a5fa", width=2
    )
    draw.text(
        (454, 433), "CAT5e / CAT6 Shielded RJ45 (<=100 m)", fill="#1e3a8a", font=font(14, True)
    )
    draw.text((454, 454), "Assign static IP or DHCP reservation", fill="#1e40af", font=font(13))


def _draw_rs485_corridor(draw: ImageDraw.ImageDraw, include_power: bool) -> None:
    if include_power:
        wires = [
            ("#dc2626", 242, "Power + (12-24 VDC fused)"),
            ("#0f172a", 296, "Power 0V / GND"),
            ("#d97706", 352, "RS-485 Data + (Tx+<->Rx+)"),
            ("#475569", 408, "RS-485 Data - (Tx-<->Rx-)"),
            ("#059669", 462, "Common / Shield (1-pt earth)"),
        ]
        y_plus, y_minus = 352, 408
    else:
        wires = [
            ("#d97706", 272, "RS-485 Data + (Tx+<->Rx+ bridge)"),
            ("#475569", 344, "RS-485 Data - (Tx-<->Rx- bridge)"),
            ("#059669", 416, "Signal Common / Shield (1-pt earth)"),
        ]
        y_plus, y_minus = 272, 344

    for color, y, label in wires:
        draw.line((360, y, 840, y), fill="#ffffff", width=11)
        draw.line((360, y, 840, y), fill=color, width=5)
        draw.ellipse((352, y - 7, 368, y + 7), fill=color, outline="#0f172a", width=2)
        draw.ellipse((832, y - 7, 848, y + 7), fill=color, outline="#0f172a", width=2)
        draw.text((394, y - 24), label, fill="#0f172a", font=font(15, True))

    # Clean 120 Ohm EOL resistor symbol across Data+ and Data- near equipment end
    rx = 778
    draw.line((rx, y_plus, rx, y_minus), fill="#16a34a", width=3)
    mid_y = (y_plus + y_minus) // 2
    draw.rounded_rectangle(
        (rx - 14, mid_y - 16, rx + 14, mid_y + 16),
        radius=4,
        fill="#dcfce7",
        outline="#15803d",
        width=2,
    )
    draw.text((rx - 86, mid_y - 9), "120 Ohm", fill="#166534", font=font(13, True))

    # Top bus cabling banner (strictly above wires!)
    draw.rounded_rectangle(
        (392, 160, 808, 210), radius=10, fill="#f0fdf4", outline="#22c55e", width=2
    )
    draw.text(
        (410, 169),
        "Shielded Twisted Pair (AWG22-24, 120 Ohm) · Daisy-Chain",
        fill="#166534",
        font=font(14, True),
    )
    draw.text(
        (410, 189),
        "Never star-wire RS-485 · Fit 120 Ohm EOL at bus ends only",
        fill="#14532d",
        font=font(12),
    )


def render(csv_path: Path, output: Path, production_root: Path | None = None) -> None:
    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.reader(handle, delimiter=";"))
    header = rows[0] if rows else []
    raw_category = header[1].strip() if len(header) > 1 and header[1].strip() else ""
    device_type = _canonical_category(raw_category, csv_path.stem)
    manufacturer = header[2].strip() if len(header) > 2 and header[2].strip() else "Unknown"
    model = header[3].strip() if len(header) > 3 and header[3].strip() else csv_path.stem

    registers = [row for row in rows[1:] if len(row) >= 4 and row[0].strip().isdigit()]
    # WebdynSunPM 11-column schema: col 0=Index, col 1=Info1 (FC 1..4), col 2=Info2 (Address), col 6=Tag
    fcs = sorted(
        {
            f"FC {int(row[1].strip()):02d}"
            for row in registers
            if len(row) > 1 and row[1].strip().isdigit() and 1 <= int(row[1].strip()) <= 16
        }
    )
    fc_summary = " / ".join(fcs[:4]) if fcs else "FC 03 / FC 04"
    tagged_count = sum(1 for row in registers if len(row) > 6 and row[6].strip())
    has_ini = (csv_path.parent.parent / "WebdynSun" / f"{csv_path.stem}.ini").is_file()

    root_dir = production_root if production_root is not None else PRODUCTION
    try:
        rel_posix = csv_path.relative_to(root_dir).as_posix()
    except ValueError:
        rel_posix = csv_path.name
    transport = _detect_transport(manufacturer, model, device_type, rows, rel_posix)
    transport_label = (
        "Modbus TCP / Ethernet (:502)"
        if transport == "TCP"
        else (
            "RS-485 Weather Bus + DC Power"
            if transport == "SENSOR_RS485"
            else "Modbus RTU / RS-485 2-Wire"
        )
    )
    device_label = DEVICE_LABELS.get(device_type, "Modbus Field Equipment")

    image = Image.new("RGB", SIZE, "#edf2f7")
    draw = ImageDraw.Draw(image)

    # Subtle CAD blueprint grid
    for x in range(0, SIZE[0], 40):
        draw.line((x, 0, x, SIZE[1]), fill="#dce5ef", width=1)
    for y in range(0, SIZE[1], 40):
        draw.line((0, y, SIZE[0], y), fill="#dce5ef", width=1)

    # Header bar
    draw.rounded_rectangle((20, 18, 1180, 112), radius=18, fill="#0f172a")
    draw.rectangle((20, 18, 30, 112), fill="#f59e0b")
    title = f"WebdynSunPM  <->  {manufacturer} {model}"
    draw.text((48, 32), title[:62], fill="#ffffff", font=font(26, True))
    draw.text(
        (50, 72),
        f"{device_label}  ·  {transport_label}  ·  Catalog topology overview",
        fill="#cbd5e1",
        font=font(16),
    )

    # Transport pill in header right
    pill_color = (
        "#2563eb"
        if transport == "TCP"
        else ("#d97706" if transport == "SENSOR_RS485" else "#059669")
    )
    pill_text = (
        "MODBUS TCP :502"
        if transport == "TCP"
        else ("RS-485 + DC PSU" if transport == "SENSOR_RS485" else "MODBUS RTU RS-485")
    )
    draw.rounded_rectangle((964, 38, 1160, 80), radius=20, fill=pill_color)
    draw.text((985, 49), pill_text, fill="#ffffff", font=font(15, True))

    # Left WebdynSunPM box (y = 148..496 — strictly clear of bottom strip!)
    if transport == "TCP":
        left_lines = [
            ("LAN1: Static OT IP (Port 502)", "#2563eb"),
            ("LAN2 / 4G: SCADA Uplink", "#64748b"),
            ("Protocol: Modbus TCP Master", "#1d4ed8"),
            ("Store & Forward: Micro-SD", "#0f172a"),
        ]
        right_lines = [
            ("RJ45 Ethernet (Modbus :502)", "#2563eb"),
            (f"Profile: {device_type} ({len(registers)} regs)", "#059669"),
            (f"Active FCs: {fc_summary[:20]}", "#7c3aed"),
            ("Verify IP & Unit ID in WebUI", "#d97706"),
        ]
    elif transport == "SENSOR_RS485":
        left_lines = [
            ("+12-24 VDC External DIN PSU", "#dc2626"),
            ("Power 0V / GND Reference", "#0f172a"),
            ("Serial 1: Tx+<->Rx+ (Data +)", "#d97706"),
            ("Serial 1: Tx-<->Rx- (Data -)", "#475569"),
            ("RS-485 COM / 1-pt Shield", "#059669"),
        ]
        right_lines = [
            ("Power + (Verify VDC & Fuse)", "#dc2626"),
            ("Power GND / 0V", "#0f172a"),
            ("RS-485 B(+) / Data +", "#d97706"),
            ("RS-485 A(-) / Data -", "#475569"),
            ("COM / Housing Earth Rule", "#059669"),
        ]
    else:
        left_lines = [
            ("Serial 1/2/3: RS-485 Master", "#0f172a"),
            ("Jumper Tx+<->Rx+ (Data +)", "#d97706"),
            ("Jumper Tx-<->Rx- (Data -)", "#475569"),
            ("GND / Shield (1-pt Earth)", "#059669"),
            ("Internal 120 Ohm EOL Option", "#16a34a"),
        ]
        right_lines = [
            (f"Category: {device_type} Modbus RTU", "#0f172a"),
            ("RS-485 Data + (A+ / B+)", "#d97706"),
            ("RS-485 Data - (B- / A-)", "#475569"),
            ("Signal GND / Shield", "#059669"),
            ("Unique Slave ID (1..247)", "#2563eb"),
        ]

    _draw_node_box(
        draw,
        (44, 144, 360, 504),
        "WebdynSunPM",
        "Gateway Concentrator",
        "#0f172a",
        "#f59e0b",
        transport_label,
        left_lines,
    )
    _draw_node_box(
        draw,
        (840, 144, 1156, 504),
        manufacturer,
        model,
        "#1e293b",
        pill_color,
        device_label,
        right_lines,
    )

    # Center wiring corridor (x = 360..840, strictly clean!)
    if transport == "TCP":
        _draw_tcp_corridor(draw)
    else:
        _draw_rs485_corridor(draw, include_power=(transport == "SENSOR_RS485"))

    # Bottom status & safety bar (y = 528..678 — zero overlap!)
    # 1. Left Telemetry Card
    draw.rounded_rectangle(
        (44, 528, 434, 678), radius=14, fill="#eff6ff", outline="#3b82f6", width=2
    )
    draw.text((62, 542), "Certified Definition Profile", fill="#1e3a8a", font=font(16, True))
    draw.text(
        (62, 570),
        f"{len(registers)} registers  ·  {fc_summary}"[:42],
        fill="#1e40af",
        font=font(14, True),
    )
    ini_status = "Paired .ini + .csv" if has_ini else "WebdynSunPM .csv"
    draw.text(
        (62, 598),
        f"{tagged_count} mapped tags  ·  {ini_status}",
        fill="#334155",
        font=font(14),
    )
    short_rel = rel_posix if len(rel_posix) <= 44 else f"...{rel_posix[-41:]}"
    draw.text((62, 628), short_rel, fill="#475569", font=font(12))
    csv_sha12 = hashlib.sha256(csv_path.read_bytes()).hexdigest()[:12]
    draw.text(
        (62, 648),
        f"Apollo 5-Pillar · Strict CRLF · SHA {csv_sha12}",
        fill="#047857",
        font=font(12, True),
    )

    # 2. Center Vendor Commissioning Card
    vendor_key = _normalize_key(manufacturer)
    note = VENDOR_NOTES.get(
        vendor_key,
        (
            "Configure static OT IP, TCP port 502, and unique Modbus Unit ID on LAN1."
            if transport == "TCP"
            else "Match baudrate, parity & stop bits across all devices on the same RS-485 bus."
        ),
    )
    draw.rounded_rectangle(
        (452, 528, 842, 678), radius=14, fill="#f8fafc", outline="#64748b", width=2
    )
    draw.text(
        (470, 542),
        f"Commissioning Notes ({manufacturer[:18]})",
        fill="#0f172a",
        font=font(16, True),
    )
    wrapped = textwrap.wrap(note, width=44)[:3]
    for idx, line in enumerate(wrapped):
        draw.text((470, 574 + idx * 24), line, fill="#334155", font=font(14))
    draw.text(
        (470, 650),
        "Ref: docs/wiring-guide.md",
        fill="#1d4ed8",
        font=font(12, True),
    )

    # 3. Right Safety & Authority Notice Card
    draw.rounded_rectangle(
        (860, 528, 1156, 678), radius=14, fill="#fffbeb", outline="#d97706", width=2
    )
    draw.text((878, 542), "Topology Overview Only", fill="#92400e", font=font(16, True))
    draw.text((878, 572), "Verify exact terminal numbers,", fill="#78350f", font=font(14))
    draw.text((878, 596), "polarity, CT earth & UART in", fill="#78350f", font=font(14))
    draw.text((878, 620), "the official vendor manual.", fill="#78350f", font=font(14))
    draw.text((878, 648), "See production/SOURCES.md", fill="#b45309", font=font(12, True))

    output.parent.mkdir(parents=True, exist_ok=True)
    image.save(output, format="PNG", optimize=True)


def _render_job(args: tuple[Path, Path]) -> None:
    render(args[0], args[1])


def main() -> int:
    OUTPUT.mkdir(parents=True, exist_ok=True)
    files = sorted(PRODUCTION.glob("*/*/WebdynSunPM/*.csv"))
    expected_names: set[str] = set()
    jobs: list[tuple[Path, Path]] = []
    index: list[str] = [
        "# Per-Range Wiring Overview Illustrations",
        "",
        (
            f"Deterministic topology and cabling-overview PNGs for all **{len(files)}** "
            "certified `production/` definitions. They distinguish **Modbus TCP (:502)**, "
            "**Modbus RTU RS-485**, and **Environmental Sensor RS-485 + DC PSU** topologies "
            "and surface verified vendor commissioning hints. They are not a substitute for "
            "the official manufacturer terminal pinout manual; each image repeats that warning."
        ),
        "",
        "For high-resolution 2800×1640 CAD pinout plates (21 sheets), see "
        "[wiring guide](https://github.com/Cylae/DefFileGenerator/blob/main/docs/wiring-guide.md).",
        "",
    ]
    for csv_path in files:
        relative = csv_path.relative_to(PRODUCTION)
        filename = safe_name(relative)
        expected_names.add(filename)
        target = OUTPUT / filename
        jobs.append((csv_path, target))
        index.append(f"- [{relative.as_posix()}](./{filename})")

    workers = min(8, os.cpu_count() or 4)
    with ProcessPoolExecutor(max_workers=workers) as pool:
        for _ in pool.map(_render_job, jobs, chunksize=16):
            pass

    # Remove any orphaned PNGs so exact 1-to-1 bijection with production/ is guaranteed.
    removed = 0
    for existing in OUTPUT.glob("*.png"):
        if existing.name not in expected_names:
            existing.unlink()
            removed += 1

    (OUTPUT / "README.md").write_text("\n".join(index) + "\n", encoding="utf-8")
    print(
        f"Generated {len(files)} wiring-overview illustrations in {OUTPUT} "
        f"(removed {removed} orphan PNGs)"
    )
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
