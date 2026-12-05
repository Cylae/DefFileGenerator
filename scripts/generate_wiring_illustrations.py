"""Generate deterministic wiring-overview illustrations for every production range.

These are catalog navigation illustrations, not pinout authority. Exact terminal
assignments remain in the manufacturer source manuals and the definition files.
"""

from __future__ import annotations

import csv
import hashlib
import re
from pathlib import Path

from PIL import Image, ImageDraw, ImageFont

ROOT = Path(__file__).resolve().parents[1]
PRODUCTION = ROOT / "production"
OUTPUT = ROOT / "docs" / "images" / "ranges"
SIZE = (1200, 700)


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
    digest = hashlib.sha1(value.encode("utf-8")).hexdigest()[:10]
    return f"{value[:90].rstrip('_')}_{digest}.png"


def draw_box(
    draw: ImageDraw.ImageDraw, box: tuple[int, int, int, int], title: str, subtitle: str
) -> None:
    draw.rounded_rectangle(box, radius=18, fill="#f7f9fc", outline="#162238", width=4)
    x1, y1, x2, _ = box
    draw.rounded_rectangle((x1, y1, x2, y1 + 62), radius=18, fill="#111c32")
    draw.rectangle((x1, y1 + 42, x2, y1 + 62), fill="#111c32")
    draw.text((x1 + 20, y1 + 13), title[:32], fill="white", font=font(24, True))
    draw.text((x1 + 20, y1 + 82), subtitle[:44], fill="#24456f", font=font(18))


def render(csv_path: Path, output: Path) -> None:
    with csv_path.open("r", encoding="utf-8-sig", newline="") as handle:
        rows = list(csv.reader(handle, delimiter=";"))
    header = rows[0] if rows else []
    manufacturer = header[2] if len(header) > 2 and header[2] else "Unknown manufacturer"
    model = header[3] if len(header) > 3 and header[3] else csv_path.stem
    registers = [row for row in rows[1:] if len(row) >= 4 and row[0].strip().isdigit()]
    protocol = (
        "Modbus TCP / Ethernet"
        if any("TCP" in cell.upper() for row in rows[:8] for cell in row)
        else "Modbus RTU / RS-485"
    )

    image = Image.new("RGB", SIZE, "#edf2f7")
    draw = ImageDraw.Draw(image)
    for x in range(0, SIZE[0], 40):
        draw.line((x, 0, x, SIZE[1]), fill="#dbe4ee", width=1)
    for y in range(0, SIZE[1], 40):
        draw.line((0, y, SIZE[0], y), fill="#dbe4ee", width=1)
    draw.rounded_rectangle((22, 22, 1178, 118), radius=20, fill="#111c32")
    draw.rectangle((22, 22, 32, 118), fill="#f2a900")
    draw.text((52, 40), f"WebdynSunPM ↔ {manufacturer} {model}", fill="white", font=font(28, True))
    draw.text(
        (54, 80),
        "Catalog wiring overview • verify terminal pinout against the archived manual",
        fill="#c9d5e5",
        font=font(17),
    )

    draw_box(draw, (60, 170, 390, 510), "WebdynSunPM", f"Gateway • {protocol}")
    draw_box(draw, (810, 170, 1140, 510), manufacturer, model)
    # Distinct conductors: power, differential pair, shield/common.
    wires = [
        ("#d22d2d", 250, "Power +"),
        ("#151b26", 315, "Power 0V"),
        ("#e2a400", 380, "Data + / TX+"),
        ("#4d6e91", 435, "Data - / TX-"),
        ("#239b73", 480, "Common / shield"),
    ]
    for color, y, label in wires:
        draw.line((350, y, 850, y), fill="white", width=12)
        draw.line((350, y, 850, y), fill=color, width=6)
        draw.ellipse((338, y - 8, 354, y + 8), fill=color, outline="#111c32", width=2)
        draw.ellipse((846, y - 8, 862, y + 8), fill=color, outline="#111c32", width=2)
        draw.text((410, y - 28), label, fill="#172238", font=font(17, True))
    draw.rounded_rectangle(
        (84, 400, 365, 480), radius=12, fill="#edf5ff", outline="#2b65c7", width=2
    )
    draw.text((102, 416), f"{len(registers)} register rows", fill="#174d9b", font=font(18, True))
    draw.text((102, 445), "FC 03 / FC 04 map", fill="#174d9b", font=font(17))
    draw.rounded_rectangle(
        (835, 540, 1120, 650), radius=12, fill="#fff7e2", outline="#d79b16", width=2
    )
    draw.text((855, 556), "Illustration only", fill="#835d00", font=font(18, True))
    draw.text((855, 586), "Use source manual for", fill="#835d00", font=font(16))
    draw.text((855, 611), "pin numbers & colors", fill="#835d00", font=font(16))
    output.parent.mkdir(parents=True, exist_ok=True)
    image.save(output, format="PNG", optimize=True)


def main() -> int:
    files = sorted(PRODUCTION.glob("*/*/WebdynSunPM/*.csv"))
    index: list[str] = [
        "# Per-range wiring-overview illustrations",
        "",
        "These generated PNGs are navigation and cabling-overview illustrations. They are not a substitute for the manufacturer pinout manual; each image repeats that warning.",
        "",
    ]
    for csv_path in files:
        relative = csv_path.relative_to(PRODUCTION)
        target = OUTPUT / safe_name(relative)
        render(csv_path, target)
        index.append(f"- [{relative.as_posix()}](./{target.name})")
    (OUTPUT / "README.md").write_text("\n".join(index) + "\n", encoding="utf-8")
    print(f"Generated {len(files)} wiring-overview illustrations in {OUTPUT}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())
