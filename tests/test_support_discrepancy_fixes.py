"""Regression: support-share discrepancy fixes resolved from in-repo sources."""

from __future__ import annotations

from pathlib import Path

from DefFileGenerator.production_governor import verify_file_pillars
from DefFileGenerator.vendors.meters_pq_maps import METER_SPECS, extract_profile_points

REPO = Path(__file__).resolve().parents[1]
PROD = REPO / "production"


def _rows(csv_path: Path) -> list[list[str]]:
    text = csv_path.read_text(encoding="utf-8").replace("\r\n", "\n").replace("\r", "\n")
    out: list[list[str]] = []
    for line in text.split("\n")[1:]:
        if not line.strip():
            continue
        out.append(line.split(";"))
    return out


def test_canonical_sunpm_header_protocol_is_modbus() -> None:
    """Official SunPM / domain SSOT: column-0 protocol must be exactly 'Modbus'."""
    sample = PROD / "Socomec/DIRIS_A40/WebdynSunPM/MET_Socomec_DIRIS_A40_Generic.csv"
    hdr = sample.read_text(encoding="utf-8").splitlines()[0].split(";")[0]
    assert hdr == "Modbus"


def test_diris_a40_production_matches_official_html_extract() -> None:
    """Size gap vs support subset is intentional: prod tracks full in-repo HTML table."""
    spec = next(s for s in METER_SPECS if s.range_name == "DIRIS_A40")
    pts = extract_profile_points(REPO, spec)
    csv_path = PROD / "Socomec/DIRIS_A40/WebdynSunPM/MET_Socomec_DIRIS_A40_Generic.csv"
    rows = _rows(csv_path)
    assert len(pts) >= 2000
    assert len(rows) == len(pts)
    prod_keys = {(int(r[1]), int(r[2].split("_")[0])) for r in rows}
    ext_keys = {(p.fc, p.address) for p in pts}
    assert prod_keys == ext_keys
    ok, issues = verify_file_pillars(csv_path)
    assert ok, issues[:5]


def test_kehua_spi100_identity_registers_are_string_not_f32() -> None:
    """Protocol V2.0: Model/S/N/Manufacturer are String; F32_W was a catalog defect."""
    path = PROD / "Kehua/SPI100-250K-B/WebdynSunPM/INV_Kehua_SPI100-250K-B_Generic.csv"
    rows = _rows(path)
    by = {(int(r[1]), int(r[2].split("_")[0])): r for r in rows}
    # Holding identity (FC3)
    assert by[(3, 10000)][3] == "STRING"
    assert by[(3, 10000)][2] == "10000_30"
    assert by[(3, 10015)][3] == "STRING"
    assert by[(3, 10025)][3] == "STRING"
    # Input identity (FC4)
    assert by[(4, 4800)][3] == "STRING"
    assert by[(4, 4800)][2] == "4800_20"
    assert by[(4, 4825)][3] == "STRING"
    assert by[(4, 4858)][3] == "STRING"
    # Unique tags only once
    tags = [r[6] for r in rows if r[6] in {"MODEL", "SERIAL", "MANUFACTURER"}]
    assert tags.count("MODEL") == 1
    assert tags.count("SERIAL") == 1
    assert tags.count("MANUFACTURER") == 1
    ok, issues = verify_file_pillars(path)
    assert ok, issues[:5]


def test_saj_r6_includes_realtime_and_settings_maps() -> None:
    """R5R6C6 V7.2: realtime 4004H (16388) + settings 3408H (13320) both required."""
    path = PROD / "SAJ/R6/WebdynSunPM/INV_SAJ_R6_Generic.csv"
    addrs = {int(r[2].split("_")[0]) for r in _rows(path)}
    assert 16388 in addrs  # 4004H MPVMode realtime
    assert 13320 in addrs  # 3408H FunMask settings
    ok, issues = verify_file_pillars(path)
    assert ok, issues[:5]


def test_goodwe_gt_series_expanded_from_in_repo_protocol() -> None:
    """GT V1.2 in sources/: catalog must retain anchors and exceed the prior 91-row stub."""
    path = PROD / "GoodWe/GT-SERIES/WebdynSunPM/INV_GoodWe_GT-SERIES_Generic.csv"
    rows = _rows(path)
    addrs = {int(r[2].split("_")[0]) for r in rows}
    assert len(rows) >= 150
    assert 32016 in addrs  # PV1 voltage
    assert 32002 in addrs  # operating status
    ok, issues = verify_file_pillars(path)
    assert ok, issues[:5]
