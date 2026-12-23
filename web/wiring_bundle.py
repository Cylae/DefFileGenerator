"""Wiring diagram viewer, companion .ini inspector, and paired ZIP bundle endpoints."""

from __future__ import annotations

import csv
import io
import re
import sys
import zipfile
from pathlib import Path
from typing import Any, Literal

from fastapi import APIRouter, HTTPException
from fastapi.concurrency import run_in_threadpool
from fastapi.responses import FileResponse, Response

from DefFileGenerator.project_layout import ProjectLayout
from DefFileGenerator.wiring_illustrations import render as render_wiring_png
from DefFileGenerator.wiring_illustrations import safe_name as _range_wiring_filename
from web.middleware import UploadRoute
from web.schemas import (
    CompanionIniResponse,
    LibrarySource,
    WiringPlateItem,
    WiringPlatesCatalogResponse,
    WiringRangeResponse,
)
from web.services.library_cache import (
    _ensure_library_path_contained,
    _indexed_ini,
    _library_layout,
    _resolve_library_definition,
    _wiring_images_root,
)


def _app_override(name: str, default: Any) -> Any:
    web_app = sys.modules.get("web.app")
    return getattr(web_app, name, default) if web_app is not None else default


_WIRING_IMAGE_NAME_RE = re.compile(r"^[A-Za-z0-9._-]+\.png$")

_HD_WIRING_PLATES_META: tuple[tuple[str, str, str, tuple[str, ...]], ...] = (
    (
        "webdynsunpm_pv_plant_architecture.png",
        "Sheet 1 — WebdynSunPM PV & BESS Plant Architecture",
        "Architecture",
        ("webdyn", "gateway", "plant", "architecture"),
    ),
    (
        "wiring_webdynsunpm_rs485_pinout.png",
        "Sheet 2 — WebdynSunPM RS-485 2-Wire Pinout & Jumpers",
        "RS-485",
        ("webdyn", "rs485", "serial", "pinout"),
    ),
    (
        "webdynsunpm_kippzonen_smp10_wiring.png",
        "Sheet 3 — Kipp & Zonen SMP10 Smart Pyranometer",
        "Sensor",
        ("kippzonen", "smp10", "smp12", "pyranometer", "sensor"),
    ),
    (
        "wiring_webdynsunpm_kippzonen_rt1.png",
        "Sheet 4 — Kipp & Zonen RT1 Reference Cell & NTC",
        "Sensor",
        ("kippzonen", "rt1", "ntc", "sensor"),
    ),
    (
        "wiring_webdynsunpm_daisy_chain_bus.png",
        "Sheet 5 — Multi-Bus EIA-485 Daisy-Chain Rules",
        "RS-485",
        ("rs485", "bus", "daisy", "serial"),
    ),
    (
        "webdynsunpm_deffilegenerator_pipeline.png",
        "Pipeline — DefFileGenerator to WebdynSunPM Flow",
        "Architecture",
        ("pipeline", "webdyn"),
    ),
    (
        "wiring_meters_chint_huawei_abb.png",
        "Sheet 6 — Smart Meters I (Chint, Huawei, ABB)",
        "Meter",
        ("chint", "dtsu666", "huawei", "abb", "b21", "b23", "b24", "m4m", "meter"),
    ),
    (
        "wiring_meters_industrial_europe.png",
        "Sheet 7 — Industrial Sub-Meters EU (Circutor, Panasonic, Inepro, Schneider)",
        "Meter",
        ("circutor", "panasonic", "akw", "kw8m", "inepro", "pro380", "schneider", "iem", "meter"),
    ),
    (
        "wiring_meters_analyzers_gavazzi_janitza_socomec_acrel.png",
        "Sheet 8 — Analyzers (Carlo Gavazzi, Janitza, Socomec, Acrel, Enerfox)",
        "Meter",
        (
            "carlogavazzi",
            "gavazzi",
            "janitza",
            "umg",
            "socomec",
            "diris",
            "acrel",
            "enerfox",
            "dent",
            "orno",
            "phoenixcontact",
        ),
    ),
    (
        "wiring_sensors_hukseflux_blet_lufft_deltaohm.png",
        "Sheet 9 — Weather Sensors (Hukseflux, Blet, Lufft, IngenieurBuro, DeltaOhm)",
        "Sensor",
        (
            "hukseflux",
            "blet",
            "lufft",
            "ingenieurburo",
            "deltaohm",
            "gill",
            "imt",
            "eeelektronik",
            "sensor",
        ),
    ),
    (
        "wiring_inverters_solax_foxess_jema_kostal.png",
        "Sheet 10 — Precision Pinouts (SolaX, FoxESS, Jema, Kostal 8N2)",
        "Inverter",
        ("solax", "foxess", "jema", "kostal", "pikoci", "plenticore"),
    ),
    (
        "wiring_inverters_huawei_abb_schneider_sofar_solis.png",
        "Sheet 11 — String & Central Inverters (Huawei, Schneider, ABB, Sofar, Solis, GoodWe)",
        "Inverter",
        (
            "huawei",
            "schneider",
            "abb",
            "sofar",
            "solis",
            "kehua",
            "kstar",
            "hyxi",
            "goodwe",
            "solplanet",
        ),
    ),
    (
        "wiring_tcp_gateways_bess_lan.png",
        "Sheet 12 — Ethernet TCP :502 Gateways & BESS Dual-LAN",
        "Gateway / BESS",
        (
            "sungrow",
            "solplanet",
            "sma",
            "huawei",
            "smartlogger",
            "abb",
            "x7",
            "dyness",
            "marsrenewable",
            "marsenergy",
        ),
    ),
    (
        "wiring_meters_protection_eu_suite.png",
        "Sheet 13 — EU Sub-Meters & Protection (Eastron, Legrand, Socomec, Lettel, Polier, Siemens)",
        "Meter",
        (
            "eastron",
            "sdm630",
            "legrand",
            "socomec",
            "lettel",
            "polier",
            "siemens",
            "monichek",
            "hager",
            "kamstrup",
        ),
    ),
    (
        "wiring_inverters_eu_asia_wmbus.png",
        "Sheet 14 — Extended Inverters, Combiners & WM-Bus (Fronius, Siel, Deye, Delta, Cefem)",
        "Inverter",
        (
            "fronius",
            "siel",
            "deye",
            "delta",
            "goodwe",
            "cefem",
            "greenheiss",
            "refusol",
            "gamesa",
            "webdyn",
        ),
    ),
    (
        "wiring_bess_dyness_mars_x7_foxess.png",
        "Sheet 15 — Utility & C&I BESS Blueprint (Dyness, MarsRenewable, X7, FoxESS, Sigenergy)",
        "Battery / BESS",
        (
            "dyness",
            "marsrenewable",
            "marsenergy",
            "x7",
            "foxess",
            "g_max",
            "sigenergy",
            "sigenstor",
            "alphaess",
            "battery",
            "bess",
        ),
    ),
    (
        "wiring_inverters_sma_sungrow_plant.png",
        "Sheet 16 — SMA & Sungrow Commercial/Utility PV Plants",
        "Inverter",
        ("sma", "sungrow", "logger1000", "logger3000", "lc300", "tripower", "core1", "datamanager"),
    ),
    (
        "wiring_inverters_solaredge_growatt_kaco_cyberpower.png",
        "Sheet 17 — String Inverters (SolarEdge 115200, Growatt, KACO SunSpec, CyberPower)",
        "Inverter",
        ("solaredge", "growatt", "kaco", "blueplanet", "cyberpower", "cpspv"),
    ),
    (
        "wiring_sensors_kippzonen_dustiq_weather_bus.png",
        "Sheet 18 — Kipp & Zonen Complete Weather & DustIQ Soiling Bus",
        "Sensor",
        ("kippzonen", "dustiq", "smp10", "smp12", "rt1", "soiling", "sensor"),
    ),
    (
        "wiring_evse_smartmeters_io_ct_safety.png",
        "Sheet 19 — EV Chargers (ABB Terra, KEBA P30, HYC), Smart Meters (Shelly, Smappee, Eastron), I/O & CT Safety",
        "EVSE / Meter",
        (
            "abb",
            "terra",
            "keba",
            "kecontact",
            "hypercharger",
            "alpitronic",
            "goe",
            "eastron",
            "shelly",
            "smappee",
            "fronius",
            "smartmeter",
            "webdyn",
            "sens_io",
            "icpdas",
            "moxa",
            "waveshare",
            "teltonika",
            "stiebeleltron",
            "nibe",
            "systemair",
            "danfoss",
            "mitsubishielectric",
        ),
    ),
    (
        "wiring_webdynsunpm_commissioning_master_matrix.png",
        "Sheet 20 — WebdynSunPM Complete Multi-Bus Commissioning Master Matrix",
        "Reference",
        ("master", "matrix", "commissioning", "webdyn"),
    ),
)

router = APIRouter(route_class=UploadRoute)


def _match_hd_plates(
    manufacturer: str, model: str, category: str, images_root: Path
) -> list[WiringPlateItem]:
    haystack = re.sub(r"[^a-z0-9]+", " ", f"{manufacturer} {model} {category}".lower())
    mfg_compact = re.sub(r"[^a-z0-9]+", "", manufacturer.lower())
    scored: list[tuple[int, WiringPlateItem]] = []
    for fname, title, plate_cat, keywords in _HD_WIRING_PLATES_META:
        if not (images_root / fname).is_file():
            continue
        score = 0
        for kw in keywords:
            if mfg_compact and kw == mfg_compact:
                score += 6
            elif re.search(rf"\b{re.escape(kw)}\b", haystack):
                score += 3
        if score > 0:
            scored.append(
                (
                    score,
                    WiringPlateItem(
                        filename=fname,
                        title=title,
                        category=plate_cat,
                        image_url=f"/api/wiring/image/plate/{fname}",
                    ),
                )
            )
    scored.sort(key=lambda item: (-item[0], item[1].filename))
    selected = [item for _, item in scored[:3]]
    master_fname = "wiring_webdynsunpm_commissioning_master_matrix.png"
    if (images_root / master_fname).is_file() and all(p.filename != master_fname for p in selected):
        selected.append(
            WiringPlateItem(
                filename=master_fname,
                title="Sheet 20 — WebdynSunPM Complete Multi-Bus Commissioning Master Matrix",
                category="Reference",
                image_url=f"/api/wiring/image/plate/{master_fname}",
            )
        )
    return selected


def _owning_catalog_root(file_path: Path, layout: ProjectLayout) -> Path:
    """Return the resolved owning catalog root (production or Definitions) for *file_path*."""
    resolved = file_path.resolve()
    prod_root = layout.production.resolve()
    defs_root = layout.definitions.resolve()
    if resolved.is_relative_to(prod_root):
        return prod_root
    if resolved.is_relative_to(defs_root):
        return defs_root
    supplementary = layout.root.resolve() / "catalog"
    if resolved.is_relative_to(supplementary):
        return supplementary
    raise HTTPException(status_code=400, detail="Invalid definition path.")


def _resolve_range_dir(file_path: Path, catalog_root: Path) -> Path | None:
    """Return the range directory only when *file_path* lives under a WebdynSunPM folder inside *catalog_root*."""
    if file_path.parent.name != "WebdynSunPM":
        return None
    range_dir = file_path.parent.parent.resolve()
    if not range_dir.is_relative_to(catalog_root) or range_dir == catalog_root:
        return None
    return range_dir


def _resolve_range_diagram_for_csv(file_path: Path) -> tuple[Path | None, str | None]:

    layout = _app_override("_library_layout", _library_layout)()
    images_ranges_dir = (
        _app_override("_wiring_images_root", _wiring_images_root)() / "ranges"
    ).resolve()
    resolved = file_path.resolve()
    catalog_root = _owning_catalog_root(resolved, layout)
    # Keep production filenames compatible with refresh-wiring. Include the
    # source folder for catalog/ and Definitions/ to isolate identical paths.
    base_root = (
        catalog_root if catalog_root == layout.production.resolve() else layout.root.resolve()
    )
    png_name = _range_wiring_filename(resolved.relative_to(base_root))
    png_path = images_ranges_dir / png_name
    if png_path.is_symlink() or not png_path.resolve().is_relative_to(images_ranges_dir):
        return None, None
    try:
        render_wiring_png(resolved, png_path, production_root=base_root, reuse_cached=True)
    except OSError:
        return None, None
    except (ValueError, csv.Error) as exc:
        raise HTTPException(status_code=409, detail="Invalid wiring profile.") from exc
    return png_path, png_name


def _build_wiring_range_response(file_path: Path) -> WiringRangeResponse:

    file_path = _app_override("_ensure_library_path_contained", _ensure_library_path_contained)(
        file_path
    )
    with open(file_path, encoding="utf-8-sig", errors="replace") as f:
        first_line = next((ln.strip() for ln in f if ln.strip()), "")
    cols = first_line.split(";")
    category = cols[1] if len(cols) > 1 and cols[1] else "Other"
    manufacturer = cols[2] if len(cols) > 2 and cols[2] else "Unknown"
    model = cols[3] if len(cols) > 3 and cols[3] else file_path.stem

    png_path, png_name = _resolve_range_diagram_for_csv(file_path)
    hd_plates = _match_hd_plates(
        manufacturer, model, category, _app_override("_wiring_images_root", _wiring_images_root)()
    )
    return WiringRangeResponse(
        success=True,
        filename=file_path.name,
        manufacturer=manufacturer,
        model=model,
        range_image_url=f"/api/wiring/image/range/{png_name}" if png_name else None,
        range_image_filename=png_name,
        has_range_diagram=png_path is not None,
        hd_plates=hd_plates,
    )


def _build_companion_ini_response(file_path: Path) -> CompanionIniResponse:
    from DefFileGenerator.webdynsun_ini import verify_webdynsun_ini

    file_path = _app_override("_ensure_library_path_contained", _ensure_library_path_contained)(
        file_path
    )
    omitted_64: list[dict[str, str]] = []
    with open(file_path, encoding="utf-8-sig", errors="replace", newline="") as handle:
        reader = csv.reader(handle, delimiter=";")
        next(reader, None)
        for row in reader:
            if len(row) >= 6 and row[3].strip().upper().startswith(("U64", "I64", "F64")):
                omitted_64.append(
                    {
                        "index": row[0].strip(),
                        "fc": row[1].strip(),
                        "address": row[2].strip(),
                        "data_type": row[3].strip(),
                        "name": row[5].strip(),
                    }
                )

    layout = _app_override("_library_layout", _library_layout)()
    catalog_root = _owning_catalog_root(file_path, layout)
    range_dir = _resolve_range_dir(file_path, catalog_root)
    if catalog_root == layout.root.resolve() / "catalog":
        ini_path = _app_override("_indexed_ini", _indexed_ini)(file_path)
    elif range_dir is None:
        return CompanionIniResponse(
            success=True,
            filename=file_path.name,
            exists=False,
            omitted_64bit_registers=omitted_64[:100],
        )

    else:
        ini_path = (range_dir / "WebdynSun" / f"{file_path.stem}.ini").resolve()
    if not ini_path.is_relative_to(catalog_root) or not ini_path.is_file():
        return CompanionIniResponse(
            success=True,
            filename=file_path.name,
            exists=False,
            omitted_64bit_registers=omitted_64[:100],
        )

    verified, issues = verify_webdynsun_ini(ini_path)
    raw_text = ini_path.read_text(encoding="utf-8-sig", errors="replace")

    requests_rows: list[dict[str, str]] = []
    variables_rows: list[dict[str, str]] = []
    section = ""
    for line in raw_text.splitlines():
        stripped = line.strip()
        if not stripped or stripped.startswith("#"):
            continue
        if stripped == "}":
            section = ""
            continue
        if stripped.endswith("={"):
            section = stripped[:-2].strip()
            continue
        if stripped.startswith("[") and stripped.endswith("]"):
            section = stripped[1:-1].strip()
            continue
        parts = stripped.split(";")
        if section == "Modbus_RequestsTables" and len(parts) >= 8 and parts[0].isdigit():
            requests_rows.append(
                {
                    "reqIndex": parts[0],
                    "reqName": parts[1],
                    "reqReadFctCode": parts[2],
                    "reqWriteFctCode": parts[3],
                    "reqStartRegister": parts[4],
                    "reqNbRegisters": parts[5],
                    "reqEnableReading": parts[6],
                    "reqEnableWriting": parts[7],
                }
            )
        elif section == "Modbus_VariablesTables" and len(parts) >= 12 and parts[0].isdigit():
            variables_rows.append(
                {
                    "varIndex": parts[0],
                    "varReqIndex": parts[1],
                    "varName": parts[2],
                    "varType": parts[3],
                    "varSigned": parts[4],
                    "varPosition": parts[5],
                    "coeffA": parts[8],
                    "coeffB": parts[9],
                    "unit": parts[10],
                    "varAction": parts[11],
                }
            )

    preview_lines = raw_text.splitlines()[:120]
    return CompanionIniResponse(
        success=True,
        filename=file_path.name,
        exists=True,
        ini_filename=ini_path.name,
        verified=verified,
        issues=issues[:100],
        request_count=len(requests_rows),
        variable_count=len(variables_rows),
        requests=requests_rows[:250],
        variables=variables_rows[:250],
        omitted_64bit_registers=omitted_64[:100],
        raw_preview="\n".join(preview_lines),
    )


def _build_paired_bundle_bytes(file_path: Path) -> tuple[bytes, str]:

    file_path = _app_override("_ensure_library_path_contained", _ensure_library_path_contained)(
        file_path
    )
    layout = _app_override("_library_layout", _library_layout)()
    catalog_root = _owning_catalog_root(file_path, layout)
    range_dir = _resolve_range_dir(file_path, catalog_root)

    stem = file_path.stem
    safe_stem = re.sub(r"[^A-Za-z0-9._-]+", "_", stem).strip("_") or "definition"
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, mode="w", compression=zipfile.ZIP_DEFLATED) as archive:
        archive.write(file_path, arcname=f"WebdynSunPM/{file_path.name}")
        if catalog_root == layout.root.resolve() / "catalog":
            ini_path = _app_override("_indexed_ini", _indexed_ini)(file_path)
            archive.write(ini_path, arcname=f"WebdynSun/{ini_path.name}")
        elif range_dir is not None:
            ini_path = (range_dir / "WebdynSun" / f"{stem}.ini").resolve()
            if ini_path.is_relative_to(catalog_root) and ini_path.is_file():
                archive.write(ini_path, arcname=f"WebdynSun/{ini_path.name}")
            range_notes = (range_dir / "NOTES.md").resolve()
            has_range_notes = range_notes.is_relative_to(catalog_root) and range_notes.is_file()
            if has_range_notes:
                archive.write(range_notes, arcname="sources/NOTES.md")
            src_dir = (range_dir / "sources").resolve()
            if src_dir.is_relative_to(catalog_root):
                for doc_name in ("NOTES.md", "README.md"):
                    if doc_name == "NOTES.md" and has_range_notes:
                        continue
                    doc_path = (src_dir / doc_name).resolve()
                    if doc_path.is_relative_to(catalog_root) and doc_path.is_file():
                        archive.write(doc_path, arcname=f"sources/{doc_name}")
        png_path, _ = _resolve_range_diagram_for_csv(file_path)
        if png_path is not None and png_path.is_file():
            archive.write(png_path, arcname=f"wiring/{safe_stem}_wiring.png")
    return buf.getvalue(), f"{safe_stem}_webdyn_bundle.zip"


@router.get("/api/wiring/plates", response_model=WiringPlatesCatalogResponse)
async def list_wiring_plates() -> WiringPlatesCatalogResponse:
    """Lists all high-resolution CAD hardware wiring plates available in docs/images/."""

    def _collect() -> WiringPlatesCatalogResponse:
        images_root = _app_override("_wiring_images_root", _wiring_images_root)()
        items = [
            WiringPlateItem(
                filename=fname,
                title=title,
                category=category,
                image_url=f"/api/wiring/image/plate/{fname}",
            )
            for fname, title, category, _ in _HD_WIRING_PLATES_META
            if (images_root / fname).is_file()
        ]
        return WiringPlatesCatalogResponse(success=True, count=len(items), plates=items)

    return await run_in_threadpool(_collect)


@router.get("/api/wiring/image/{kind}/{image_name}")
def get_wiring_image(kind: Literal["range", "plate"], image_name: str) -> FileResponse:
    """Safely serves a verified PNG wiring diagram from docs/images/ or docs/images/ranges/."""

    if ".." in image_name or not _WIRING_IMAGE_NAME_RE.fullmatch(image_name):
        raise HTTPException(status_code=400, detail="Invalid wiring diagram image filename.")
    images_root = _app_override("_wiring_images_root", _wiring_images_root)()
    base_dir = (images_root / "ranges").resolve() if kind == "range" else images_root
    candidate = (base_dir / image_name).resolve()
    if not candidate.is_relative_to(base_dir) or not candidate.is_file():
        raise HTTPException(status_code=404, detail="Wiring diagram image not found.")
    return FileResponse(
        candidate,
        media_type="image/png",
        headers={"Cache-Control": "no-cache" if kind == "range" else "public, max-age=3600"},
    )


@router.get("/api/library/{filename}/wiring", response_model=WiringRangeResponse)
async def inspect_library_wiring(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> WiringRangeResponse:
    """Returns per-range wiring topology diagram metadata and matching HD CAD atlas plates."""

    file_path = await run_in_threadpool(
        _app_override("_resolve_library_definition", _resolve_library_definition),
        filename,
        source,
        relative_path,
    )
    return await run_in_threadpool(_build_wiring_range_response, file_path)


@router.get("/api/library/{filename}/companion-ini", response_model=CompanionIniResponse)
async def inspect_library_companion_ini(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> CompanionIniResponse:
    """Returns parsed WebdynSun Classic .ini request/variable tables and 64-bit omission diagnostics."""

    file_path = await run_in_threadpool(
        _app_override("_resolve_library_definition", _resolve_library_definition),
        filename,
        source,
        relative_path,
    )
    return await run_in_threadpool(_build_companion_ini_response, file_path)


@router.get("/api/library/{filename}/bundle")
async def download_library_bundle(
    filename: str, source: LibrarySource | None = None, relative_path: str | None = None
) -> Response:
    """Downloads a paired deployment ZIP (.csv + companion .ini + sources notes + wiring overview)."""

    file_path = await run_in_threadpool(
        _app_override("_resolve_library_definition", _resolve_library_definition),
        filename,
        source,
        relative_path,
    )
    zip_bytes, zip_name = await run_in_threadpool(_build_paired_bundle_bytes, file_path)
    return Response(
        content=zip_bytes,
        media_type="application/zip",
        headers={"Content-Disposition": f'attachment; filename="{zip_name}"'},
    )


__all__ = [
    "_HD_WIRING_PLATES_META",
    "_WIRING_IMAGE_NAME_RE",
    "_build_companion_ini_response",
    "_build_paired_bundle_bytes",
    "_build_wiring_range_response",
    "_match_hd_plates",
    "_range_wiring_filename",
    "_resolve_range_diagram_for_csv",
    "download_library_bundle",
    "get_wiring_image",
    "inspect_library_companion_ini",
    "inspect_library_wiring",
    "list_wiring_plates",
    "router",
]
