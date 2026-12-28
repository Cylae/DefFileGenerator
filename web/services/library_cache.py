#!/usr/bin/env python3
"""Web Studio library caching, upload bounds, and workspace path helpers."""

from __future__ import annotations

import os
import sys
import tempfile
import threading
import weakref
from collections.abc import AsyncGenerator, Callable
from contextlib import asynccontextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Any

import anyio
from fastapi import HTTPException, UploadFile
from fastapi.concurrency import run_in_threadpool

from DefFileGenerator import version_manager as _version_manager
from DefFileGenerator.catalog_service import deployment_warning
from DefFileGenerator.io_utils import iter_definition_csvs
from DefFileGenerator.project_layout import ProjectLayout
from web.middleware import MAX_UPLOAD_BYTES, UPLOAD_CHUNK_BYTES
from web.schemas import LibraryItem, LibrarySource

_WORKSPACE_ROOT = Path(__file__).resolve().parent.parent.parent


def _current_upload_limits() -> tuple[int, int]:
    """Read upload limits, honoring live monkeypatches on web.app without circular imports."""
    web_app = sys.modules.get("web.app")
    if web_app is not None:
        return (
            int(getattr(web_app, "MAX_UPLOAD_BYTES", MAX_UPLOAD_BYTES)),
            int(getattr(web_app, "UPLOAD_CHUNK_BYTES", UPLOAD_CHUNK_BYTES)),
        )
    return MAX_UPLOAD_BYTES, UPLOAD_CHUNK_BYTES


def _get_version_control() -> _version_manager.DefinitionVersionControl:
    return _version_manager.DefinitionVersionControl(repo_root=_WORKSPACE_ROOT)


@asynccontextmanager
async def _upload_workspace() -> AsyncGenerator[str, None]:
    workspace = await run_in_threadpool(tempfile.TemporaryDirectory)
    try:
        yield str(workspace.name)
    finally:
        with anyio.CancelScope(shield=True):
            await run_in_threadpool(workspace.cleanup)


async def _save_upload(file: UploadFile, destination: str) -> None:
    """Persist an upload in bounded chunks and reject oversized payloads."""
    max_bytes, chunk_bytes = _current_upload_limits()
    total = 0
    try:
        async with await anyio.open_file(destination, "wb") as output:
            while True:
                chunk = await file.read(chunk_bytes)
                if not chunk:
                    break
                total += len(chunk)
                if total > max_bytes:
                    raise HTTPException(
                        status_code=413,
                        detail=f"Uploaded file exceeds the {max_bytes // (1024 * 1024)} MiB limit.",
                    )
                await output.write(chunk)
    finally:
        with anyio.CancelScope(shield=True):
            await file.close()


@dataclass(frozen=True)
class _CachedCatalogFile:
    mtime_ns: int
    size: int
    item: LibraryItem


@dataclass
class _DirectoryCatalogSnapshot:
    files: dict[str, _CachedCatalogFile]
    items: list[LibraryItem]


@dataclass(frozen=True)
class _DirectoryCountSnapshot:
    dir_mtimes: tuple[tuple[str, int], ...]
    count: int


_LIBRARY_CATEGORY_MAP = {
    "INV": "Inverter",
    "MET": "Meter",
    "SEN": "Sensor",
    "BAT": "Battery",
    "COM": "Communication",
    "OTH": "Other",
}

_LIBRARY_CACHE_LOCK = threading.Lock()
_LIBRARY_KEY_LOCKS: weakref.WeakValueDictionary[tuple[str, ...], threading.Lock] = (
    weakref.WeakValueDictionary()
)
_LIBRARY_CATALOG_CACHE: dict[tuple[str, str], _DirectoryCatalogSnapshot] = {}
_DIR_COUNT_CACHE: dict[str, _DirectoryCountSnapshot] = {}
_KNOWLEDGE_STATS_CACHE: dict[str, tuple[int, int, dict[str, Any]]] = {}


def _get_cache_key_lock(lock_key: tuple[str, ...]) -> threading.Lock:
    """Return a dedicated lock for a cache key to serialize concurrent cold-cache builds."""
    with _LIBRARY_CACHE_LOCK:
        lock = _LIBRARY_KEY_LOCKS.get(lock_key)
        if lock is None:
            lock = threading.Lock()
            _LIBRARY_KEY_LOCKS[lock_key] = lock
        return lock


def clear_library_cache() -> None:
    """Clear cached library catalog entries and health directory counts."""
    with _LIBRARY_CACHE_LOCK:
        _LIBRARY_CATALOG_CACHE.clear()
        _DIR_COUNT_CACHE.clear()
        _KNOWLEDGE_STATS_CACHE.clear()
    lab_mod = sys.modules.get("web.services.lab")
    if lab_mod is not None and hasattr(lab_mod, "clear_quality_cache"):
        lab_mod.clear_quality_cache()


def get_library_cache_stats() -> dict[str, Any]:
    """Return a thread-safe snapshot of current library cache sizes."""
    with _LIBRARY_CACHE_LOCK:
        return {
            "catalog_roots": len(_LIBRARY_CATALOG_CACHE),
            "catalog_entries": {
                f"{source}:{root}": len(snapshot.items)
                for (root, source), snapshot in _LIBRARY_CATALOG_CACHE.items()
            },
            "count_roots": len(_DIR_COUNT_CACHE),
        }


def _collect_dir_mtimes(root: Path) -> tuple[tuple[str, int], ...]:
    """Collect (dir_path, st_mtime_ns) for root and all non-sources subdirectories."""
    if not root.is_dir():
        return ()
    mtimes: list[tuple[str, int]] = []
    stack: list[Path] = [root]
    while stack:
        current = stack.pop()
        try:
            st = os.stat(current)
            mtimes.append((str(current), st.st_mtime_ns))
            with os.scandir(current) as it:
                for entry in it:
                    if entry.name.casefold() == "sources":
                        continue
                    if entry.is_dir(follow_symlinks=False):
                        stack.append(Path(entry.path))
        except OSError:
            continue
    mtimes.sort(key=lambda pair: pair[0])
    return tuple(mtimes)


_DEFAULT_ITER_DEFINITION_CSVS = iter_definition_csvs


def _scan_directory_csv_count(root: Path) -> tuple[int, tuple[tuple[str, int], ...]]:
    """Single-pass scandir walk counting non-sources CSVs and collecting directory mtimes."""
    if not root.is_dir():
        return 0, ()
    root_resolved = root.resolve()
    count = 0
    mtimes: list[tuple[str, int]] = []
    stack: list[Path] = [root]
    while stack:
        current = stack.pop()
        try:
            st = os.stat(current)
            mtimes.append((str(current), st.st_mtime_ns))
            with os.scandir(current) as it:
                for entry in it:
                    if entry.name.casefold() == "sources":
                        continue
                    if entry.is_dir(follow_symlinks=False):
                        if entry.is_symlink():
                            try:
                                if not Path(entry.path).resolve().is_relative_to(root_resolved):
                                    continue
                            except OSError:
                                continue
                        stack.append(Path(entry.path))
                    elif entry.name.lower().endswith(".csv"):
                        if entry.is_symlink():
                            try:
                                if not Path(entry.path).resolve().is_relative_to(root_resolved):
                                    continue
                            except OSError:
                                continue
                        if entry.is_file():
                            count += 1
        except OSError:
            continue
    mtimes.sort(key=lambda pair: pair[0])
    return count, tuple(mtimes)


def _get_directory_csv_count(
    dir_path: str,
    *,
    iter_csvs_fn: Callable[[Path], list[Path]] | None = None,
) -> int:
    """Return the count of non-sources CSV files under dir_path, validated by directory mtimes."""
    resolved_key = os.path.normcase(os.path.realpath(dir_path))
    key_lock = _get_cache_key_lock(("count", resolved_key))
    with key_lock:
        with _LIBRARY_CACHE_LOCK:
            cached = _DIR_COUNT_CACHE.get(resolved_key)
        if cached is not None and cached.dir_mtimes:
            is_valid = True
            try:
                for d_path, expected_mtime in cached.dir_mtimes:
                    if os.stat(d_path).st_mtime_ns != expected_mtime:
                        is_valid = False
                        break
            except OSError:
                is_valid = False
            if is_valid:
                return cached.count

        root_path = Path(dir_path)
        active_iter = iter_definition_csvs if iter_csvs_fn is None else iter_csvs_fn
        if active_iter is not _DEFAULT_ITER_DEFINITION_CSVS:
            count = len(active_iter(root_path))
            dir_mtimes = _collect_dir_mtimes(root_path)
        else:
            count, dir_mtimes = _scan_directory_csv_count(root_path)
        snapshot = _DirectoryCountSnapshot(dir_mtimes=dir_mtimes, count=count)
        with _LIBRARY_CACHE_LOCK:
            _DIR_COUNT_CACHE[resolved_key] = snapshot
        return count


def _count_csv_registers(filepath: str) -> int:
    """Count non-empty data rows (excluding header) in a definition CSV file."""
    try:
        with open(filepath, encoding="utf-8", errors="ignore") as fp:
            return max(0, sum(1 for line in fp if line.strip()) - 1)
    except Exception:
        return 0


def _scan_definition_entries(root: Path) -> list[tuple[str, str, int, int]]:
    """Walk root via os.scandir skipping sources/ and return sorted (path, name, mtime_ns, size)."""
    if not root.is_dir():
        return []
    entries: list[tuple[str, str, int, int]] = []
    stack: list[Path] = [root]
    while stack:
        current = stack.pop()
        try:
            with os.scandir(current) as it:
                for entry in it:
                    if entry.name.casefold() == "sources":
                        continue
                    try:
                        if entry.is_dir(follow_symlinks=False):
                            stack.append(Path(entry.path))
                        elif entry.is_file(follow_symlinks=False) and entry.name.lower().endswith(
                            ".csv"
                        ):
                            st = entry.stat(follow_symlinks=False)
                            entries.append((entry.path, entry.name, st.st_mtime_ns, st.st_size))
                    except OSError:
                        continue
        except OSError:
            continue
    entries.sort(key=lambda row: Path(row[0]))
    return entries


def _get_directory_catalog(
    target_dir: str,
    source_name: str,
    *,
    count_regs_fn: Callable[[str], int] | None = None,
) -> list[LibraryItem]:
    """Return cached LibraryItem entries for target_dir, recomputing only changed files."""
    from DefFileGenerator.production_governor import verify_file_pillars

    reg_fn = _count_csv_registers if count_regs_fn is None else count_regs_fn

    resolved_key = os.path.normcase(os.path.realpath(target_dir))
    cache_key = (resolved_key, source_name)
    key_lock = _get_cache_key_lock(("catalog", resolved_key, source_name))
    with key_lock:
        scanned = _scan_definition_entries(Path(target_dir))
        with _LIBRARY_CACHE_LOCK:
            prev_snapshot = _LIBRARY_CATALOG_CACHE.get(cache_key)
            prev_files = prev_snapshot.files if prev_snapshot is not None else {}

        new_files: dict[str, _CachedCatalogFile] = {}
        items: list[LibraryItem] = []
        for filepath, entry_name, mtime_ns, size_bytes in scanned:
            cached_entry = prev_files.get(filepath)
            if (
                cached_entry is not None
                and cached_entry.mtime_ns == mtime_ns
                and cached_entry.size == size_bytes
            ):
                new_files[filepath] = cached_entry
                items.append(cached_entry.item)
                continue

            prefix = entry_name[:3].upper()
            cat = _LIBRARY_CATEGORY_MAP.get(prefix, "Other")
            parts = entry_name[:-4].split("_")
            mfg = parts[1] if len(parts) > 1 else "Unknown"
            model = "_".join(parts[2:]) if len(parts) > 2 else parts[-1]
            reg_count = reg_fn(filepath)
            pillars_valid, _ = verify_file_pillars(Path(filepath), strict_crlf=True)
            item = LibraryItem(
                filename=entry_name,
                relative_path=Path(filepath).relative_to(target_dir).as_posix(),
                prefix=prefix,
                category=cat,
                manufacturer=mfg,
                model=model,
                size_kb=round(size_bytes / 1024, 1),
                registers=reg_count,
                pillars_valid=pillars_valid,
                deployment_warning=deployment_warning(entry_name),
                source=source_name,
            )
            new_files[filepath] = _CachedCatalogFile(
                mtime_ns=mtime_ns,
                size=size_bytes,
                item=item,
            )
            items.append(item)

        with _LIBRARY_CACHE_LOCK:
            _LIBRARY_CATALOG_CACHE[cache_key] = _DirectoryCatalogSnapshot(
                files=new_files,
                items=items,
            )
        return list(items)


def _app_root() -> Path:
    """Resolve the repository root, honoring monkeypatches to web.app.__file__."""
    web_app = sys.modules.get("web.app")
    anchor = getattr(web_app, "__file__", None) if web_app is not None else None
    if anchor:
        return Path(anchor).resolve().parents[1]
    return Path(__file__).resolve().parents[2]


def _library_layout() -> ProjectLayout:
    """Locate the catalogs in the checkout serving this Web Studio instance."""
    return ProjectLayout(_app_root())


def _active_library_layout() -> ProjectLayout:
    """Return ProjectLayout honoring live monkeypatches on web.app._library_layout."""
    web_app = sys.modules.get("web.app")
    fn = getattr(web_app, "_library_layout", None) if web_app is not None else None
    if callable(fn) and fn is not _library_layout:
        res: ProjectLayout = fn()
        return res
    return _library_layout()


def _supplementary_root(layout: ProjectLayout) -> Path:
    root = layout.root / "catalog"
    if root.resolve() != layout.root.resolve() / "catalog":
        raise HTTPException(status_code=409, detail="Invalid supplementary catalog root.")
    return root


def _catalog_root(layout: ProjectLayout, source: LibrarySource | None) -> Path:
    if source == "supplementary":
        return _supplementary_root(layout)
    if source == "definitions":
        return layout.definitions
    return layout.production if source or layout.production.is_dir() else layout.definitions


def _indexed_ini(path: Path) -> Path:
    from DefFileGenerator.catalog_service import resolve_companion_ini_path

    try:
        if path.resolve() != path or not (path.parent / "definitions.index.json").is_file():
            raise ValueError("Missing or redirected index")
        ini = resolve_companion_ini_path(path)
        if ini.parent != path.parent or not ini.is_file():
            raise ValueError("Invalid pair")
        return ini
    except (OSError, RuntimeError, ValueError) as exc:
        raise HTTPException(
            status_code=409, detail="Supplementary catalog integrity check failed."
        ) from exc


def _relative_catalog_label(catalog_dir: str | Path, layout: ProjectLayout) -> str:
    resolved = Path(catalog_dir).resolve()
    try:
        return resolved.relative_to(layout.root.resolve()).as_posix()
    except ValueError:
        return resolved.name or "catalog"


def _is_library_definition(path: Path, root: Path) -> bool:
    if any(part.casefold() == "sources" for part in path.relative_to(root).parts):
        return False
    try:
        resolved = path.resolve()
        return (
            resolved.is_relative_to(root)
            and all(part.casefold() != "sources" for part in resolved.relative_to(root).parts)
            and resolved.is_file()
        )
    except (OSError, RuntimeError):
        return False


def _resolve_library_definition(
    filename: str, source: LibrarySource | None, relative_path: str | None
) -> Path:
    safe_filename = filename.strip()
    if (
        not safe_filename
        or not safe_filename.lower().endswith(".csv")
        or any(c in safe_filename for c in "/\\:*?[]\x00")
    ):
        raise HTTPException(status_code=400, detail="Invalid definition filename.")

    layout = _active_library_layout()
    roots = {"production": layout.production, "definitions": layout.definitions}
    if source == "supplementary":
        roots[source] = _supplementary_root(layout)
    if relative_path is not None:
        parts = relative_path.split("/")
        if (
            source is None
            or parts[-1] != safe_filename
            or any(part in ("", ".", "..") for part in parts)
            or any(c in relative_path for c in "\\:\x00")
        ):
            raise HTTPException(status_code=400, detail="Invalid library selection.")
        root = roots[source].resolve()
        candidate = root.joinpath(*parts)
        if _is_library_definition(candidate, root):
            if source == "supplementary":
                _indexed_ini(candidate)
            return candidate.resolve()
    else:
        selected_roots = [roots[source]] if source else roots.values()
        for directory in selected_roots:
            root = directory.resolve()
            if not root.is_dir():
                continue
            matches: list[Path] = []
            ci_matches: list[Path] = []
            target_cf = safe_filename.casefold()
            for dirpath, dirnames, filenames in os.walk(root):
                dirnames[:] = sorted(d for d in dirnames if d.casefold() != "sources")
                if safe_filename in filenames:
                    candidate = Path(dirpath) / safe_filename
                    if _is_library_definition(candidate, root):
                        matches.append(candidate)
                else:
                    for fname in filenames:
                        if fname.casefold() == target_cf:
                            candidate = Path(dirpath) / fname
                            if _is_library_definition(candidate, root):
                                ci_matches.append(candidate)
            chosen = matches if matches else ci_matches
            if len(chosen) > 1:
                raise HTTPException(status_code=409, detail="Select a specific catalog entry.")
            if chosen:
                if source == "supplementary":
                    _indexed_ini(chosen[0])
                return chosen[0].resolve()

    raise HTTPException(status_code=404, detail=f"Definition '{safe_filename}' not found.")


def _ensure_library_path_contained(file_path: Path) -> Path:
    """Resolve *file_path* and verify it remains strictly within allowed library roots."""
    resolved = file_path.resolve()
    layout = _active_library_layout()
    allowed_roots = (
        layout.production.resolve(),
        layout.definitions.resolve(),
        layout.root.resolve() / "catalog",
    )
    if not any(resolved.is_relative_to(root) for root in allowed_roots):
        raise HTTPException(status_code=400, detail="Invalid definition path.")
    return resolved


def _wiring_images_root() -> Path:
    return (_active_library_layout().root / "docs" / "images").resolve()
