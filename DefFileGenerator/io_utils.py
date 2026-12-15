"""Filesystem safeguards shared by the command-line and desktop interfaces."""

import csv
import fnmatch
import io
import os
import tempfile
import threading
from collections.abc import Iterable, Iterator
from contextlib import contextmanager
from pathlib import Path
from typing import TextIO


def iter_definition_csvs(root: Path, pattern: str = "*.csv") -> list[Path]:
    """List definition CSV files under *root*, traversing subdirectories and skipping ``sources/``."""
    if not root.is_dir():
        return []
    has_sep = "/" in pattern or "\\" in pattern
    results: list[Path] = []
    for dirpath, dirs, files in os.walk(root):
        dirs[:] = sorted(d for d in dirs if d != "sources")
        for fname in sorted(files):
            if has_sep:
                candidate = Path(dirpath) / fname
                if candidate.relative_to(root).match(pattern):
                    results.append(candidate)
            elif fnmatch.fnmatch(fname, pattern):
                results.append(Path(dirpath) / fname)
    return sorted(results, key=lambda p: p.as_posix())


def find_definition_file(root: Path, filename: str) -> Path:
    """Resolve *filename* in *root* directly or recursively under `<Manufacturer>/<Range>/` (excluding ``sources/``)."""
    direct = root / filename
    if direct.is_file():
        return direct
    if root.is_dir():
        target_cf = filename.casefold()
        ci_match: Path | None = None
        for dirpath, dirs, files in os.walk(root):
            dirs[:] = sorted(d for d in dirs if d != "sources")
            if filename in files:
                candidate = Path(dirpath) / filename
                if candidate.is_file():
                    return candidate
            if ci_match is None:
                for fname in sorted(files):
                    if fname.casefold() == target_cf:
                        candidate = Path(dirpath) / fname
                        if candidate.is_file():
                            ci_match = candidate
                            break
        if ci_match is not None:
            return ci_match
    return direct


def paths_refer_to_same_file(source: str, destination: str) -> bool:
    """Recognize identical paths, symbolic links, and existing hard-link aliases."""
    if os.path.normcase(os.path.realpath(source)) == os.path.normcase(
        os.path.realpath(destination)
    ):
        return True
    try:
        return os.path.samefile(source, destination)
    except OSError:
        return False


def version_ledger_path(output: str | Path) -> Path | None:
    """Return the implicit range ledger for an atomically replaced output."""
    directory = Path(output).parent.resolve()
    if directory.name not in ("WebdynSunPM", "WebdynSun"):
        return None
    return directory.parent / "VERSIONS.json"


class OutputPaths:
    """Reserve distinct outputs against source names, links and concurrent jobs."""

    def __init__(self, sources: Iterable[Path] = ()) -> None:
        self._names: set[Path] = set()
        self._identities: set[tuple[int, int]] = set()
        self._lock = threading.Lock()
        for path in sources:
            self._record(path, output=False)

    def _record(self, path: Path, *, output: bool) -> None:
        resolved = path.resolve()
        try:
            info = path.stat()
        except FileNotFoundError:
            identity = None
        else:
            identity = (info.st_dev, info.st_ino)
        if output and (
            resolved in self._names or (identity is not None and identity in self._identities)
        ):
            raise ValueError(f"Ambiguous destination: {path}")
        self._names.add(resolved)
        if identity is not None:
            self._identities.add(identity)

    def reserve(self, path: str | Path | None) -> None:
        if path:
            with self._lock:
                self._record(Path(path), output=True)


def _get_field(row: list[str], idx: int, default: str = "") -> str:
    return row[idx] if idx < len(row) else default


def definition_preview(csv_content: str, limit: int) -> list[dict[str, str]]:
    """Read a preview from a validated definition's actual serialized fields."""
    reader = csv.reader(io.StringIO(csv_content), delimiter=";")
    next(reader, None)
    register_types = {
        "1": "Coils",
        "2": "Discrete Inputs",
        "3": "Holding Register",
        "4": "Input Register",
    }
    rows = []
    for index, row in enumerate(reader):
        if index >= limit:
            break
        if not row:
            continue
        reg_type_raw = _get_field(row, 1)
        rows.append(
            {
                "RegisterType": register_types.get(reg_type_raw, reg_type_raw),
                "Address": _get_field(row, 2),
                "Type": _get_field(row, 3),
                "Name": _get_field(row, 5),
                "Tag": _get_field(row, 6),
                "Factor": _get_field(row, 7),
                "Offset": _get_field(row, 8),
                "Unit": _get_field(row, 9),
                "Action": _get_field(row, 10),
            }
        )
    return rows


@contextmanager
def staged_text_output(destination: str, encoding: str = "utf-8") -> Iterator[TextIO]:
    """Replace a text file only after the complete write and disk sync succeed."""
    target = os.path.abspath(destination)
    descriptor, staging_path = tempfile.mkstemp(
        prefix=f".{os.path.basename(target)}.", suffix=".tmp", dir=os.path.dirname(target)
    )
    try:
        with os.fdopen(descriptor, "w", newline="", encoding=encoding) as output:
            yield output
            output.flush()
            os.fsync(output.fileno())
        os.replace(staging_path, target)
    finally:
        if os.path.exists(staging_path):
            os.unlink(staging_path)
