"""Filesystem safeguards shared by the command-line and desktop interfaces."""

import csv
import fnmatch
import io
import os
import shutil
import stat
import tempfile
import threading
import time
from collections.abc import Generator as AbcGenerator
from collections.abc import Iterable
from contextlib import contextmanager
from pathlib import Path
from typing import BinaryIO, TextIO


class DefinitionIndex:
    """Ephemeral per-call index of non-``sources/`` files under a directory root."""

    def __init__(
        self,
        root: Path,
        *,
        ignored_dirs: frozenset[str] = frozenset({"sources"}),
    ) -> None:
        self.root = root
        self._root_resolved = root.resolve()
        self._exact: dict[str, Path] = {}
        self._casefold: dict[str, Path] = {}
        self._all_csvs: list[Path] = []
        if not root.is_dir():
            return
        for dirpath, dirs, files in os.walk(root):
            dirs[:] = sorted(d for d in dirs if d not in ignored_dirs)
            for fname in sorted(files):
                candidate = Path(dirpath) / fname
                if not candidate.is_file():
                    continue
                if not candidate.resolve().is_relative_to(self._root_resolved):
                    continue
                self._exact.setdefault(fname, candidate)
                self._casefold.setdefault(fname.casefold(), candidate)
                if fname.lower().endswith(".csv"):
                    self._all_csvs.append(candidate)
        self._all_csvs.sort(key=lambda p: p.as_posix())

    def find(self, filename: str) -> Path:
        """Resolve *filename* in *self.root* directly or via the indexed subtree."""
        direct = _validated_direct_path(self.root, self._root_resolved, filename)
        if direct.is_file():
            return direct
        if filename in self._exact:
            return self._exact[filename]
        cf_hit = self._casefold.get(filename.casefold())
        if cf_hit is not None:
            return cf_hit
        return direct

    def iter_csvs(self, pattern: str = "*.csv") -> list[Path]:
        """Return indexed CSV paths matching *pattern* in deterministic POSIX order."""
        if pattern == "*.csv":
            return list(self._all_csvs)
        has_sep = "/" in pattern or "\\" in pattern
        if has_sep:
            return [p for p in self._all_csvs if p.relative_to(self.root).match(pattern)]
        return [p for p in self._all_csvs if fnmatch.fnmatch(p.name, pattern)]


def _validated_direct_path(root: Path, root_resolved: Path, filename: str) -> Path:
    """Validate that *filename* is a safe in-root relative path and return ``root / filename``."""
    if not filename:
        raise ValueError("Definition filename must not be empty")
    candidate_rel = Path(filename)
    if candidate_rel.is_absolute() or candidate_rel.anchor:
        raise ValueError(f"Absolute definition path is not allowed: {filename!r}")
    direct = root / candidate_rel
    if not direct.resolve().is_relative_to(root_resolved):
        raise ValueError(f"Path traversal blocked for definition filename: {filename!r}")
    return direct


def iter_definition_csvs(root: Path, pattern: str = "*.csv") -> list[Path]:
    """List definition CSV files under *root*, traversing subdirectories and skipping ``sources/``."""
    if not root.is_dir():
        return []
    root_resolved = root.resolve()
    has_sep = "/" in pattern or "\\" in pattern
    results: list[Path] = []
    for dirpath, dirs, files in os.walk(root):
        dirs[:] = sorted(d for d in dirs if d != "sources")
        for fname in sorted(files):
            candidate = Path(dirpath) / fname
            matched = (
                candidate.relative_to(root).match(pattern)
                if has_sep
                else fnmatch.fnmatch(fname, pattern)
            )
            if (
                matched
                and candidate.is_file()
                and candidate.resolve().is_relative_to(root_resolved)
            ):
                results.append(candidate)
    return sorted(results, key=lambda p: p.as_posix())


def find_definition_file(root: Path, filename: str) -> Path:
    """Resolve *filename* in *root* directly or recursively under `<Manufacturer>/<Range>/` (excluding ``sources/``)."""
    root_resolved = root.resolve()
    direct = _validated_direct_path(root, root_resolved, filename)
    if direct.is_file():
        return direct
    if root.is_dir():
        target_cf = filename.casefold()
        ci_match: Path | None = None
        for dirpath, dirs, files in os.walk(root):
            dirs[:] = sorted(d for d in dirs if d != "sources")
            if filename in files:
                candidate = Path(dirpath) / filename
                if candidate.is_file() and candidate.resolve().is_relative_to(root_resolved):
                    return candidate
            if ci_match is None:
                for fname in sorted(files):
                    if fname.casefold() == target_cf:
                        candidate = Path(dirpath) / fname
                        if candidate.is_file() and candidate.resolve().is_relative_to(
                            root_resolved
                        ):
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
        self._files: set[Path] = set()
        self._directories: set[Path] = set()
        self._identities: set[tuple[int, int]] = set()
        self._lock = threading.Lock()
        for path in sources:
            self._record(path, output=False)

    def _record(self, path: Path, *, output: bool) -> None:
        resolved = path.resolve()
        try:
            info = path.stat()
        except NotADirectoryError as exc:
            raise ValueError(f"Destination parent is not a directory: {path}") from exc
        except FileNotFoundError:
            info = None

        if output:
            if info is not None and not stat.S_ISREG(info.st_mode):
                raise ValueError(f"Expected a regular output file: {path}")
            if (
                resolved in self._files
                or resolved in self._directories
                or not self._files.isdisjoint(resolved.parents)
                or (info is not None and (info.st_dev, info.st_ino) in self._identities)
            ):
                raise ValueError(f"Ambiguous destination: {path}")
            if info is None:
                # Windows can report a missing file even when an ancestor is a file.
                for parent in path.parents:
                    if parent.exists() or parent.is_symlink():
                        if not parent.is_dir():
                            raise ValueError(f"Destination parent is not a directory: {parent}")
                        break

        # Remember both roles so a future file cannot double as another file's
        # directory, regardless of reservation order or whether it exists yet.
        self._directories.update(resolved.parents)
        if info is not None and stat.S_ISDIR(info.st_mode):
            self._directories.add(resolved)
        else:
            self._files.add(resolved)
        if info is not None:
            self._identities.add((info.st_dev, info.st_ino))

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


def _atomic_replace(staging_path: str, target: str) -> None:
    """Replace *target* atomically, retrying transient Windows AV/indexer PermissionError."""
    max_attempts = 6 if os.name == "nt" else 1
    for attempt in range(max_attempts):
        try:
            os.replace(staging_path, target)
            return
        except PermissionError:
            if attempt + 1 >= max_attempts:
                raise
            time.sleep(0.01 * (2**attempt))


@contextmanager
def _staged_descriptor(
    destination: str | os.PathLike[str],
) -> AbcGenerator[tuple[int, str, str], None, None]:
    """Create a temporary staging file beside *destination* and atomically replace on exit."""
    target = os.path.abspath(os.fspath(destination))
    parent = os.path.dirname(target)
    if parent:
        os.makedirs(parent, exist_ok=True)
    descriptor, staging_path = tempfile.mkstemp(
        prefix=f".{os.path.basename(target)}.", suffix=".tmp", dir=parent
    )
    try:
        yield descriptor, staging_path, target
        _atomic_replace(staging_path, target)
    finally:
        try:
            os.unlink(staging_path)
        except FileNotFoundError:
            pass


@contextmanager
def staged_text_output(
    destination: str | os.PathLike[str], encoding: str = "utf-8"
) -> AbcGenerator[TextIO, None, None]:
    """Replace a text file only after the complete write and disk sync succeed."""
    with _staged_descriptor(destination) as (descriptor, _staging_path, _target):
        try:
            output: TextIO = os.fdopen(descriptor, "w", newline="", encoding=encoding)
        except BaseException:
            os.close(descriptor)
            raise
        with output:
            yield output
            output.flush()
            os.fsync(output.fileno())


@contextmanager
def staged_bytes_output(
    destination: str | os.PathLike[str],
) -> AbcGenerator[BinaryIO, None, None]:
    """Replace a binary file only after the complete write and disk sync succeed."""
    with _staged_descriptor(destination) as (descriptor, _staging_path, _target):
        try:
            output: BinaryIO = os.fdopen(descriptor, "wb")
        except BaseException:
            os.close(descriptor)
            raise
        with output:
            yield output
            output.flush()
            os.fsync(output.fileno())


def atomic_copy_file(src: Path, dst: Path) -> None:
    """Atomically copy *src* to *dst* using staged bytes output and disk sync."""
    if paths_refer_to_same_file(os.fspath(src), os.fspath(dst)):
        if not src.is_file():
            raise FileNotFoundError(src)
        return
    with open(src, "rb") as reader, staged_bytes_output(dst) as writer:
        shutil.copyfileobj(reader, writer, length=65536)
