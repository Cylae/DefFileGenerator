"""
Batch Modbus Parser Module.

Orchestrates batch extraction and definition generation across directories containing heterogeneous
vendor documentation files (.xlsx, .pdf, .csv, .tsv, delimited .txt, .xml, .json).
Features multi-worker concurrency, vendor/model metadata inference, error containment, and Markdown reporting.
"""

from __future__ import annotations

import concurrent.futures
import logging
import time
from collections.abc import Callable
from pathlib import Path
from typing import Any

from DefFileGenerator.extractor import is_delimited_text
from DefFileGenerator.report_generator import generate_directory_technical_report

ALLOWED_EXTENSIONS: frozenset[str] = frozenset(
    {".pdf", ".xlsx", ".xlsm", ".xltx", ".xltm", ".csv", ".tsv", ".txt", ".xml", ".json"}
)

# Optional hook for tests/callers to override the lazy DefFileGenerator.main import.
batch_process_file: Callable[..., dict[str, Any]] | None = None


class BatchModbusParser:
    """
    High-level orchestrator for batch processing directories of Modbus documentation.
    """

    def __init__(
        self,
        protocol: str = "Modbus",
        category: str | None = None,
        manufacturer: str | None = None,
        tag: bool = True,
        strict: bool = False,
        force: bool = False,
        workers: int = 1,
        consolidate: bool = False,
    ) -> None:
        """
        Initializes the BatchModbusParser.

        Args:
            protocol: Target Webdyn protocol identifier (default: "Modbus").
            category: Optional default device category.
            manufacturer: Optional default manufacturer override.
            tag: Whether to infer and enrich SunPM telemetry tags.
            strict: Whether to enforce strict 5 pillars validation.
            force: Whether to overwrite existing destination files.
            workers: Concurrency worker thread count (default: 1).
            consolidate: Whether to organize and deduplicate outputs into Generic range folders.
        """
        self.protocol = protocol
        self.category = category
        self.manufacturer = manufacturer
        self.tag = tag
        self.strict = strict
        self.force = force
        if type(workers) is not int or not 1 <= workers <= 32:
            raise ValueError("workers must be an integer in 1..32")
        self.workers = workers
        self.consolidate = consolidate

    def discover_files(self, input_dir: str | Path) -> list[Path]:
        """
        Scans input_dir recursively or flat for supported documentation files.

        Args:
            input_dir: Directory to scan.

        Returns:
            list[Path]: Discovered file paths matching ALLOWED_EXTENSIONS.
        """
        p = Path(input_dir)
        if not p.is_dir():
            return []
        files = [
            f
            for f in sorted(p.iterdir())
            if f.is_file()
            and f.suffix.lower() in ALLOWED_EXTENSIONS
            and not f.name.startswith("~")
            and (f.suffix.lower() != ".txt" or is_delimited_text(f))
        ]
        return files

    @staticmethod
    def _record_file_result(
        summary: dict[str, Any],
        fname: str,
        res: dict[str, Any] | None = None,
        exc: Exception | None = None,
    ) -> None:
        """Updates batch summary counters and file/error lists for a single processed file."""
        summary["processed"] += 1
        if exc is not None:
            summary["failures"] += 1
            err_str = str(exc)
            summary["errors"].append({"name": fname, "error": err_str})
            summary["files"].append({"name": fname, "status": "failed", "error": err_str})
            return

        result = res or {}
        status = result.get("status")
        if status == "success":
            summary["successes"] += 1
            summary["files"].append(
                {"name": fname, "status": "success", "out": str(result.get("output"))}
            )
        elif status == "skipped":
            summary["skipped"] += 1
            summary["files"].append({"name": fname, "status": "skipped"})
        else:
            summary["failures"] += 1
            err_msg = result.get("error", "Unknown error")
            summary["errors"].append({"name": fname, "error": err_msg})
            summary["files"].append({"name": fname, "status": "failed", "error": err_msg})

    def process_directory(
        self,
        input_dir: str | Path,
        output_dir: str | Path,
        report_path: str | Path | None = None,
    ) -> dict[str, Any]:
        """
        Processes all candidate documentation files in input_dir and writes definitions to output_dir.

        Args:
            input_dir: Directory containing raw vendor manuals and spreadsheets.
            output_dir: Directory to store generated Webdyn definition CSVs.
            report_path: Optional file path to output a technical Markdown report.

        Returns:
            dict[str, Any]: Execution summary dictionary with counts, errors, and timing.
        """
        start_time = time.monotonic()
        in_path = Path(input_dir)
        out_path = Path(output_dir)

        if not in_path.is_dir():
            raise FileNotFoundError(f"Input directory does not exist: {input_dir}")

        out_path.mkdir(parents=True, exist_ok=True)
        files = self.discover_files(in_path)

        summary: dict[str, Any] = {
            "total_files": len(files),
            "processed": 0,
            "successes": 0,
            "failures": 0,
            "skipped": 0,
            "duration_seconds": 0.0,
            "files": [],
            "errors": [],
        }

        if not files:
            logging.warning(f"No supported documentation files found in {input_dir}")
            summary["duration_seconds"] = round(time.monotonic() - start_time, 3)
            return summary

        process_fn = batch_process_file
        if process_fn is None:
            from DefFileGenerator.main import batch_process_file as _main_batch_process_file

            process_fn = _main_batch_process_file

        from DefFileGenerator.io_utils import paths_refer_to_same_file, staged_text_output
        from DefFileGenerator.main import _get_default_output, infer_metadata_from_filename

        seen: set[str] = set()
        inputs = {doc.resolve() for doc in files}
        for doc in files:
            brand, model, _ = infer_metadata_from_filename(doc)
            target = out_path / _get_default_output(self.manufacturer or brand, model)
            if (
                target.name.casefold() in seen
                or target.resolve() in inputs
                or (
                    report_path
                    and any(
                        paths_refer_to_same_file(str(path), str(report_path))
                        for path in (doc, target)
                    )
                )
            ):
                raise ValueError(f"Ambiguous destination for {doc}")
            seen.add(target.name.casefold())
        tasks: list[dict[str, Any]] = []
        for file_path in files:
            task = {
                "file_path": file_path,
                "output_dir": out_path,
                "protocol": self.protocol,
                "category": self.category,
                "manufacturer": self.manufacturer,
                "tag": self.tag,
                "strict": self.strict,
                "force": self.force,
            }
            tasks.append(task)

        if self.workers > 1:
            with concurrent.futures.ThreadPoolExecutor(max_workers=self.workers) as executor:
                for start in range(0, len(tasks), self.workers):
                    future_to_task = {
                        executor.submit(
                            process_fn,
                            t["file_path"],
                            t["output_dir"],
                            t["protocol"],
                            t["category"],
                            t["manufacturer"],
                            t["tag"],
                            t["strict"],
                            t["force"],
                        ): t
                        for t in tasks[start : start + self.workers]
                    }
                    for future in concurrent.futures.as_completed(future_to_task):
                        t = future_to_task[future]
                        fname = t["file_path"].name
                        try:
                            self._record_file_result(summary, fname, res=future.result())
                        except Exception as exc:
                            self._record_file_result(summary, fname, exc=exc)
        else:
            for t in tasks:
                fname = t["file_path"].name
                try:
                    res = process_fn(
                        t["file_path"],
                        t["output_dir"],
                        t["protocol"],
                        t["category"],
                        t["manufacturer"],
                        t["tag"],
                        t["strict"],
                        t["force"],
                    )
                    self._record_file_result(summary, fname, res=res)
                except Exception as exc:
                    self._record_file_result(summary, fname, exc=exc)

        summary["duration_seconds"] = round(time.monotonic() - start_time, 3)

        if self.consolidate and summary["successes"] > 0:
            from DefFileGenerator.range_consolidator import consolidate_directory

            summary["consolidated"] = consolidate_directory(out_path, generate_ini=True)

        if report_path:
            try:
                rep_content = generate_directory_technical_report(out_path)
                with staged_text_output(str(report_path)) as stream:
                    stream.write(rep_content)
                summary["report_path"] = str(report_path)
            except Exception as exc:
                summary["errors"].append(str(exc))
                logging.warning(f"Failed to generate technical report at {report_path}: {exc}")

        return summary


def batch_parse(
    input_dir: str | Path,
    output_dir: str | Path,
    report_path: str | Path | None = None,
    protocol: str = "Modbus",
    category: str | None = None,
    manufacturer: str | None = None,
    tag: bool = True,
    strict: bool = False,
    force: bool = True,
    workers: int = 1,
    consolidate: bool = False,
) -> dict[str, Any]:
    """
    Convenience function to run a batch parsing run across a documentation directory.

    Args:
        input_dir: Directory containing input docs.
        output_dir: Directory to output definitions.
        report_path: Optional markdown report file path.
        protocol: Webdyn protocol string.
        category: Equipment category.
        manufacturer: Equipment manufacturer.
        tag: Enable semantic tagging.
        strict: Enforce strict certification checks.
        force: Overwrite existing outputs.
        workers: Parallel worker count.

    Returns:
        dict[str, Any]: Batch summary results.
    """
    parser = BatchModbusParser(
        protocol=protocol,
        category=category,
        manufacturer=manufacturer,
        tag=tag,
        strict=strict,
        force=force,
        workers=workers,
        consolidate=consolidate,
    )
    return parser.process_directory(input_dir, output_dir, report_path=report_path)
