"""WebdynSunPM definition file generator and documentation parser."""

from __future__ import annotations

import importlib
from typing import TYPE_CHECKING, Any

from DefFileGenerator._version import __version__

if TYPE_CHECKING:
    from DefFileGenerator.def_gen import (
        CSVHeaderConfig,
        Generator,
        GeneratorConfig,
        RegisterEntry,
        ValidationIssue,
        ValidationReport,
        WebdynDefConfig,
    )
    from DefFileGenerator.extractor import Extractor

if TYPE_CHECKING:
    from DefFileGenerator.batch_parser import BatchModbusParser, batch_parse
    from DefFileGenerator.excel_modbus_extractor import (
        ExcelModbusExtractor,
        extract_excel_modbus,
    )
    from DefFileGenerator.knowledge_miner import (
        SUNPM_CANONICAL_TAGS,
        SUNPM_LEGACY_TO_CANONICAL,
        DatasetKnowledge,
        DefinitionAuditIssue,
        DefinitionAuditReport,
        audit_definition_file,
        audit_definitions_directory,
        auto_fix_definition_file,
        enrich_definition_file,
        enrich_definition_rows,
        infer_sunpm_tag,
        infer_webdyn_tag,
        is_canonical_sunpm_tag,
        normalize_tag_to_sunpm,
        train_knowledge_from_definitions,
    )
    from DefFileGenerator.pdf_parser import PDFModbusParser, parse_pdf_modbus
    from DefFileGenerator.report_generator import (
        DefinitionFileStats,
        DirectoryReportStats,
        analyze_definition_file,
        analyze_definitions_directory,
        export_report_json,
        generate_directory_technical_report,
        generate_single_definition_report,
    )
    from DefFileGenerator.vendors.dyness import (
        DynessDefinitionGenerator,
        DynessProtocolParser,
        generate_dyness_definitions,
    )

_LAZY_EXPORTS: dict[str, tuple[str, str]] = {
    "CSVHeaderConfig": ("DefFileGenerator.def_gen", "CSVHeaderConfig"),
    "Extractor": ("DefFileGenerator.extractor", "Extractor"),
    "Generator": ("DefFileGenerator.def_gen", "Generator"),
    "GeneratorConfig": ("DefFileGenerator.def_gen", "GeneratorConfig"),
    "RegisterEntry": ("DefFileGenerator.def_gen", "RegisterEntry"),
    "ValidationIssue": ("DefFileGenerator.def_gen", "ValidationIssue"),
    "ValidationReport": ("DefFileGenerator.def_gen", "ValidationReport"),
    "WebdynDefConfig": ("DefFileGenerator.def_gen", "WebdynDefConfig"),
    "BatchModbusParser": ("DefFileGenerator.batch_parser", "BatchModbusParser"),
    "batch_parse": ("DefFileGenerator.batch_parser", "batch_parse"),
    "ExcelModbusExtractor": ("DefFileGenerator.excel_modbus_extractor", "ExcelModbusExtractor"),
    "extract_excel_modbus": ("DefFileGenerator.excel_modbus_extractor", "extract_excel_modbus"),
    "SUNPM_CANONICAL_TAGS": ("DefFileGenerator.knowledge_miner", "SUNPM_CANONICAL_TAGS"),
    "SUNPM_LEGACY_TO_CANONICAL": ("DefFileGenerator.knowledge_miner", "SUNPM_LEGACY_TO_CANONICAL"),
    "DatasetKnowledge": ("DefFileGenerator.knowledge_miner", "DatasetKnowledge"),
    "DefinitionAuditIssue": ("DefFileGenerator.knowledge_miner", "DefinitionAuditIssue"),
    "DefinitionAuditReport": ("DefFileGenerator.knowledge_miner", "DefinitionAuditReport"),
    "audit_definition_file": ("DefFileGenerator.knowledge_miner", "audit_definition_file"),
    "audit_definitions_directory": (
        "DefFileGenerator.knowledge_miner",
        "audit_definitions_directory",
    ),
    "auto_fix_definition_file": ("DefFileGenerator.knowledge_miner", "auto_fix_definition_file"),
    "enrich_definition_file": ("DefFileGenerator.knowledge_miner", "enrich_definition_file"),
    "enrich_definition_rows": ("DefFileGenerator.knowledge_miner", "enrich_definition_rows"),
    "infer_sunpm_tag": ("DefFileGenerator.knowledge_miner", "infer_sunpm_tag"),
    "infer_webdyn_tag": ("DefFileGenerator.knowledge_miner", "infer_webdyn_tag"),
    "is_canonical_sunpm_tag": ("DefFileGenerator.knowledge_miner", "is_canonical_sunpm_tag"),
    "normalize_tag_to_sunpm": ("DefFileGenerator.knowledge_miner", "normalize_tag_to_sunpm"),
    "train_knowledge_from_definitions": (
        "DefFileGenerator.knowledge_miner",
        "train_knowledge_from_definitions",
    ),
    "PDFModbusParser": ("DefFileGenerator.pdf_parser", "PDFModbusParser"),
    "parse_pdf_modbus": ("DefFileGenerator.pdf_parser", "parse_pdf_modbus"),
    "DefinitionFileStats": ("DefFileGenerator.report_generator", "DefinitionFileStats"),
    "DirectoryReportStats": ("DefFileGenerator.report_generator", "DirectoryReportStats"),
    "analyze_definition_file": ("DefFileGenerator.report_generator", "analyze_definition_file"),
    "analyze_definitions_directory": (
        "DefFileGenerator.report_generator",
        "analyze_definitions_directory",
    ),
    "export_report_json": ("DefFileGenerator.report_generator", "export_report_json"),
    "generate_directory_technical_report": (
        "DefFileGenerator.report_generator",
        "generate_directory_technical_report",
    ),
    "generate_single_definition_report": (
        "DefFileGenerator.report_generator",
        "generate_single_definition_report",
    ),
    "DynessDefinitionGenerator": ("DefFileGenerator.vendors.dyness", "DynessDefinitionGenerator"),
    "DynessProtocolParser": ("DefFileGenerator.vendors.dyness", "DynessProtocolParser"),
    "generate_dyness_definitions": (
        "DefFileGenerator.vendors.dyness",
        "generate_dyness_definitions",
    ),
}


def __getattr__(name: str) -> Any:
    """Lazily resolve heavy optional/secondary exports on attribute access."""
    target = _LAZY_EXPORTS.get(name)
    if target is None:
        raise AttributeError(f"module {__name__!r} has no attribute {name!r}")
    module_name, attr_name = target
    module = importlib.import_module(module_name)
    value = getattr(module, attr_name)
    globals()[name] = value
    return value


def __dir__() -> list[str]:
    """Include lazy exports in dir(DefFileGenerator)."""
    return sorted(set(globals()) | set(_LAZY_EXPORTS))


__all__ = [
    "__version__",
    "BatchModbusParser",
    "CSVHeaderConfig",
    "DatasetKnowledge",
    "DefinitionAuditIssue",
    "DefinitionAuditReport",
    "DefinitionFileStats",
    "DirectoryReportStats",
    "DynessDefinitionGenerator",
    "DynessProtocolParser",
    "ExcelModbusExtractor",
    "Extractor",
    "Generator",
    "GeneratorConfig",
    "PDFModbusParser",
    "RegisterEntry",
    "SUNPM_CANONICAL_TAGS",
    "SUNPM_LEGACY_TO_CANONICAL",
    "ValidationIssue",
    "ValidationReport",
    "WebdynDefConfig",
    "analyze_definition_file",
    "analyze_definitions_directory",
    "audit_definition_file",
    "audit_definitions_directory",
    "auto_fix_definition_file",
    "batch_parse",
    "enrich_definition_file",
    "enrich_definition_rows",
    "export_report_json",
    "extract_excel_modbus",
    "generate_directory_technical_report",
    "generate_dyness_definitions",
    "generate_single_definition_report",
    "infer_sunpm_tag",
    "infer_webdyn_tag",
    "is_canonical_sunpm_tag",
    "normalize_tag_to_sunpm",
    "parse_pdf_modbus",
    "train_knowledge_from_definitions",
]
