# Parser Pipeline Agent

- **Scope:** Extraction from PDF, XLSX/XLSM, XLS, CSV, XML (`defusedxml`), and JSON manuals into normalized register dictionaries.
- **Inputs:** `DefFileGenerator/extractor.py`, `DefFileGenerator/normalizer.py`, `sources/`, and synthetic/adversarial manuals.
- **Expected Result:** Deterministic extraction with explicit bounds, safe encoding handling, and structured diagnostics.
- **Stop Conditions:** Reject unbounded loops, unsafe XML parsing, or silent coercion of malformed cells.
