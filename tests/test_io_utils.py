"""
Unit tests for DefFileGenerator.io_utils filesystem safeguards and helper functions.
"""

import os
import tempfile
import unittest
from pathlib import Path

from DefFileGenerator.io_utils import (
    atomic_copy_file,
    decode_definition_bytes,
    definition_preview,
    find_definition_file,
    iter_definition_csvs,
    paths_refer_to_same_file,
    reject_nul_bytes,
    staged_text_output,
)


class TestIOUtils(unittest.TestCase):
    def test_definition_preview_normal_and_limit(self) -> None:
        """Verifies definition_preview returns correctly mapped rows up to the limit."""
        csv_content = (
            "modbusRTU;Inverter;Vendor;Model;;;;;;;\n"
            "1;1;10001;U16;;Coil Tag 1;coil_tag1;1.0;0.0;;1\n"
            "1;2;10002;U16;;Discrete Tag;disc_tag;1.0;0.0;;2\n"
            "1;3;40001;U16;;Holding Tag;hold_tag;1.0;0.0;W;4\n"
            "1;4;30001;U16;;Input Tag;input_tag;1.0;0.0;V;3\n"
            "1;99;50001;U16;;Custom Tag;custom_tag;1.0;0.0;;4\n"
        )
        preview = definition_preview(csv_content, limit=3)
        self.assertEqual(len(preview), 3)

        self.assertEqual(preview[0]["RegisterType"], "Coils")
        self.assertEqual(preview[0]["Address"], "10001")
        self.assertEqual(preview[0]["Tag"], "coil_tag1")

        self.assertEqual(preview[1]["RegisterType"], "Discrete Inputs")
        self.assertEqual(preview[2]["RegisterType"], "Holding Register")

    def test_definition_preview_truncated_and_empty_rows(self) -> None:
        """Verifies definition_preview handles short/truncated rows and empty lines without error."""
        csv_content = (
            "header\n"
            "1;3\n"  # Truncated row: only 2 fields
            "\n"  # Empty line
            "1;4;30001;U16\n"  # Truncated row: only 4 fields
            "1;1;10001;U16;;Name;Tag;1;0;V;4;extra\n"  # Extra fields
        )
        preview = definition_preview(csv_content, limit=10)
        self.assertEqual(len(preview), 3)

        self.assertEqual(preview[0]["RegisterType"], "Holding Register")
        self.assertEqual(preview[0]["Address"], "")
        self.assertEqual(preview[0]["Action"], "")

        self.assertEqual(preview[1]["RegisterType"], "Input Register")
        self.assertEqual(preview[1]["Address"], "30001")
        self.assertEqual(preview[1]["Name"], "")

        self.assertEqual(preview[2]["RegisterType"], "Coils")
        self.assertEqual(preview[2]["Unit"], "V")
        self.assertEqual(preview[2]["Action"], "4")

    def test_paths_refer_to_same_file(self) -> None:
        """Verifies paths_refer_to_same_file accurately identifies identical files and distinct paths."""
        with tempfile.NamedTemporaryFile(delete=False) as f:
            path1 = f.name

        try:
            path1_relative = os.path.join(os.path.dirname(path1), ".", os.path.basename(path1))
            self.assertTrue(paths_refer_to_same_file(path1, path1_relative))

            path2 = path1 + "_different"
            self.assertFalse(paths_refer_to_same_file(path1, path2))
        finally:
            if os.path.exists(path1):
                os.unlink(path1)

    def test_staged_text_output_atomic_write(self) -> None:
        """Verifies staged_text_output writes atomically and cleans up on error."""
        with tempfile.TemporaryDirectory() as tmpdir:
            target_path = os.path.join(tmpdir, "output.txt")

            with staged_text_output(target_path) as out:
                out.write("Hello Atomic World\n")

            self.assertTrue(os.path.exists(target_path))
            with open(target_path, encoding="utf-8") as f:
                content = f.read()
            self.assertEqual(content, "Hello Atomic World\n")

            # Error handling during staged write
            target_path_err = os.path.join(tmpdir, "failed_output.txt")
            with self.assertRaises(RuntimeError):
                with staged_text_output(target_path_err) as out:
                    out.write("Partial write")
                    raise RuntimeError("Simulated crash during write")

            self.assertFalse(os.path.exists(target_path_err))

    def test_iter_definition_csvs_nested_and_prunes_sources(self) -> None:
        """Verifies iter_definition_csvs traverses nested folders and prunes sources/ trees."""
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            root_csv = root / "INV_Root.csv"
            nested_csv = root / "SMA" / "Tripower" / "INV_SMA_STP.csv"
            other_ext = root / "SMA" / "Tripower" / "INV_SMA_STP.ini"
            root_sources_csv = root / "sources" / "raw.csv"
            nested_sources_csv = root / "SMA" / "sources" / "nested_dir" / "manual.csv"

            for path in (
                root_csv,
                nested_csv,
                other_ext,
                root_sources_csv,
                nested_sources_csv,
            ):
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_text("dummy\n", encoding="utf-8")

            found = iter_definition_csvs(root)
            self.assertEqual(found, sorted([root_csv, nested_csv], key=lambda p: p.as_posix()))

            filtered = iter_definition_csvs(root, pattern="INV_SMA_*.csv")
            self.assertEqual(filtered, [nested_csv])

            self.assertEqual(iter_definition_csvs(root / "nonexistent"), [])

    def test_iter_definition_csvs_posix_case_order_deterministic(self) -> None:
        """Verifies iter_definition_csvs sorts in ASCII POSIX order across OSes."""
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            upper_first = root / "ABB" / "LM1" / "WebdynSunPM" / "A.csv"
            legacy_second = root / "ABB" / "Legacy_1" / "WebdynSunPM" / "B.csv"
            lower_third = root / "ABB" / "alpha" / "WebdynSunPM" / "C.csv"
            for path in (lower_third, legacy_second, upper_first):
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_text("dummy\n", encoding="utf-8")

            self.assertEqual(
                iter_definition_csvs(root),
                [upper_first, legacy_second, lower_third],
            )

    def test_find_definition_file_exact_direct_and_nested(self) -> None:
        """Verifies find_definition_file resolves direct matches and nested <Manufacturer>/<Range>/ files."""
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            direct_file = root / "INV_Direct.csv"
            direct_file.write_text("direct\n", encoding="utf-8")

            nested_file = root / "Fronius" / "Primo" / "INV_Fronius_Primo.csv"
            nested_file.parent.mkdir(parents=True, exist_ok=True)
            nested_file.write_text("nested\n", encoding="utf-8")

            self.assertEqual(find_definition_file(root, "INV_Direct.csv"), direct_file)

            resolved_nested = find_definition_file(root, "INV_Fronius_Primo.csv")
            self.assertEqual(resolved_nested, nested_file)
            self.assertEqual(resolved_nested.name, "INV_Fronius_Primo.csv")

            missing = find_definition_file(root, "INV_Does_Not_Exist.csv")
            self.assertEqual(missing, root / "INV_Does_Not_Exist.csv")
            self.assertFalse(missing.exists())

    def test_find_definition_file_case_insensitive_fallback(self) -> None:
        """Verifies find_definition_file falls back to case-insensitive match when exact name is absent."""
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            nested_file = root / "Chint" / "Meters" / "MET_Chint_DTSU666.csv"
            nested_file.parent.mkdir(parents=True, exist_ok=True)
            nested_file.write_text("meter\n", encoding="utf-8")

            resolved = find_definition_file(root, "MET_CHINT_DTSU666.csv")
            self.assertEqual(resolved, nested_file)
            self.assertEqual(resolved.parent, nested_file.parent)
            self.assertEqual(resolved.name, "MET_Chint_DTSU666.csv")

    def test_find_definition_file_prefers_exact_over_case_insensitive_in_subdirs(self) -> None:
        """Verifies exact filename match in another subdirectory beats earlier case-insensitive match."""
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            case_variant = root / "AAA_Brand" / "Range1" / "MET_Chint_DTSU666.csv"
            exact_match = root / "ZZZ_Brand" / "Range2" / "MET_CHINT_DTSU666.csv"
            for path in (case_variant, exact_match):
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_text("data\n", encoding="utf-8")

            resolved = find_definition_file(root, "MET_CHINT_DTSU666.csv")
            self.assertEqual(resolved, exact_match)
            self.assertEqual(resolved.parent, exact_match.parent)
            self.assertEqual(resolved.name, "MET_CHINT_DTSU666.csv")

    def test_find_definition_file_prunes_sources_directories(self) -> None:
        """Verifies find_definition_file never returns matches inside sources/ subdirectories."""
        with tempfile.TemporaryDirectory() as tmpdir:
            root = Path(tmpdir)
            sources_only = root / "SMA" / "sources" / "INV_SourcesOnly.csv"
            sources_only.parent.mkdir(parents=True, exist_ok=True)
            sources_only.write_text("raw\n", encoding="utf-8")

            resolved_missing = find_definition_file(root, "INV_SourcesOnly.csv")
            self.assertEqual(resolved_missing, root / "INV_SourcesOnly.csv")
            self.assertFalse(resolved_missing.exists())

            root_sources_only = root / "sources" / "INV_RootSourcesOnly.csv"
            root_sources_only.parent.mkdir(parents=True, exist_ok=True)
            root_sources_only.write_text("raw\n", encoding="utf-8")

            resolved_root_missing = find_definition_file(root, "INV_RootSourcesOnly.csv")
            self.assertEqual(resolved_root_missing, root / "INV_RootSourcesOnly.csv")
            self.assertFalse(resolved_root_missing.exists())

            # When a copy exists inside sources/ and outside sources/, only outside copy is returned
            in_sources = root / "AAA" / "sources" / "INV_Valid.csv"
            in_prod = root / "ZZZ" / "Range" / "INV_Valid.csv"
            for path in (in_sources, in_prod):
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_text("data\n", encoding="utf-8")

            resolved_valid = find_definition_file(root, "INV_Valid.csv")
            self.assertEqual(resolved_valid, in_prod)
            self.assertEqual(resolved_valid.parent, in_prod.parent)

    def test_find_definition_file_blocks_parent_traversal_and_atomic_copy(self) -> None:
        """Path traversal outside root is rejected while atomic_copy_file copies bytes safely."""
        with tempfile.TemporaryDirectory() as tmpdir:
            base = Path(tmpdir)
            root = base / "catalog"
            root.mkdir()
            outside = base / "secret.csv"
            outside.write_text("outside", encoding="utf-8")

            with self.assertRaises(ValueError):
                find_definition_file(root, "../secret.csv")

            src = base / "src.bin"
            dst = root / "nested" / "dst.bin"
            src.write_bytes(b"\x00\x01\x02hello\r\n")
            atomic_copy_file(src, dst)
            self.assertEqual(dst.read_bytes(), b"\x00\x01\x02hello\r\n")

    def test_atomic_replace_retries_transient_windows_permission_error(self) -> None:
        """Transient PermissionError during Windows os.replace retries and succeeds cleanly."""
        from unittest.mock import patch

        from DefFileGenerator import io_utils

        with tempfile.TemporaryDirectory() as tmpdir:
            target = os.path.join(tmpdir, "retry.txt")
            real_replace = os.replace
            calls = {"count": 0}

            def flaky_replace(src: str, dst: str) -> None:
                calls["count"] += 1
                if calls["count"] <= 2:
                    raise PermissionError(13, "Transient AV lock")
                real_replace(src, dst)

            with (
                patch.object(io_utils.os, "name", "nt"),
                patch.object(io_utils.os, "replace", side_effect=flaky_replace),
                patch.object(io_utils.time, "sleep"),
            ):
                with staged_text_output(target) as out:
                    out.write("resilient\n")

            self.assertEqual(calls["count"], 3)
            self.assertEqual(Path(target).read_text(encoding="utf-8"), "resilient\n")

    def test_reject_nul_bytes_shared_invariant(self) -> None:
        """The shared NUL guard accepts clean text and reports the canonical label-scoped error."""
        reject_nul_bytes("Modbus;Inverter;Acme;M1;;;;;;;\r\n")
        with self.assertRaisesRegex(ValueError, r"^Binary NUL bytes detected in Definition CSV\.$"):
            reject_nul_bytes("Power\x00Bad", "Definition CSV")

    def test_decode_definition_bytes_screens_decoded_text_for_nul_in_all_encodings(self) -> None:
        """NUL detection applies to decoded text for UTF-8 and Windows-1252, not just UTF-16."""

        class NulDecodingBytes(bytes):
            def decode(self, encoding: str = "utf-8", errors: str = "strict") -> str:  # type: ignore[override]
                if encoding in {"utf-8-sig", "windows-1252"}:
                    return "Power\x00Bad"
                return super().decode(encoding, errors)

        valid_utf8 = b"Modbus;Inverter;Acme;M1;;;;;;;\r\n1;3;0;U16;;Power;P_AC;1;0;W;4\r\n"
        cp1252_probe = b"\x81"
        for raw in (NulDecodingBytes(valid_utf8), NulDecodingBytes(cp1252_probe)):
            with self.assertRaisesRegex(
                ValueError, r"^Binary NUL bytes detected in Definition CSV\.$"
            ):
                decode_definition_bytes(raw, "Definition CSV")

        self.assertIn("Power", decode_definition_bytes(valid_utf8, "Definition CSV"))


if __name__ == "__main__":
    unittest.main()
