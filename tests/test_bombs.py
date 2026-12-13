import logging
import os
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

from DefFileGenerator.extractor import Extractor


class TestBombs(unittest.TestCase):
    def setUp(self):
        logging.disable(logging.CRITICAL)
        self.tmpdir = tempfile.TemporaryDirectory()

    def tearDown(self):
        self.tmpdir.cleanup()
        logging.disable(logging.NOTSET)

    def test_excel_zip_bomb(self):
        bomb_path = os.path.join(self.tmpdir.name, "bomb.xlsx")
        with zipfile.ZipFile(bomb_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
            zf.writestr("docProps/app.xml", b"A" * 1024 * 1024 * 10)  # 10MB of 'A's
            zf.writestr("xl/workbook.xml", b"<workbook></workbook>")
            zf.writestr("[Content_Types].xml", b"<Types></Types>")
            zf.writestr("_rels/.rels", b"<Relationships></Relationships>")

        ex = Extractor()
        raw = list(ex.extract_from_excel(bomb_path))
        self.assertTrue(len(raw) > 0)
        tables = list(raw[0])
        self.assertEqual(len(tables), 0)

    def test_pdf_bomb(self):
        bomb_path = os.path.join(self.tmpdir.name, "bomb.pdf")
        with open(bomb_path, "wb") as f:
            f.write(b"%PDF-1.4\n1 0 obj\n<< /Type /Catalog /Pages 2 0 R >>\nendobj\n")
            f.write(b"2 0 obj\n<< /Type /Pages /Count 100000 /Kids [ 3 0 R ] >>\nendobj\n")
            f.write(b"3 0 obj\n<< /Type /Page /Parent 2 0 R >>\nendobj\n")
            f.write(b"trailer\n<< /Root 1 0 R /Size 4 >>\nstartxref\n0\n%%EOF")

        ex = Extractor()
        raw = list(ex.extract_from_pdf(bomb_path))
        self.assertEqual(len(raw), 0)

    def test_csv_field_size(self):
        bomb_path = os.path.join(self.tmpdir.name, "bomb.csv")
        with open(bomb_path, "wb") as f:
            f.write(b"Name,Address\n")
            f.write(b'"' + b"A" * 131072 + b'"' + b",1000\n")

        ex = Extractor()
        raw = list(ex.extract_from_csv(bomb_path))
        self.assertEqual(len(raw), 1)

    def test_hostile_manual_generator_is_bounded_deterministic_and_extractable(self):
        repo_root = Path(__file__).resolve().parents[1]
        first_output = Path(self.tmpdir.name) / "first"
        second_output = Path(self.tmpdir.name) / "second"
        command = [
            sys.executable,
            "scripts/generate_hostile_manuals.py",
            "--count",
            "5",
            "--out",
        ]

        first = subprocess.run(
            [*command, str(first_output)],
            cwd=repo_root,
            capture_output=True,
            text=True,
            timeout=30,
            check=False,
        )
        second = subprocess.run(
            [*command, str(second_output)],
            cwd=repo_root,
            capture_output=True,
            text=True,
            timeout=30,
            check=False,
        )

        self.assertEqual(first.returncode, 0, first.stderr)
        self.assertEqual(second.returncode, 0, second.stderr)
        self.assertEqual(first.stdout, "Generated 5 hostile CSV manuals.\n")
        self.assertEqual(second.stdout, first.stdout)
        self.assertEqual(first.stderr, "")
        self.assertEqual(second.stderr, "")

        first_files = sorted(first_output.glob("*.csv"))
        second_files = sorted(second_output.glob("*.csv"))
        self.assertEqual(
            [path.name for path in first_files],
            [f"hostile_manual_{i:03d}.csv" for i in range(1, 6)],
        )
        self.assertEqual([path.name for path in second_files], [path.name for path in first_files])
        self.assertEqual(
            [path.read_bytes() for path in first_files],
            [path.read_bytes() for path in second_files],
        )
        self.assertTrue(all(path.stat().st_size <= 64 * 1024 for path in first_files))
        self.assertEqual(list(first_output.iterdir()), first_files)

        encodings = set()
        delimiters = set()
        corpus_text = ""
        extractor = Extractor()
        for path in first_files:
            raw = path.read_bytes()
            if raw.startswith((b"\xff\xfe", b"\xfe\xff")):
                encoding = "utf-16"
            elif raw.startswith(b"\xef\xbb\xbf"):
                encoding = "utf-8-sig"
            else:
                try:
                    raw.decode("utf-8")
                except UnicodeDecodeError:
                    encoding = "cp1252"
                else:
                    encoding = "utf-8"
            text = raw.decode(encoding)
            header = text.splitlines()[0]
            delimiters.add("\t" if "\t" in header else ";" if ";" in header else ",")
            encodings.add(encoding)
            corpus_text += text.lower()

            mapped = list(extractor.map_and_clean(extractor.extract_from_csv(str(path))))
            self.assertEqual(len(mapped), 6)
            self.assertTrue(any(row["Type"] == "U64" for row in mapped))
            self.assertTrue(any(row["Type"] == "I64" for row in mapped))

        self.assertGreaterEqual(len(delimiters), 3)
        self.assertGreaterEqual(len(encodings), 4)
        self.assertIn("reserved", corpus_text)
        self.assertGreaterEqual(corpus_text.count("collision"), 10)

        rejected_output = Path(self.tmpdir.name) / "rejected"
        rejected = subprocess.run(
            [
                *command,
                str(rejected_output),
                "--count",
                "51",
            ],
            cwd=repo_root,
            capture_output=True,
            text=True,
            timeout=30,
            check=False,
        )
        self.assertNotEqual(rejected.returncode, 0)
        self.assertFalse(rejected_output.exists())


if __name__ == "__main__":
    unittest.main()
