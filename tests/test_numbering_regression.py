"""Regression: apply must emit numbering.xml even when the source docx has none.

Run: python tests/test_numbering_regression.py   (zero dependencies)
"""
import json
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

HERE = Path(__file__).resolve().parent
ROOT = HERE.parent
REFKIT = ROOT / "scripts" / "refkit.py"
FIXTURES = HERE / "fixtures"


def run_cli(*args):
    subprocess.run(
        [sys.executable, str(REFKIT), *args],
        check=True, capture_output=True, text=True,
    )


class NumberingPartRegression(unittest.TestCase):
    def test_source_fixture_has_no_numbering(self):
        with zipfile.ZipFile(FIXTURES / "demo.docx") as z:
            self.assertNotIn("word/numbering.xml", z.namelist())

    def test_rewrite_zip_adds_created_parts(self):
        sys.path.insert(0, str(ROOT / "scripts"))
        import refkit
        with tempfile.TemporaryDirectory() as td:
            src = Path(td) / "src.zip"
            dst = Path(td) / "dst.zip"
            with zipfile.ZipFile(src, "w") as z:
                z.writestr("word/document.xml", b"<x/>")
            refkit.rewrite_zip(str(src), str(dst), {
                "word/document.xml": b"<y/>",
                "word/numbering.xml": b"<w:numbering/>",
            })
            with zipfile.ZipFile(dst) as z:
                self.assertEqual(z.read("word/document.xml"), b"<y/>")
                self.assertEqual(z.read("word/numbering.xml"), b"<w:numbering/>")

    def test_full_pipeline_emits_numbering_and_verifies(self):
        with tempfile.TemporaryDirectory() as td:
            td = Path(td)
            doc_json = td / "document.json"
            plan_json = td / "plan.json"
            out_docx = td / "fixed.docx"
            report_json = td / "report.json"
            run_cli("extract", str(FIXTURES / "demo.docx"), "-o", str(doc_json))
            run_cli("auto-plan", str(doc_json), str(FIXTURES / "demo-entries.json"),
                    "-o", str(plan_json))
            run_cli("apply", str(FIXTURES / "demo.docx"), str(plan_json), "-o", str(out_docx))
            with zipfile.ZipFile(out_docx) as z:
                self.assertIn("word/numbering.xml", z.namelist())
            run_cli("verify", str(out_docx), "--orig", str(FIXTURES / "demo.docx"),
                    "--plan", str(plan_json), "-o", str(report_json))
            report = json.loads(report_json.read_text(encoding="utf-8"))
            self.assertEqual(report["failed"], 0)


if __name__ == "__main__":
    unittest.main()