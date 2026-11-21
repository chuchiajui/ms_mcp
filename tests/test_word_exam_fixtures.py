"""Check generated exam fixtures without requiring Microsoft Office."""
from __future__ import annotations

import importlib.util
import pathlib
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile

SCRIPT = pathlib.Path(__file__).resolve().parents[1] / "scripts" / "word_exam_fixtures.py"
spec = importlib.util.spec_from_file_location("word_exam_fixtures", SCRIPT)
assert spec and spec.loader
fixture = importlib.util.module_from_spec(spec)
spec.loader.exec_module(fixture)


class WordFixtureTests(unittest.TestCase):
    def test_creates_disposable_ooxml_and_reports_checksums(self) -> None:
        with tempfile.TemporaryDirectory() as root:
            out = pathlib.Path(root) / "fixtures"
            result = fixture.build(out)
            self.assertEqual(len(result["files_sha256"]), 9)
            for name, digest in result["files_sha256"].items():
                self.assertTrue((out / name).is_file())
                self.assertEqual(len(digest), 64)
            report = out / "research_report.docx"
            with zipfile.ZipFile(report) as z:
                self.assertEqual(z.testzip(), None)
                self.assertIn("word/document.xml", z.namelist())
                xml = ET.fromstring(z.read("word/document.xml"))
                br = xml.findall(".//" + fixture.tag("br"))
                self.assertEqual(sum(b.get(fixture.tag("type")) == "page"
                                     for b in br), 49)
                self.assertTrue(
                    xml.findall(".//" + fixture.tag("tbl")),
                    "Research report should contain test tables."
                )
            for name in ("review_A.docx", "review_B.docx",
                         "forms.docx", "tables.docx"):
                with zipfile.ZipFile(out / name) as z:
                    self.assertIsNone(z.testzip())
                    ET.fromstring(z.read("word/document.xml"))
            self.assertIn("example.invalid",
                          (out / "mail_merge.csv").read_text(encoding="utf-8-sig"))
            self.assertTrue((out / "sample.png").read_bytes().startswith(
                b"\x89PNG\r\n\x1a\n"))
            self.assertIn("<svg ", (out / "icon.svg").read_text(encoding="utf-8"))

    def test_refuses_to_overwrite_existing_fixture_directory(self) -> None:
        with tempfile.TemporaryDirectory() as root:
            out = pathlib.Path(root) / "fixtures"
            fixture.build(out)
            with self.assertRaises(ValueError):
                fixture.build(out)

    def test_fixture_creation_never_claims_word_tool_pass(self) -> None:
        with tempfile.TemporaryDirectory() as root:
            result = fixture.build(pathlib.Path(root) / "fixtures")
            self.assertTrue(result["synthetic_data_only"])
            self.assertEqual(result["expected_forced_pages"], 50)
            self.assertTrue(result["limitations"])


if __name__ == "__main__":
    unittest.main(verbosity=2)
