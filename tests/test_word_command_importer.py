#!/usr/bin/env python3
"""Dependency-free tests of Word command XLSX importer; no Office or network."""
import importlib.util
import pathlib
import tempfile
import zipfile

ROOT = pathlib.Path(__file__).resolve().parents[1]
SPEC = importlib.util.spec_from_file_location(
    "word_catalog", ROOT / "scripts" / "refresh_word_commands.py")
assert SPEC is not None and SPEC.loader is not None
module = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(module)

def main():
    with tempfile.TemporaryDirectory(prefix="msmcp-word-command-test-") as temp:
        path = pathlib.Path(temp) / "official-fixture.xlsx"
        files = {
            "xl/workbook.xml": (
                '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
                'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
                '<sheets><sheet name="Commands" sheetId="1" r:id="rId1"/></sheets></workbook>'
            ),
            "xl/_rels/workbook.xml.rels": (
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                '<Relationship Id="rId1" Target="worksheets/sheet1.xml" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"/>'
                '</Relationships>'
            ),
            "xl/sharedStrings.xml": (
                '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<si><t>Command Name</t></si><si><t>PasteSpecial</t></si></sst>'
            ),
            "xl/worksheets/sheet1.xml": (
                '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<sheetData>'
                '<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="inlineStr">'
                '<is><t>ID</t></is></c></row>'
                '<row r="2"><c r="A2" t="s"><v>1</v></c><c r="B2"><v>42</v></c></row>'
                '</sheetData></worksheet>'
            )
        }
        with zipfile.ZipFile(path, "w") as zipped:
            for name, value in files.items():
                zipped.writestr(name, value)
        rows, sheets = module.extract_workbook(path)
        assert sheets == 1
        assert len(rows) == 3, rows
        assert rows[0][:3] == ["Upstream Sheet", "Upstream Row", "Official Source URL"]
        assert rows[1][3:] == ["Command Name", "ID"], rows[1]
        assert rows[2][3:] == ["PasteSpecial", "42"], rows[2]
        assert module.column_label(0) == "A"
        assert module.column_label(26) == "AA"
        assert module.column_index("AA20") == 26
        print("PASS: local OpenXML shared-string / inline-string / numeric importer fixture")

if __name__ == "__main__":
    main()
