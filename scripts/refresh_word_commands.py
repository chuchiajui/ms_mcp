#!/usr/bin/env python3
"""Extract EVERY row from Microsoft's official Word Fluent UI command XLSX.

The upstream workbook is a list of UI control identifiers, not a list of
Word COM capabilities. This script uses Python's stdlib ZIP/XML parser and
does not execute macros, use Microsoft Office or invoke GitHub Actions.

Usage:
  python scripts/refresh_word_commands.py --xlsx path/to/wordcontrols.xlsx \
      --output docs/WORD_UPSTREAM_COMMANDS.csv

Official source:
https://github.com/OfficeDev/office-fluent-ui-command-identifiers/blob/main/Microsoft%20365/Current%20Channel/wordcontrols.xlsx
"""
from __future__ import annotations

import argparse
import csv
import pathlib
import re
import xml.etree.ElementTree as ET
import zipfile

S = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
D = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"s": S, "r": D, "p": P}
OFFICIAL_SOURCE = (
    "https://github.com/OfficeDev/office-fluent-ui-command-identifiers/"
    "blob/main/Microsoft%20365/Current%20Channel/wordcontrols.xlsx"
)

def column_index(cell_ref: str) -> int:
    match = re.match(r"^([A-Z]+)", cell_ref.upper())
    if not match:
        raise ValueError("Unexpected XLSX cell address")
    value = 0
    for letter in match.group(1):
        value = value * 26 + ord(letter) - ord("A") + 1
    return value - 1

def column_label(index: int) -> str:
    index += 1
    name = ""
    while index:
        index, remainder = divmod(index - 1, 26)
        name = chr(ord("A") + remainder) + name
    return name

def text_of_rich_element(parent: ET.Element) -> str:
    return "".join(t.text or "" for t in parent.findall(".//s:t", NS))

def extract_workbook(source_path: pathlib.Path) -> tuple[list[list[str]], int]:
    records: list[tuple[str, int, dict[int, str]]] = []
    with zipfile.ZipFile(source_path, "r") as archive:
        entries = set(archive.namelist())
        if "xl/workbook.xml" not in entries or "xl/_rels/workbook.xml.rels" not in entries:
            raise ValueError("File is not a supported Office Open XML workbook")
        if len(entries) > 1000:
            raise ValueError("Workbook has unusually many ZIP entries; refusing")

        shared: list[str] = []
        if "xl/sharedStrings.xml" in entries:
            root = ET.fromstring(archive.read("xl/sharedStrings.xml"))
            shared = [text_of_rich_element(si)
                      for si in root.findall("s:si", NS)]
            if len(shared) > 500_000:
                raise ValueError("Workbook contains too many shared strings")

        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        by_id = {r.attrib["Id"]: r.attrib.get("Target", "")
                 for r in rels.findall("p:Relationship", NS)}
        workbook = ET.fromstring(archive.read("xl/workbook.xml"))
        sheets = workbook.findall("s:sheets/s:sheet", NS)
        if len(sheets) > 50:
            raise ValueError("Workbook contains too many worksheets")

        for sheet in sheets:
            sheet_name = sheet.attrib.get("name", "Sheet")
            rel_id = sheet.attrib.get(f"{{{D}}}id")
            target = by_id.get(rel_id or "", "")
            # Only Office worksheet relationship paths are allowed.
            clean = target.lstrip("/")
            if clean.startswith("xl/"):
                path = clean
            else:
                path = "xl/" + clean
            if not re.fullmatch(r"xl/worksheets/[A-Za-z0-9_.-]+\.xml", path):
                raise ValueError("Unexpected XLSX worksheet relationship path")
            if path not in entries:
                raise ValueError("Worksheet missing: " + path)

            if archive.getinfo(path).file_size > 30_000_000:
                raise ValueError("Oversized worksheet XML; refusing")
            ws_root = ET.fromstring(archive.read(path))
            for row in ws_root.findall(".//s:sheetData/s:row", NS):
                row_number = int(row.attrib.get("r", "0"))
                if row_number < 1 or row_number > 300000:
                    raise ValueError("Invalid row number")
                cells: dict[int, str] = {}
                for cell in row.findall("s:c", NS):
                    idx = column_index(cell.attrib.get("r", "A1"))
                    if idx > 200:
                        raise ValueError("Unexpectedly wide worksheet")
                    cell_type = cell.attrib.get("t", "")
                    if cell_type == "inlineStr":
                        inline = cell.find("s:is", NS)
                        value = text_of_rich_element(inline) if inline is not None else ""
                    else:
                        val = cell.find("s:v", NS)
                        raw = val.text if val is not None and val.text else ""
                        if cell_type == "s" and raw:
                            ref = int(raw)
                            if ref < 0 or ref >= len(shared):
                                raise ValueError("Invalid shared string index")
                            value = shared[ref]
                        else:
                            value = raw
                    if value:
                        cells[idx] = value
                if cells:
                    records.append((sheet_name, row_number, cells))

    if not records:
        raise ValueError("The command workbook contained no nonempty rows")
    max_col = max(max(cells) for _, _, cells in records)
    if max_col > 200 or len(records) > 300000:
        raise ValueError("Workbook exceeds configured bounds")
    headers = ["Upstream Sheet", "Upstream Row", "Official Source URL"] + [
        f"Column {column_label(i)}" for i in range(max_col + 1)
    ]
    rows = [headers]
    for sheet_name, number, values in records:
        rows.append([sheet_name, str(number), OFFICIAL_SOURCE] + [
            values.get(i, "") for i in range(max_col + 1)
        ])
    return rows, len(sheets)

def main() -> None:
    ap = argparse.ArgumentParser(description="Export official Word UI control rows to CSV.")
    ap.add_argument("--xlsx", required=True, type=pathlib.Path)
    ap.add_argument("--output", required=True, type=pathlib.Path)
    args = ap.parse_args()
    rows, sheets = extract_workbook(args.xlsx)
    args.output.parent.mkdir(parents=True, exist_ok=True)
    # Excel and spreadsheet viewers may interpret =/+/−/@ prefixes as formulas.
    # Prefix only for presentation, preserving content visible to the reader.
    def safe(value: str) -> str:
        return "'" + value if value.lstrip().startswith(("=", "+", "-", "@")) else value
    with args.output.open("w", encoding="utf-8-sig", newline="") as file:
        writer = csv.writer(file)
        for row in rows:
            writer.writerow([safe(value) for value in row])
    print(f"Exported {len(rows)-1} original rows from {sheets} worksheets to {args.output}.")
    print("This preserves UI-control source rows, NOT a claim of COM feature parity.")

if __name__ == "__main__":
    main()
