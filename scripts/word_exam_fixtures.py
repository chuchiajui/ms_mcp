#!/usr/bin/env python3
"""Generate disposable synthetic Word exam files using only Python stdlib.

Creates basic OOXML fixtures, NOT fully configured native Word chart,
SmartArt, comment threads, signatures, templates, mail merge connections or
protected documents. Those require desktop Word and a human examiner.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import pathlib
import struct
import xml.etree.ElementTree as ET
import zipfile
import zlib
from datetime import datetime, timezone

W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "http://schemas.openxmlformats.org/package/2006/relationships"
ET.register_namespace("w", W)
ET.register_namespace("r", R)


def tag(name: str) -> str:
    return "{" + W + "}" + name


def el(name: str, **attrs: str) -> ET.Element:
    return ET.Element(tag(name), {tag(k): v for k, v in attrs.items()})


def paragraph(text: str, style: str | None = None, page_break: bool = False) -> ET.Element:
    p = el("p")
    if style:
        props = ET.SubElement(p, tag("pPr"))
        ET.SubElement(props, tag("pStyle"), {tag("val"): style})
    if text:
        r = ET.SubElement(p, tag("r"))
        t = ET.SubElement(r, tag("t"))
        t.text = text
    if page_break:
        r = ET.SubElement(p, tag("r"))
        ET.SubElement(r, tag("br"), {tag("type"): "page"})
    return p


def table(rows: list[list[str]]) -> ET.Element:
    t = el("tbl")
    props = ET.SubElement(t, tag("tblPr"))
    ET.SubElement(props, tag("tblBorders"))
    for row in rows:
        tr = ET.SubElement(t, tag("tr"))
        for value in row:
            cell = ET.SubElement(tr, tag("tc"))
            cell.append(paragraph(value))
    return t


def base_body(title: str) -> ET.Element:
    root = el("document")
    body = ET.SubElement(root, tag("body"))
    body.append(paragraph(title, "Title"))
    body.append(paragraph("MSMCP synthetic fixture · All names and data are fictional."))
    return root


def section(root: ET.Element) -> None:
    body = root.find(tag("body"))
    assert body is not None
    sec = ET.SubElement(body, tag("sectPr"))
    ET.SubElement(sec, tag("pgSz"), {tag("w"): "11906", tag("h"): "16838"})
    ET.SubElement(sec, tag("pgMar"), {tag("top"): "1440", tag("right"): "1440",
                                     tag("bottom"): "1440", tag("left"): "1440"})


def research_report() -> ET.Element:
    root = base_body("MSMCP — 50-page synthetic research examination")
    body = root.find(tag("body"))
    assert body is not None
    toc = ET.SubElement(body, tag("p"))
    ET.SubElement(toc, tag("fldSimple"), {tag("instr"): 'TOC \\o "1-3" \\h \\z \\u'})
    for i in range(1, 51):
        body.append(paragraph(f"Research section {i:02d} — simulated findings", "Heading1"))
        body.append(paragraph(
            f"Fixture section {i:02d}. Sample groups use only artificial values. "
            "The same paragraph structure is repeated to provide stable editable "
            "ranges for the Word MCP examination. This is not scientific evidence."
        ))
        body.append(paragraph("Experimental method", "Heading2"))
        body.append(paragraph(
            f"Trial {i:02d} uses a reference value of {i * 3} and an artificial "
            "variance marker. Verify the document rather than interpreting the data."
        ))
        if i % 3 == 0:
            body.append(table([
                ["Sample", "Value", "Limit", "Status"],
                [f"R{i:02d}-A", str(i * 3), "100", "Synthetic"],
                [f"R{i:02d}-B", str(i * 4), "100", "Synthetic"],
            ]))
        if i < 50:
            body.append(paragraph("", page_break=True))
    section(root)
    return root


def review_document(version: str) -> ET.Element:
    root = base_body(f"MSMCP synthetic collaboration review — version {version}")
    body = root.find(tag("body"))
    assert body is not None
    body.append(paragraph("Project scope", "Heading1"))
    body.append(paragraph("Original scope" if version == "A" else "Revised scope"))
    body.append(paragraph("Financial appendix", "Heading1"))
    body.append(table([
        ["Category", "Planned", "Approved"],
        ["Research", "12000", "12000" if version == "A" else "13200"],
        ["Review", "8000", "8000"],
    ]))
    body.append(paragraph(
        "Additional review comments must be created in actual desktop Word, "
        "not inferred from this offline OOXML fixture."
    ))
    section(root)
    return root


def forms_document() -> ET.Element:
    root = base_body("MSMCP synthetic application form")
    body = root.find(tag("body"))
    assert body is not None
    for control_id, title in [(1001, "SyntheticApplicant"),
                              (1002, "SyntheticProject")]:
        sdt = ET.SubElement(body, tag("sdt"))
        props = ET.SubElement(sdt, tag("sdtPr"))
        ET.SubElement(props, tag("alias"), {tag("val"): title})
        ET.SubElement(props, tag("tag"), {tag("val"): title})
        ET.SubElement(props, tag("id"), {tag("val"): str(control_id)})
        ET.SubElement(props, tag("text"))
        content = ET.SubElement(sdt, tag("sdtContent"))
        content.append(paragraph(f"[{title} — fake sample]"))
    body.append(paragraph("The form fields are examples only; test native Word controls separately."))
    section(root)
    return root


def tables_document() -> ET.Element:
    root = base_body("MSMCP synthetic multi-table fixture")
    body = root.find(tag("body"))
    assert body is not None
    for n in range(1, 9):
        body.append(paragraph(f"Table {n}", "Heading1"))
        body.append(table([
            ["Key", "Amount", "Notes"],
            [f"F-{n}-1", str(n * 10), "Synthetic"],
            [f"F-{n}-2", str(n * 20), "Editable"],
        ]))
    section(root)
    return root


def styles_xml() -> bytes:
    styles = el("styles")
    for sid, name in [("Normal", "Normal"), ("Title", "Title"),
                      ("Heading1", "heading 1"), ("Heading2", "heading 2")]:
        s = ET.SubElement(styles, tag("style"),
                          {tag("type"): "paragraph", tag("styleId"): sid})
        ET.SubElement(s, tag("name"), {tag("val"): name})
        if sid.startswith("Heading"):
            p = ET.SubElement(s, tag("pPr"))
            ET.SubElement(p, tag("keepNext"))
    return ET.tostring(styles, encoding="utf-8", xml_declaration=True)


def package(root: ET.Element) -> dict[str, bytes]:
    types = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
</Types>'''
    rels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>'''
    wordrels = '''<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>'''
    return {
        "[Content_Types].xml": types.encode(),
        "_rels/.rels": rels.encode(),
        "word/document.xml": ET.tostring(root, encoding="utf-8", xml_declaration=True),
        "word/styles.xml": styles_xml(),
        "word/_rels/document.xml.rels": wordrels.encode(),
    }


def write_docx(path: pathlib.Path, root: ET.Element) -> None:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as z:
        for filename, content in sorted(package(root).items()):
            meta = zipfile.ZipInfo(filename, date_time=(2020, 1, 1, 0, 0, 0))
            meta.compress_type = zipfile.ZIP_DEFLATED
            z.writestr(meta, content)


def png(size: int = 64) -> bytes:
    pixels = b"".join(b"\x00" + b"\x20\x68\xaf" * size for _ in range(size))
    def chunk(t: bytes, payload: bytes) -> bytes:
        return (struct.pack(">I", len(payload)) + t + payload +
                struct.pack(">I", zlib.crc32(t + payload) & 0xffffffff))
    return (b"\x89PNG\r\n\x1a\n" +
            chunk(b"IHDR", struct.pack(">IIBBBBB", size, size, 8, 2, 0, 0, 0)) +
            chunk(b"IDAT", zlib.compress(pixels)) + chunk(b"IEND", b""))


def build(out: pathlib.Path) -> dict[str, object]:
    if out.exists() and any(out.iterdir()):
        raise ValueError("Refusing to overwrite a non-empty fixture directory.")
    out.mkdir(parents=True, exist_ok=True)
    for name, source in [
        ("research_report.docx", research_report()),
        ("review_A.docx", review_document("A")),
        ("review_B.docx", review_document("B")),
        ("forms.docx", forms_document()),
        ("tables.docx", tables_document()),
    ]:
        write_docx(out / name, source)
    with (out / "mail_merge.csv").open("w", encoding="utf-8-sig", newline="") as f:
        writer = csv.writer(f)
        writer.writerow(["RecordID", "FullName", "Email", "Project", "Budget"])
        for i in range(1, 21):
            writer.writerow([f"P{i:03d}", f"Fictional Student {i:02d}",
                             f"sample{i:02d}@example.invalid",
                             f"Synthetic Project {i % 4 + 1}", i * 1000])
    (out / "chart_data.csv").write_text(
        "Quarter,Revenue,Cost\nQ1,120,70\nQ2,150,80\nQ3,180,95\nQ4,210,110\n",
        encoding="utf-8")
    (out / "icon.svg").write_text(
        '<svg xmlns="http://www.w3.org/2000/svg" width="128" height="128" '
        'viewBox="0 0 128 128"><circle cx="64" cy="64" r="48" '
        'fill="#2867aa"/><rect x="45" y="45" width="38" height="38" '
        'fill="#ffffff"/></svg>\n', encoding="utf-8")
    (out / "sample.png").write_bytes(png())
    files = sorted(p for p in out.iterdir() if p.is_file())
    checksums = {p.name: hashlib.sha256(p.read_bytes()).hexdigest()
                 for p in files}
    result: dict[str, object] = {
        "schema": 1,
        "synthetic_data_only": True,
        "expected_forced_pages": 50,
        "files_sha256": checksums,
        "limitations": [
            "The DOCX files are minimal OOXML packages; verify opening in desktop Word.",
            "Real SmartArt, chart workbooks, threaded comments, tracked revisions, "
            "signatures, protected documents and template parts must be prepared in Word.",
            "No fixture is evidence that any MSMCP tool passed its exam."
        ],
    }
    (out / "fixture_manifest.json").write_text(
        json.dumps(result, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8"
    )
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--out-dir", required=True, type=pathlib.Path)
    args = parser.parse_args()
    try:
        result = build(args.out_dir)
    except (ValueError, OSError) as e:
        parser.error(str(e))
    print(f"Created {len(result['files_sha256'])} synthetic fixture files "
          f"in {args.out_dir}; NO Word tool was tested.")


if __name__ == "__main__":
    main()
