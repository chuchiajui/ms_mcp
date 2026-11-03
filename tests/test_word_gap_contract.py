#!/usr/bin/env python3
"""Repository-only regression gate for newly implemented Word MCP providers.

No Office process, file mutation, network request or Word COM integration test
is performed. Source presence is NOT proof of runtime correctness.
"""
from __future__ import annotations

import csv
import pathlib
import re

ROOT = pathlib.Path(__file__).resolve().parents[1]
SOURCE = ROOT / "src" / "MSMCP"
MATRIX = ROOT / "docs" / "WORD_CAPABILITY_MATRIX.csv"

def check(condition: bool, explanation: str) -> None:
    if not condition:
        raise AssertionError(explanation)

with MATRIX.open(encoding="utf-8-sig", newline="") as fp:
    records = list(csv.DictReader(fp))

check(len(records) == 280, "Curated capability count must remain explicitly reviewed")
status = {state: sum(row["MSMCP status"] == state for row in records)
          for state in ("code_present_unverified", "not_implemented")}
check(status == {"code_present_unverified": 274, "not_implemented": 6},
      f"Unexpected unreviewed capability statuses: {status}")
check(not any(r["MSMCP status"] in ("locally_verified", "release_verified") for r in records),
      "Source files cannot certify real Word desktop acceptance")

method = re.compile(r"public static string\s+(Word\w+)\s*\(")
decorated = re.compile(
    r"\[McpServerTool[^\]]*\][\s\S]{0,350}?public static string\s+(Word\w+)\s*\(")
methods: dict[str, str] = {}
for path in sorted(SOURCE.glob("Word*.cs")):
    code = path.read_text(encoding="utf-8")
    found = method.findall(code)
    annotations = decorated.findall(code)
    check(sorted(found) == sorted(annotations),
          f"{path.name}: missing MCP method decoration")
    for name in found:
        check(name not in methods, f"Duplicate Word MCP method: {name}")
        methods[name] = path.name

check(len(methods) == 306, f"Expected 306 source-only methods, got {len(methods)}")
for r in records:
    if r["MSMCP status"] == "code_present_unverified":
        check(r["MCP tool"] in methods, f"Dangling catalog method for {r['ID']}")

completion = (SOURCE / "WordCompletionNativeTools.cs").read_text(encoding="utf-8")
mathml = (SOURCE / "WordMathMlImportTools.cs").read_text(encoding="utf-8")
validator = (SOURCE / "WordContentValidationTools.cs").read_text(encoding="utf-8")

check(all(item in completion for item in (
    "MSMCP_ENABLE_SIGNATURE_IO", "MSMCP_ENABLE_FILE_IO",
    "WordContext.IsWritableTarget", "WordContext.Approve",
    "ui_invoked_not_verified", "navigation_outline_only",
    "structural_validation_only", "grammarPassed",
)), "Completion methods must disclose partial UI/COM semantics and protect signature I/O")
check("DtdProcessing.Prohibit" in mathml and
      "MSMCP_ENABLE_CLIPBOARD_IO" in mathml and
      "WordContext.IsWritableTarget" in mathml and
      "WordContext.Approve" in mathml and
      "Clipboard.GetDataObject()" in mathml and
      "Clipboard.SetDataObject" in mathml and
      "clipboard_restore_failed" in mathml and
      "native_equation_present_unverified" in mathml,
      "MathML importer must restrict external input, clipboard I/O and unsupported success claims")
check(mathml.index("WordContext.Approve") < mathml.index("Clipboard.SetDataObject"),
      "Clipboard must remain untouched before user confirmation")
check("TimeSpan.FromMilliseconds(100)" in validator and
      "RegexOptions.CultureInvariant" in validator and
      "WordContext.Read" in validator and
      "expectedControlId" in validator and
      "bounded_rule_validation_only" in validator,
      "Content-control checks must be bounded, static-rule, scoped and honest")

expected_gaps = {
    "W-01-018", "W-10-019", "W-15-004",
    "W-15-007", "W-15-010", "W-16-015",
}
check({r["ID"] for r in records if r["MSMCP status"] == "not_implemented"} ==
      expected_gaps, "Partial Word UI tools must never be mistaken for complete implementations")

workflow_dir = ROOT / ".github" / "workflows"
check(not workflow_dir.exists() or not any(p.is_file()
      for p in workflow_dir.rglob("*")),
      "Only the separately authorized one-shot workflow on main may use GitHub Actions")

print("PASS: 306 Word MCP source definitions, 274/280 mapped, six honest gaps.")
print("NOT VERIFIED: Windows .NET compile, actual Word COM, clipboard import or certificate signing.")
