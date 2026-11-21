#!/usr/bin/env python3
"""Repository-only regression gate for newly implemented Word MCP providers.

No Office process, file mutation, network request or Word COM integration test
is performed. Source presence is NOT proof of runtime correctness.
"""
from __future__ import annotations

import ast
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
check(status == {"code_present_unverified": 280, "not_implemented": 0},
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

check(len(methods) == 313, f"Expected 313 source-only methods, got {len(methods)}")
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

scoped = {
    "W-01-018": "WordOpenApprovedRecoveryCandidate",
    "W-10-019": "WordOptimizeEmbeddedJpegsToNewDocx",
    "W-15-004": "WordLocalGrammarSuggestions",
    "W-15-007": "WordAuditSavedDocxAccessibility",
    "W-15-010": "WordAzureTranslateRange",
    "W-16-015": "WordListSavedDocxLandmarks",
}
by_id = {r["ID"]: r for r in records}
for feature_id, tool in scoped.items():
    row = by_id[feature_id]
    check(row["MCP tool"] == tool, "Wrong mapped backend for " + feature_id)
    check("scoped" in row["Feature"] or "not Microsoft Editor" in row["Feature"] or
          "configured" in row["Feature"],
          "Scope limitation absent for " + feature_id)
    check(row["MSMCP status"] == "code_present_unverified",
          "Scoped source must never be labeled verified: " + feature_id)

language = (SOURCE / "WordLanguageServiceTools.cs").read_text(encoding="utf-8")
image = (SOURCE / "WordImageOptimizationTools.cs").read_text(encoding="utf-8")
accessibility = (SOURCE / "WordOoXmlAccessibilityTools.cs").read_text(encoding="utf-8")
recovery = (SOURCE / "WordRecoveryCandidateTools.cs").read_text(encoding="utf-8")
check("MSMCP_ENABLE_TRANSLATION_NETWORK" in language and
      "MSMCP_AZURE_TRANSLATOR_KEY" in language and
      "WordContext.Approve" in language and
      "preview_only" in language,
      "Azure translation must require opt-in, credential and explicit local approval")
check("127.0.0.1:8081/v2/check" in language and
      "UseProxy = false" in language and
      "AllowAutoRedirect = false" in language,
      "Local grammar must never fall back to third-party public endpoints")
check("MSMCP_ENABLE_IMAGE_REENCODE" in image and
      "FileMode.CreateNew" in image and
      "SHA256.HashData" in image and
      "_xmlsignatures/" in image and
      "originalModified = false" in image,
      "JPEG optimization must be non-overwriting, signed-docx refusing and hashed")
check("DtdProcessing.Prohibit" in accessibility and
      "partial_ooxml_accessibility_audit" in accessibility and
      "saved_docx_only" in accessibility,
      "Accessibility checker must be XML safe, saved-only and scoped")
check("MSMCP_ALLOWED_RECOVERY_FILES" in recovery and
      "FileMode.CreateNew" in recovery and
      "ReadOnly: true" in recovery and
      "MSMCP_ENABLE_RECOVERY_IO" in recovery,
      "Recovery must be exact-allowlisted, consented and non-overwriting")

# Keep the new live-read test syntactically valid and demonstrably default-deny.
live_smoke = (ROOT / "scripts" / "word-live-read-smoke.py").read_text(encoding="utf-8")
ast.parse(live_smoke, filename="scripts/word-live-read-smoke.py")
check("MSMCP_ALLOWED_FILES" in live_smoke and
      "not k.startswith(\"MSMCP_\")" in live_smoke and
      "WordOverview" in live_smoke and
      "WordReadTextSpan" in live_smoke and
      "WordListParagraphs" in live_smoke and
      "mutations\": 0" in live_smoke,
      "Live Word smoke must use a one-file allowlist, strip inherited opt-ins, read only and claim no mutations")

workflow_dir = ROOT / ".github" / "workflows"
check(not workflow_dir.exists() or not any(p.is_file()
      for p in workflow_dir.rglob("*")),
      "Only the separately authorized one-shot workflow on main may use GitHub Actions")

print("PASS: 313 Word MCP source definitions, 280/280 narrowly scoped source mappings.")
print("NOT VERIFIED: Windows compile, real Word COM, provider credentials or full Microsoft Editor / Accessibility Checker parity.")
