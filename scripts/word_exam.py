#!/usr/bin/env python3
"""MSMCP Word comprehensive exam: inventory, evidence, grading, release gate.

This program never opens Word or invokes write tools. Desktop Word operations
must be executed separately on disposable, explicitly allowlisted fixtures.
No passing results are synthesized or inferred from source/CI.
"""
from __future__ import annotations

import argparse
import csv
import hashlib
import json
import pathlib
import re
import subprocess
import sys
from datetime import datetime, timezone
from typing import Any

ROOT = pathlib.Path(__file__).resolve().parents[1]
METHOD = re.compile(r"public static string\s+(Word\w+)\s*\(")
DECORATED = re.compile(
    r"\[McpServerTool[^\]]*\][\s\S]{0,350}?public static string\s+(Word\w+)\s*\("
)
GATES = ("source_audit", "windows_build", "mcp_protocol", "policy_security",
         "ooxml_integrity", "word_desktop", "cross_tool_scenarios")
RISK_WORDS = ("Save", "Print", "Delete", "Remove", "Merge", "Password",
              "Protect", "Unprotect", "Sign", "Execute", "Undo", "Redo",
              "CustomXml", "ChartData", "BuildingBlock", "Attach",
              "OpenDocument", "CloseDocument", "Export", "File")
READ_PREFIXES = ("WordList", "WordRead", "WordInspect", "WordOverview",
                 "WordFind", "WordAudit", "WordCheck", "WordCount",
                 "WordGet", "WordThesaurus", "WordSearch")
SCENARIOS = {
    "W-01": "document_lifecycle_and_export",
    "W-02": "text_editing_and_positioning",
    "W-03": "typography_and_font",
    "W-04": "paragraph_formatting",
    "W-05": "styles_and_themes",
    "W-06": "lists_and_headings",
    "W-07": "sections_and_page_layout",
    "W-08": "headers_footers_and_watermarks",
    "W-09": "tables_and_nested_tables",
    "W-10": "graphics_charts_and_smartart",
    "W-11": "equations_and_east_asian_typography",
    "W-12": "references_and_fields",
    "W-13": "review_and_collaboration",
    "W-14": "forms_xml_and_mail_merge",
    "W-15": "proofing_and_accessibility",
    "W-16": "view_and_protection",
}
REQUIRED_EVIDENCE = ("positive", "negative", "before", "after")


def utc_now() -> str:
    return datetime.now(timezone.utc).isoformat(timespec="seconds")


def sha256(data: bytes) -> str:
    return hashlib.sha256(data).hexdigest()


def atomic_json(path: pathlib.Path, value: Any) -> None:
    path.parent.mkdir(parents=True, exist_ok=True)
    tmp = path.with_name(path.name + ".tmp")
    tmp.write_text(json.dumps(value, ensure_ascii=False, indent=2, sort_keys=True) + "\n",
                   encoding="utf-8")
    tmp.replace(path)


def repository_inventory(root: pathlib.Path) -> dict[str, Any]:
    source_dir = root / "src" / "MSMCP"
    catalog = root / "docs" / "WORD_CAPABILITY_MATRIX.csv"
    if not source_dir.is_dir() or not catalog.is_file():
        raise ValueError("Expected MSMCP source directory and capability matrix.")
    methods: dict[str, str] = {}
    descriptions: dict[str, str] = {}
    source_digests: dict[str, str] = {}
    for file in sorted(source_dir.glob("Word*.cs")):
        text = file.read_text(encoding="utf-8")
        source_digests[str(file.relative_to(root)).replace("\\", "/")] = sha256(
            file.read_bytes())
        all_methods = METHOD.findall(text)
        decorated = DECORATED.findall(text)
        if sorted(all_methods) != sorted(decorated):
            missing = sorted(set(all_methods) - set(decorated))
            raise ValueError(f"{file.name}: MCP decorations differ: {missing}")
        description_by_method: dict[str, str] = {}
        for match in DECORATED.finditer(text):
            method = match.group(1)
            attribute = text[match.start():match.start(1)]
            fragments = re.findall(r'"((?:\\.|[^"\\])*)"', attribute)
            description_by_method[method] = " ".join(fragments).strip()[:800]
        for method in all_methods:
            if method in methods:
                raise ValueError(f"Duplicate Word tool: {method}")
            methods[method] = str(file.relative_to(root)).replace("\\", "/")
            descriptions[method] = description_by_method.get(method, "")
    if not methods:
        raise ValueError("No Word MCP methods found.")
    with catalog.open(encoding="utf-8-sig", newline="") as f:
        rows = list(csv.DictReader(f))
    if len(rows) != len({r["ID"] for r in rows}):
        raise ValueError("Duplicate capability IDs.")
    linked: dict[str, list[dict[str, str]]] = {name: [] for name in methods}
    missing_features: list[dict[str, str]] = []
    for row in rows:
        status = row["MSMCP status"]
        tool = row["MCP tool"].strip()
        if status == "not_implemented":
            missing_features.append({"id": row["ID"], "feature": row["Feature"]})
        elif status == "code_present_unverified":
            if tool not in methods:
                raise ValueError(f"Catalog maps {row['ID']} to absent method {tool!r}")
            linked[tool].append(row)
        else:
            raise ValueError(f"Unknown capability status: {status}")
    cases = []
    for name, source in sorted(methods.items()):
        features = linked[name]
        prefix = features[0]["ID"][:4] if features else ""
        category = features[0]["Category"] if features else "unmapped_method"
        is_read = name.startswith(READ_PREFIXES) and not any(
            tag in name for tag in ("ChartCell", "Refresh", "OpenDocument")
        )
        risk = ("high_impact" if any(k in name for k in RISK_WORDS)
                else "read_only" if is_read else "mutation")
        scenario = SCENARIOS.get(prefix, "additional_tool_coverage")
        if scenario == "additional_tool_coverage":
            for token, suite in (
                ("Table", "tables_and_nested_tables"),
                ("Chart", "graphics_charts_and_smartart"),
                ("SmartArt", "graphics_charts_and_smartart"),
                ("Shape", "graphics_charts_and_smartart"),
                ("Picture", "graphics_charts_and_smartart"),
                ("Font", "typography_and_font"),
                ("Style", "styles_and_themes"),
                ("List", "lists_and_headings"),
                ("Heading", "lists_and_headings"),
                ("Section", "sections_and_page_layout"),
                ("Header", "headers_footers_and_watermarks"),
                ("Footer", "headers_footers_and_watermarks"),
                ("Form", "forms_xml_and_mail_merge"),
                ("Control", "forms_xml_and_mail_merge"),
                ("Merge", "forms_xml_and_mail_merge"),
                ("Comment", "review_and_collaboration"),
                ("Revision", "review_and_collaboration"),
                ("Math", "equations_and_east_asian_typography"),
                ("Equation", "equations_and_east_asian_typography"),
                ("Proof", "proofing_and_accessibility"),
            ):
                if token in name:
                    scenario = suite
                    break
        feature_text = "; ".join(r["Feature"] for r in features)
        method_objective = descriptions.get(name) or (
            "Perform the documented native Word operation and inspect its effects.")
        cases.append({
            "case_id": "WT-" + name,
            "method": name,
            "source": source,
            "capability_ids": [r["ID"] for r in features],
            "capability_labels": feature_text,
            "category": category,
            "scenario": scenario,
            "risk": risk,
            "positive_exam": (
                f"Invoke {name} against a disposable, exactly allowlisted Word "
                f"fixture with valid documented parameters. Expected behavior: "
                f"{method_objective} Independently inspect the exact output in Word "
                f"and verify the resulting document or UI state."
            ),
            "negative_exam": (
                f"Invoke {name} with denied document scope, invalid input or "
                f"stale identity. For all mutations additionally reject when "
                f"write permission is absent or native consent is cancelled. "
                f"Verify clear error and unchanged authorized files."
            ),
            "evidence_required": list(REQUIRED_EVIDENCE),
            "minimum_score": 90,
            "status": "not_run"
        })
    inventory = {
        "schema": 1, "generated_utc": utc_now(),
        "tool_count": len(cases),
        "capability_total": len(rows),
        "capability_mapped": len(rows) - len(missing_features),
        "capability_not_implemented": missing_features,
        "source_file_sha256": source_digests,
        "cases": cases,
    }
    stable = json.dumps({"cases": cases, "missing": missing_features,
                         "source_files": source_digests},
                        ensure_ascii=False, sort_keys=True).encode("utf-8")
    inventory["inventory_sha256"] = sha256(stable)
    return inventory


def current_commit(root: pathlib.Path) -> str | None:
    try:
        result = subprocess.run(["git", "rev-parse", "HEAD"], cwd=root,
                                capture_output=True, text=True, timeout=5,
                                check=True)
        return result.stdout.strip()
    except (OSError, subprocess.SubprocessError):
        return None


def safe_file(run_dir: pathlib.Path, value: str) -> dict[str, Any]:
    root = run_dir.resolve(strict=True)
    path = pathlib.Path(value)
    path = (root / path) if not path.is_absolute() else path
    resolved = path.resolve(strict=True)
    if not resolved.is_relative_to(root) or not resolved.is_file():
        raise ValueError("Evidence must be an existing file inside its run directory.")
    if resolved.is_symlink() or resolved.stat().st_size == 0:
        raise ValueError("Empty or symbolic-link evidence is not accepted.")
    return {"path": str(resolved.relative_to(root)).replace("\\", "/"),
            "sha256": sha256(resolved.read_bytes()),
            "bytes": resolved.stat().st_size}


def ensure_run(run_dir: pathlib.Path) -> tuple[dict[str, Any], dict[str, Any]]:
    manifest = json.loads((run_dir / "manifest.json").read_text(encoding="utf-8"))
    ledger = json.loads((run_dir / "ledger.json").read_text(encoding="utf-8"))
    if set(ledger["results"]) != {c["method"] for c in manifest["cases"]}:
        raise ValueError("Exam ledger and manifest tool sets differ.")
    if manifest["inventory_sha256"] != ledger["inventory_sha256"]:
        raise ValueError("Manifest and ledger inventory hashes differ.")
    return manifest, ledger


def cmd_inventory(args: argparse.Namespace) -> None:
    inventory = repository_inventory(args.repo_root)
    if args.require_count and inventory["tool_count"] != args.require_count:
        raise ValueError(f"Expected {args.require_count} tools; found {inventory['tool_count']}.")
    if args.output:
        atomic_json(args.output, inventory)
    print(json.dumps({
        "tool_count": inventory["tool_count"],
        "mapped": inventory["capability_mapped"],
        "missing": len(inventory["capability_not_implemented"]),
        "inventory_sha256": inventory["inventory_sha256"],
        "manifest_path": str(args.output) if args.output else None
    }, ensure_ascii=False))


def cmd_init(args: argparse.Namespace) -> None:
    manifest = repository_inventory(args.repo_root)
    if args.require_count and manifest["tool_count"] != args.require_count:
        raise ValueError("Actual tool count differs; inspect the inventory first.")
    run_dir = args.run_dir
    if run_dir.exists() and any(run_dir.iterdir()):
        raise ValueError("Run directory must be absent or empty. No existing results are overwritten.")
    run_dir.mkdir(parents=True, exist_ok=True)
    manifest["git_commit"] = current_commit(args.repo_root)
    manifest["run_id"] = run_dir.name
    results = {c["method"]: {"status": "not_run", "score": None,
              "severity": None, "witness": None, "evidence": {},
              "notes": "", "updated_utc": None}
               for c in manifest["cases"]}
    atomic_json(run_dir / "manifest.json", manifest)
    atomic_json(run_dir / "ledger.json", {
        "schema": 1, "run_id": run_dir.name, "created_utc": utc_now(),
        "inventory_sha256": manifest["inventory_sha256"], "results": results,
        "gates": {g: {"status": "not_run", "evidence": None, "witness": None}
                  for g in GATES},
    })
    (run_dir / "evidence").mkdir(exist_ok=True)
    print(f"Initialized {len(results)} untested cases at {run_dir}; no Word operation was run.")


def cmd_record(args: argparse.Namespace) -> None:
    manifest, ledger = ensure_run(args.run_dir)
    if args.method not in ledger["results"]:
        raise ValueError(f"Unknown method: {args.method}")
    if not args.witness.strip() or len(args.witness) > 150:
        raise ValueError("A real witness/operator name or identifier is required.")
    if args.status == "pass":
        if args.score is None or args.score < 90 or args.score > 100:
            raise ValueError("PASS requires score 90–100.")
        if args.severity not in ("none", "minor"):
            raise ValueError("PASS is forbidden for major/critical failures.")
        if not all(getattr(args, key) for key in REQUIRED_EVIDENCE):
            raise ValueError("PASS requires positive, negative, before and after evidence files.")
        if not args.notes.strip():
            raise ValueError("PASS requires a concrete observed verification note.")
    elif args.score is not None and not 0 <= args.score <= 100:
        raise ValueError("Score must be 0–100.")
    evidence: dict[str, Any] = {}
    for key in REQUIRED_EVIDENCE:
        path = getattr(args, key)
        if path:
            evidence[key] = safe_file(args.run_dir, path)
    ledger["results"][args.method] = {
        "status": args.status, "score": args.score,
        "severity": args.severity, "witness": args.witness,
        "evidence": evidence, "notes": args.notes,
        "updated_utc": utc_now()
    }
    atomic_json(args.run_dir / "ledger.json", ledger)
    print(f"Recorded {args.method}: {args.status}. Evidence hashes preserved.")


def cmd_gate(args: argparse.Namespace) -> None:
    _, ledger = ensure_run(args.run_dir)
    if args.name not in GATES:
        raise ValueError("Unknown qualification gate.")
    if not args.witness.strip():
        raise ValueError("Gate update requires witness.")
    evidence = safe_file(args.run_dir, args.evidence)
    ledger["gates"][args.name] = {
        "status": args.status, "evidence": evidence, "witness": args.witness,
        "notes": args.notes, "updated_utc": utc_now()
    }
    atomic_json(args.run_dir / "ledger.json", ledger)
    print(f"Recorded gate {args.name}: {args.status}.")


def evidence_integrity(run_dir: pathlib.Path, ledger: dict[str, Any]) -> list[str]:
    """Recheck evidence files against the hashes recorded at examination."""
    errors: list[str] = []
    items = [(method + "/" + kind, value)
             for method, row in ledger["results"].items()
             for kind, value in row["evidence"].items()]
    items.extend(("gate/" + name, value["evidence"])
                 for name, value in ledger["gates"].items()
                 if value["evidence"] is not None)
    for label, evidence in items:
        try:
            actual = safe_file(run_dir, evidence["path"])
            if actual["sha256"] != evidence["sha256"] or actual["bytes"] != evidence["bytes"]:
                errors.append(label + ": changed")
        except (OSError, ValueError):
            errors.append(label + ": missing/unsafe")
    return errors


def result_integrity(ledger: dict[str, Any]) -> list[str]:
    """Never trust status=pass in edited JSON without full evidence and witness."""
    errors: list[str] = []
    for method, row in ledger["results"].items():
        if row["status"] != "pass":
            continue
        score = row.get("score")
        if isinstance(score, bool) or not isinstance(score, int) or not 90 <= score <= 100:
            errors.append(method + ": invalid score")
        if row.get("severity") not in ("none", "minor"):
            errors.append(method + ": unsafe failure severity")
        if not str(row.get("witness") or "").strip() or not str(row.get("notes") or "").strip():
            errors.append(method + ": missing witness/observation")
        if not all(isinstance(row.get("evidence", {}).get(k), dict)
                   and row["evidence"][k].get("sha256")
                   for k in REQUIRED_EVIDENCE):
            errors.append(method + ": missing required evidence")
    for gate_name, row in ledger["gates"].items():
        if row["status"] == "pass" and (
            not row.get("witness") or not isinstance(row.get("evidence"), dict) or
            not row["evidence"].get("sha256")
        ):
            errors.append("gate/" + gate_name + ": missing witness/evidence")
    return errors


def report(manifest: dict[str, Any], ledger: dict[str, Any],
           *, current_inventory_sha256: str | None = None,
           evidence_errors: list[str] | None = None) -> dict[str, Any]:
    statuses = ("not_run", "pass", "fail", "blocked")
    counts = {key: sum(v["status"] == key for v in ledger["results"].values())
              for key in statuses}
    critical = [k for k, v in ledger["results"].items()
                if v["severity"] in ("major", "critical")]
    gates = {name: details["status"] for name, details in ledger["gates"].items()}
    remaining = manifest["capability_not_implemented"]
    inventory_matches = (current_inventory_sha256 is not None and
                         current_inventory_sha256 == manifest["inventory_sha256"])
    tampered = evidence_errors if evidence_errors is not None else ["not_revalidated"]
    invalid = result_integrity(ledger)
    qualified = (
        counts["pass"] == manifest["tool_count"] and inventory_matches and
        not tampered and not invalid and not critical and not remaining and
        all(status == "pass" for status in gates.values())
    )
    return {
        "run_id": manifest["run_id"],
        "git_commit": manifest.get("git_commit"),
        "tool_count": manifest["tool_count"],
        "tested": manifest["tool_count"] - counts["not_run"],
        "results": counts,
        "unsafe_failures": critical,
        "capabilities_not_implemented": remaining,
        "gates": gates,
        "inventory_matches_current_source": inventory_matches,
        "evidence_integrity_errors": tampered,
        "result_integrity_errors": invalid,
        "certification": "QUALIFIED" if qualified else "NOT_QUALIFIED",
        "notes": "Exam records are operator attestations, not an automated Office COM proof."
    }


def cmd_report(args: argparse.Namespace) -> None:
    manifest, ledger = ensure_run(args.run_dir)
    current = repository_inventory(args.repo_root)
    output = report(manifest, ledger,
                    current_inventory_sha256=current["inventory_sha256"],
                    evidence_errors=evidence_integrity(args.run_dir, ledger))
    if args.output:
        atomic_json(args.output, output)
    print(json.dumps(output, ensure_ascii=False, indent=2))
    if args.require_qualified and output["certification"] != "QUALIFIED":
        raise SystemExit(1)


def make_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--repo-root", type=pathlib.Path, default=ROOT)
    sub = parser.add_subparsers(dest="command", required=True)
    inventory = sub.add_parser("inventory", help="Discover all public Word MCP methods")
    inventory.add_argument("--output", type=pathlib.Path)
    inventory.add_argument("--require-count", type=int, default=0)
    init = sub.add_parser("init", help="Create an exam run with zero passing results")
    init.add_argument("--run-dir", type=pathlib.Path, required=True)
    init.add_argument("--require-count", type=int, default=0)
    record = sub.add_parser("record", help="Record witnessed result for one exact method")
    record.add_argument("--run-dir", type=pathlib.Path, required=True)
    record.add_argument("--method", required=True)
    record.add_argument("--status", choices=("pass", "fail", "blocked", "not_run"), required=True)
    record.add_argument("--score", type=int)
    record.add_argument("--severity", choices=("none", "minor", "major", "critical"), default="none")
    record.add_argument("--witness", required=True)
    record.add_argument("--notes", default="")
    for key in REQUIRED_EVIDENCE:
        record.add_argument("--" + key)
    gate = sub.add_parser("gate", help="Record independent build/security/desktop gate")
    gate.add_argument("--run-dir", type=pathlib.Path, required=True)
    gate.add_argument("--name", choices=GATES, required=True)
    gate.add_argument("--status", choices=("pass", "fail", "blocked"), required=True)
    gate.add_argument("--evidence", required=True)
    gate.add_argument("--witness", required=True)
    gate.add_argument("--notes", default="")
    grade = sub.add_parser("report", help="Show coverage and release qualification")
    grade.add_argument("--run-dir", type=pathlib.Path, required=True)
    grade.add_argument("--output", type=pathlib.Path)
    grade.add_argument("--require-qualified", action="store_true")
    return parser


def main() -> int:
    args = make_parser().parse_args()
    try:
        args.repo_root = args.repo_root.resolve()
        if args.command == "inventory":
            cmd_inventory(args)
        elif args.command == "init":
            cmd_init(args)
        elif args.command == "record":
            cmd_record(args)
        elif args.command == "gate":
            cmd_gate(args)
        else:
            cmd_report(args)
        return 0
    except (ValueError, OSError, KeyError, json.JSONDecodeError) as exc:
        print(f"Word exam error: {exc}", file=sys.stderr)
        return 2


if __name__ == "__main__":
    raise SystemExit(main())
