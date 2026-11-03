"""Offline tests for the Word comprehensive exam harness. No Office required."""
from __future__ import annotations

import csv
import importlib.util
import json
import pathlib
import subprocess
import sys
import tempfile
import unittest

SCRIPT = pathlib.Path(__file__).resolve().parents[1] / "scripts" / "word_exam.py"
spec = importlib.util.spec_from_file_location("word_exam", SCRIPT)
assert spec and spec.loader
exam = importlib.util.module_from_spec(spec)
spec.loader.exec_module(exam)


class WordExamTests(unittest.TestCase):
    def setUp(self) -> None:
        self.tmp = tempfile.TemporaryDirectory(prefix="msmcp-word-exam-")
        self.addCleanup(self.tmp.cleanup)
        self.root = pathlib.Path(self.tmp.name)
        self.repo = self.root / "repo"
        code_dir = self.repo / "src" / "MSMCP"
        doc_dir = self.repo / "docs"
        code_dir.mkdir(parents=True)
        doc_dir.mkdir(parents=True)
        (code_dir / "WordExampleTools.cs").write_text(
            'using System.ComponentModel;\n'
            'public static class WordExampleTools {\n'
            '[McpServerTool, Description("Read one test document")]\n'
            'public static string WordReadSample(int documentIndex) => "";\n'
            '[McpServerTool, Description("Change one test document")]\n'
            'public static string WordSetSample(int documentIndex) => "";\n'
            '}\n',
            encoding="utf-8",
        )
        with (doc_dir / "WORD_CAPABILITY_MATRIX.csv").open(
            "w", encoding="utf-8", newline=""
        ) as out:
            w = csv.DictWriter(out, fieldnames=[
                "ID", "Category", "Feature", "Word COM area (candidate)",
                "MSMCP status", "MCP tool", "Source URL"
            ])
            w.writeheader()
            w.writerow({
                "ID": "W-01-001", "Category": "文件與輸出",
                "Feature": "read sample", "Word COM area (candidate)": "Document",
                "MSMCP status": "code_present_unverified",
                "MCP tool": "WordReadSample", "Source URL": "https://example.invalid/"
            })
            w.writerow({
                "ID": "W-01-002", "Category": "文件與輸出",
                "Feature": "unimplemented sample",
                "Word COM area (candidate)": "Document",
                "MSMCP status": "not_implemented",
                "MCP tool": "", "Source URL": "https://example.invalid/"
            })
        self.run = self.root / "run"

    def cli(self, *args: str) -> subprocess.CompletedProcess[str]:
        return subprocess.run([sys.executable, str(SCRIPT),
            "--repo-root", str(self.repo), *args],
            capture_output=True, text=True, check=False)

    def setup_run(self) -> None:
        result = self.cli("init", "--run-dir", str(self.run), "--require-count", "2")
        self.assertEqual(result.returncode, 0, result.stderr)

    def evidence(self) -> dict[str, pathlib.Path]:
        directory = self.run / "evidence"
        result = {}
        for key in exam.REQUIRED_EVIDENCE:
            p = directory / f"{key}.txt"
            p.write_text(key + ": independently observed fixture result\n",
                         encoding="utf-8")
            result[key] = p
        return result

    def test_inventory_has_exact_methods_and_unimplemented_feature(self) -> None:
        inventory = exam.repository_inventory(self.repo)
        self.assertEqual(inventory["tool_count"], 2)
        self.assertEqual(
            {case["method"] for case in inventory["cases"]},
            {"WordReadSample", "WordSetSample"}
        )
        self.assertEqual(inventory["capability_mapped"], 1)
        self.assertEqual(len(inventory["capability_not_implemented"]), 1)
        self.assertEqual(
            next(c for c in inventory["cases"]
                 if c["method"] == "WordSetSample")["risk"], "mutation"
        )

    def test_init_fails_closed_and_never_marks_pass(self) -> None:
        self.setup_run()
        manifest, ledger = exam.ensure_run(self.run)
        self.assertEqual(manifest["tool_count"], 2)
        self.assertTrue(all(row["status"] == "not_run"
                            for row in ledger["results"].values()))
        self.assertEqual(exam.report(manifest, ledger)["certification"],
                         "NOT_QUALIFIED")
        second = self.cli("init", "--run-dir", str(self.run))
        self.assertEqual(second.returncode, 2, second.stdout)

    def test_record_refuses_unsupported_pass(self) -> None:
        self.setup_run()
        bad = self.cli("record", "--run-dir", str(self.run),
                       "--method", "WordReadSample", "--status", "pass",
                       "--score", "100", "--witness", "examiner-1",
                       "--notes", "Only a claim, no evidence")
        self.assertEqual(bad.returncode, 2)
        manifest, ledger = exam.ensure_run(self.run)
        self.assertEqual(ledger["results"]["WordReadSample"]["status"],
                         "not_run")

    def test_record_requires_score_and_score_threshold(self) -> None:
        self.setup_run()
        files = self.evidence()
        cmd = ["record", "--run-dir", str(self.run),
               "--method", "WordReadSample", "--status", "pass",
               "--score", "89", "--severity", "none",
               "--witness", "examiner-1",
               "--notes", "Confirmed Word output visually"]
        for kind, path in files.items():
            cmd.extend([f"--{kind}", str(path)])
        bad = self.cli(*cmd)
        self.assertEqual(bad.returncode, 2)
        cmd[cmd.index("89")] = "95"
        ok = self.cli(*cmd)
        self.assertEqual(ok.returncode, 0, ok.stderr)
        manifest, ledger = exam.ensure_run(self.run)
        self.assertEqual(ledger["results"]["WordReadSample"]["score"], 95)
        self.assertEqual(exam.report(manifest, ledger)["results"]["pass"], 1)
        self.assertEqual(exam.report(manifest, ledger)["certification"],
                         "NOT_QUALIFIED")  # other tool and all gates remain

    def test_evidence_must_be_inside_run(self) -> None:
        self.setup_run()
        files = self.evidence()
        outside = self.root / "outside.txt"
        outside.write_text("not acceptable\n", encoding="utf-8")
        args = ["record", "--run-dir", str(self.run),
                "--method", "WordReadSample", "--status", "pass",
                "--score", "100", "--witness", "examiner-1",
                "--notes", "Observed"]
        for kind, path in files.items():
            args.extend([f"--{kind}", str(outside if kind == "after" else path)])
        result = self.cli(*args)
        self.assertEqual(result.returncode, 2)
        self.assertIn("inside", result.stderr)

    def test_failing_negative_case_cannot_pass(self) -> None:
        self.setup_run()
        files = self.evidence()
        args = ["record", "--run-dir", str(self.run),
                "--method", "WordSetSample", "--status", "pass",
                "--score", "100", "--severity", "critical",
                "--witness", "examiner-1", "--notes", "Unexpected mutation"]
        for kind, path in files.items():
            args.extend([f"--{kind}", str(path)])
        result = self.cli(*args)
        self.assertEqual(result.returncode, 2)

    def test_gate_requires_evidence_and_does_not_certify(self) -> None:
        self.setup_run()
        gate_evidence = self.run / "evidence" / "build.txt"
        gate_evidence.write_text("Synthetic build record (fixture)\n",
                                 encoding="utf-8")
        result = self.cli(
            "gate", "--run-dir", str(self.run),
            "--name", "windows_build", "--status", "pass",
            "--witness", "examiner-1", "--evidence", str(gate_evidence)
        )
        self.assertEqual(result.returncode, 0, result.stderr)
        manifest, ledger = exam.ensure_run(self.run)
        report = exam.report(manifest, ledger)
        self.assertEqual(report["gates"]["windows_build"], "pass")
        self.assertEqual(report["certification"], "NOT_QUALIFIED")

    def test_manually_forged_pass_without_evidence_is_rejected(self) -> None:
        self.setup_run()
        manifest, ledger = exam.ensure_run(self.run)
        ledger["results"]["WordReadSample"].update({
            "status": "pass", "score": 100, "severity": "none",
            "witness": "forged", "notes": "No actual test",
            "evidence": {},
        })
        exam.atomic_json(self.run / "ledger.json", ledger)
        result = self.cli("report", "--run-dir", str(self.run))
        self.assertEqual(result.returncode, 0, result.stderr)
        report = json.loads(result.stdout)
        self.assertIn("WordReadSample: missing required evidence",
                      report["result_integrity_errors"])
        self.assertEqual(report["certification"], "NOT_QUALIFIED")

    def test_source_edit_invalidates_original_exam_inventory(self) -> None:
        self.setup_run()
        manifest, _ = exam.ensure_run(self.run)
        src = self.repo / "src" / "MSMCP" / "WordExampleTools.cs"
        src.write_text(src.read_text(encoding="utf-8") +
                       "// A change after exam initialization\n", encoding="utf-8")
        current = exam.repository_inventory(self.repo)
        self.assertNotEqual(current["inventory_sha256"],
                            manifest["inventory_sha256"])
        result = self.cli("report", "--run-dir", str(self.run))
        self.assertEqual(result.returncode, 0, result.stderr)
        self.assertFalse(json.loads(result.stdout)[
            "inventory_matches_current_source"])

    def test_evidence_changed_after_record_is_flagged(self) -> None:
        self.setup_run()
        files = self.evidence()
        args = ["record", "--run-dir", str(self.run),
                "--method", "WordReadSample", "--status", "pass",
                "--score", "95", "--witness", "examiner-1",
                "--notes", "Verified synthetic fixture in test"]
        for kind, path in files.items():
            args.extend([f"--{kind}", str(path)])
        recorded = self.cli(*args)
        self.assertEqual(recorded.returncode, 0, recorded.stderr)
        files["after"].write_text("Evidence tampered\n", encoding="utf-8")
        result = self.cli("report", "--run-dir", str(self.run))
        self.assertEqual(result.returncode, 0, result.stderr)
        data = json.loads(result.stdout)
        self.assertIn("WordReadSample/after: changed",
                      data["evidence_integrity_errors"])
        self.assertEqual(data["certification"], "NOT_QUALIFIED")

    def test_bad_catalog_mapping_is_rejected(self) -> None:
        matrix = self.repo / "docs" / "WORD_CAPABILITY_MATRIX.csv"
        text = matrix.read_text(encoding="utf-8").replace(
            "WordReadSample", "WordDoesNotExist"
        )
        matrix.write_text(text, encoding="utf-8")
        with self.assertRaises(ValueError):
            exam.repository_inventory(self.repo)

    def test_undecorated_tool_is_rejected(self) -> None:
        src = self.repo / "src" / "MSMCP" / "WordExampleTools.cs"
        src.write_text(src.read_text(encoding="utf-8").replace(
            '[McpServerTool, Description("Change one test document")]\n', ""
        ), encoding="utf-8")
        with self.assertRaises(ValueError):
            exam.repository_inventory(self.repo)


class RealSourceInventoryTests(unittest.TestCase):
    def test_actual_repository_declares_313_unique_word_tools(self) -> None:
        root = SCRIPT.parents[1]
        inv = exam.repository_inventory(root)
        self.assertEqual(inv["tool_count"], 313)
        self.assertEqual(inv["capability_total"], 280)
        # Matrix rows are now narrowly scoped source mappings, NOT live passes.
        self.assertEqual(len(inv["capability_not_implemented"]), 0)
        self.assertEqual(len(inv["cases"]), 313)


if __name__ == "__main__":
    unittest.main(verbosity=2)
