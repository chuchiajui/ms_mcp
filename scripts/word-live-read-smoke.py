#!/usr/bin/env python3
"""Windows desktop Word read-only smoke test for the already-built MSMCP server.

Open an existing generated .word-exam/fixtures DOCX in Word BEFORE running.
No changes, writes, Save/SaveAs, file I/O, external providers or cloud traffic.
The only allowed document is the single selected synthetic fixture.
"""
from __future__ import annotations

import argparse
from collections import deque
import json
import os
import pathlib
import platform
import queue
import re
import subprocess
import sys
import threading
import time

ROOT = pathlib.Path(__file__).resolve().parents[1]
FIXTURE_DIR = ROOT / ".word-exam" / "fixtures"
FIXTURES = ("research_report.docx", "forms.docx", "tables.docx",
            "review_A.docx", "review_B.docx")
SERVER_DLL = ROOT / "src" / "MSMCP" / "bin" / "Release" / "net10.0-windows" / "MSMCP.dll"


def message_text(value: object) -> dict:
    if not isinstance(value, dict):
        raise RuntimeError("Unexpected MCP tools/call result format.")
    if value.get("isError"):
        raise RuntimeError("MCP tool reported an execution error.")
    for part in value.get("content", []):
        if isinstance(part, dict) and part.get("type") == "text":
            try:
                result = json.loads(part["text"])
            except (ValueError, TypeError):
                continue
            if isinstance(result, dict):
                if "error" in result:
                    raise RuntimeError("Word returned: " + json.dumps(
                        result["error"], ensure_ascii=False)[:600])
                return result
    raise RuntimeError("No structured JSON response from the Word MCP tool.")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--fixture", choices=FIXTURES, default="research_report.docx")
    args = parser.parse_args()
    if platform.system() != "Windows":
        raise RuntimeError("Requires interactive Windows and desktop Microsoft Word.")
    fixture = (FIXTURE_DIR / args.fixture).resolve(strict=True)
    if fixture.parent != FIXTURE_DIR.resolve(strict=True) or not fixture.is_file():
        raise RuntimeError("Only files created in the synthetic fixture directory are accepted.")
    if fixture.stat().st_size > 5_000_000:
        raise RuntimeError("Fixture size exceeds 5 MB.")
    if not SERVER_DLL.is_file():
        raise RuntimeError("Compiled server DLL not found. Run scripts/verify.ps1 first.")

    # Strip ALL inherited MSMCP permissions and credentials. This is a
    # single-document, read-only test regardless of the caller's environment.
    env = {k: v for k, v in os.environ.items() if not k.startswith("MSMCP_")}
    env["MSMCP_ALLOWED_FILES"] = str(fixture)
    proc = subprocess.Popen(
        ["dotnet", str(SERVER_DLL)],
        cwd=ROOT, env=env, stdin=subprocess.PIPE, stdout=subprocess.PIPE,
        stderr=subprocess.PIPE, encoding="utf-8", text=True, bufsize=1)
    mailbox: queue.Queue[dict] = queue.Queue()
    stderr_lines: deque[str] = deque(maxlen=12)

    def collect_stdout() -> None:
        assert proc.stdout is not None
        for line in proc.stdout:
            try:
                item = json.loads(line)
                if isinstance(item, dict):
                    mailbox.put(item)
            except json.JSONDecodeError:
                mailbox.put({"invalid_stdout": True})

    def collect_stderr() -> None:
        assert proc.stderr is not None
        for line in proc.stderr:
            stderr_lines.append(line.strip()[:250])

    threading.Thread(target=collect_stdout, daemon=True).start()
    threading.Thread(target=collect_stderr, daemon=True).start()
    assert proc.stdin is not None
    request_id = 0

    def request(method: str, params: dict) -> dict:
        nonlocal request_id
        request_id += 1
        target_id = request_id
        proc.stdin.write(json.dumps({"jsonrpc": "2.0", "id": target_id,
                                     "method": method, "params": params},
                                    separators=(",", ":")) + "\n")
        proc.stdin.flush()
        # The old five-second deadline could misreport a cold .NET startup as
        # a Word COM failure. Initialization never calls Word itself.
        deadline = time.monotonic() + (45 if method == "initialize" else 30)
        while True:
            remaining = deadline - time.monotonic()
            if remaining <= 0:
                break
            try:
                item = mailbox.get(timeout=min(remaining, 2.0))
            except queue.Empty:
                if proc.poll() is not None:
                    break
                continue
            if item.get("invalid_stdout"):
                raise RuntimeError("MCP emitted non-JSON content on stdout.")
            if item.get("id") == target_id:
                if "error" in item:
                    raise RuntimeError("MCP transport error: " + str(item["error"])[:400])
                return item.get("result", {})
        state = f"process exited with {proc.returncode}" if proc.poll() is not None else "process still running"
        diagnostic = " | stderr tail: " + " / ".join(stderr_lines) if stderr_lines else " | no stderr captured"
        raise RuntimeError(
            f"MCP {method} timed out ({state}). "
            "This is a server startup/transport issue, not proof of a Word COM failure."
            + diagnostic)

    def call_tool(name: str, arguments: dict) -> dict:
        return message_text(request("tools/call", {"name": name,
                                                    "arguments": arguments}))

    try:
        request("initialize", {"protocolVersion": "2025-06-18",
                               "capabilities": {},
                               "clientInfo": {"name": "msmcp-word-live-read-smoke",
                                              "version": "1.0"}})
        proc.stdin.write(json.dumps({"jsonrpc": "2.0",
                                     "method": "notifications/initialized"}) + "\n")
        proc.stdin.flush()

        listing = request("tools/list", {})
        tools = {re.sub(r"[^a-z0-9]", "", entry["name"].lower()): entry["name"]
                 for entry in listing.get("tools", [])}
        def tool(name: str) -> str:
            found = tools.get(re.sub(r"[^a-z0-9]", "", name.lower()))
            if found is None:
                raise RuntimeError(f"Required tool not registered: {name}")
            return found

        applications = call_tool(tool("OfficeListApplications"), {})
        running = {x.get("application"): x.get("running")
                   for x in applications.get("applications", [])}
        if not running.get("word"):
            raise RuntimeError(
                "Word is not running. Open the selected synthetic DOCX in desktop Word first.")

        found = call_tool(tool("OfficeListDocuments"), {"application": "word"})
        candidates = [d for d in found.get("documents", [])
                      if d.get("name", "").casefold() == fixture.name.casefold()]
        if len(candidates) != 1 or found.get("permittedCount") != 1:
            raise RuntimeError(
                "The exact synthetic file was not discovered as the only allowed "
                "open Word document. Close duplicate copies and open: " + str(fixture))
        index = candidates[0]["index"]
        base_args = {"documentIndex": index, "expectedDocumentName": fixture.name}
        overview = call_tool(tool("WordOverview"), base_args)
        if overview.get("name", "").casefold() != fixture.name.casefold():
            raise RuntimeError("WordOverview returned a different document name.")
        if not isinstance(overview.get("paragraphs"), int):
            raise RuntimeError("WordOverview did not provide a paragraph count.")
        span = call_tool(tool("WordReadTextSpan"),
                         {**base_args, "start": 0, "length": 120})
        if not isinstance(span.get("text"), str):
            raise RuntimeError("WordReadTextSpan did not return text.")
        paragraphs = call_tool(tool("WordListParagraphs"),
                               {**base_args, "startIndex": 1, "pageSize": 3})
        if not isinstance(paragraphs.get("paragraphs"), list):
            raise RuntimeError("WordListParagraphs did not return a list.")

        print("PASS: real desktop Word connection and exact allowlist.")
        print("PASS: WordOverview, WordReadTextSpan and WordListParagraphs.")
        print(json.dumps({"fixture": fixture.name, "documentIndex": index,
                          "paragraphCount": overview.get("paragraphs"),
                          "tables": overview.get("tables"),
                          "sampleCharacters": len(span["text"]),
                          "paragraphsSampled": len(paragraphs["paragraphs"]),
                          "mutations": 0, "saveOperations": 0}, ensure_ascii=False))
        print("NOT QUALIFIED: this verifies THREE read-only tools, not 313 full cases.")
        return 0
    finally:
        if proc.poll() is None:
            proc.terminate()
            try:
                proc.wait(timeout=6)
            except subprocess.TimeoutExpired:
                proc.kill()
                proc.wait(timeout=6)


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except (RuntimeError, OSError, ValueError, AssertionError) as exc:
        print("FAIL:", exc, file=sys.stderr)
        raise SystemExit(1)
