"""Local MCP handshake/tool-list smoke test. Does not require Office to be open."""
import json
import pathlib
import queue
import re
import subprocess
import sys
import threading

ROOT = pathlib.Path(__file__).resolve().parents[1]
PROJECT = ROOT / "src" / "MSMCP" / "MSMCP.csproj"
COMMAND = ["dotnet", "run", "--no-build", "--configuration", "Release", "--project", str(PROJECT)]

def main():
    proc = subprocess.Popen(COMMAND, cwd=ROOT, stdin=subprocess.PIPE,
                            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
                            text=True, encoding="utf-8", bufsize=1)
    responses = queue.Queue()

    def read_stdout():
        for line in proc.stdout:
            try:
                responses.put(json.loads(line))
            except json.JSONDecodeError:
                responses.put({"invalid_stdout": line.strip()})

    threading.Thread(target=read_stdout, daemon=True).start()
    threading.Thread(target=lambda: proc.stderr.read(), daemon=True).start()

    def send(message):
        proc.stdin.write(json.dumps(message, separators=(",", ":")) + "\n")
        proc.stdin.flush()

    def response(ident):
        for _ in range(20):
            msg = responses.get(timeout=15)
            if "invalid_stdout" in msg:
                raise AssertionError("Non-JSON-RPC text on stdout: " + msg["invalid_stdout"])
            if msg.get("id") == ident:
                if "error" in msg:
                    raise AssertionError(str(msg["error"]))
                return msg["result"]
        raise AssertionError("No response")

    try:
        send({"jsonrpc": "2.0", "id": 1, "method": "initialize",
              "params": {"protocolVersion": "2025-06-18",
                         "capabilities": {},
                         "clientInfo": {"name": "msmcp-local-smoke", "version": "0.1.0"}}})
        response(1)
        send({"jsonrpc": "2.0", "method": "notifications/initialized"})
        send({"jsonrpc": "2.0", "id": 2, "method": "tools/list", "params": {}})
        listing = response(2)
        tools = listing["tools"]
        normalized = {re.sub("[^a-z0-9]", "", x["name"].lower()) for x in tools}
        required = {"officelistapplications", "officelistdocuments", "officereaddocument"}
        missing = required - normalized
        assert not missing, f"Missing tools: {sorted(missing)}"
        assert len(tools) == 3, f"Unexpected tools exposed: {tools!r}"
        print("PASS: MCP handshake and exactly three read-only tools")
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=5)
        except subprocess.TimeoutExpired:
            proc.kill()
            proc.wait()

if __name__ == "__main__":
    try:
        main()
    except Exception as exc:
        print("FAIL:", exc, file=sys.stderr)
        raise SystemExit(1)
