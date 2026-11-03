"""Conservative pre-publication checks. No network or secret uploads."""
import pathlib
import re
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
FORBIDDEN = {".env", "id_rsa", "id_ed25519"}
SECRET = re.compile(rb"-----BEGIN (?:RSA |EC |OPENSSH )?PRIVATE KEY-----|"
                    rb"gh[pousr]_[A-Za-z0-9_]{25,}|"
                    rb"github_pat_[A-Za-z0-9_]{30,}|"
                    rb"AKIA[0-9A-Z]{16}")
issues = []

# No GitHub-hosted jobs, even manual-only workflow_dispatch jobs.
workflow_dir = ROOT / ".github" / "workflows"
if workflow_dir.exists() and any(p.is_file() for p in workflow_dir.rglob("*")):
    issues.append("Prohibited GitHub Actions workflow present in working tree")

for file in ROOT.rglob("*"):
    if not file.is_file() or ".git" in file.parts or "dist" in file.parts:
        continue
    if file.name in FORBIDDEN or file.suffix.lower() in {".pfx", ".p12", ".pem", ".key"}:
        issues.append("Sensitive-looking path: " + str(file.relative_to(ROOT)))
        continue
    if file.name == "prepublish_audit.py":
        continue
    if file.stat().st_size <= 2_000_000 and SECRET.search(file.read_bytes()):
        issues.append("Possible credential in: " + str(file.relative_to(ROOT)))

try:
    history = subprocess.run(["git", "rev-list", "--objects", "--all"],
                             cwd=ROOT, text=True, capture_output=True, check=True)
    for row in history.stdout.splitlines():
        parts = row.split(" ", 1)
        if len(parts) < 2:
            continue
        name = parts[1]
        basename = pathlib.PurePosixPath(name).name
        if basename in FORBIDDEN or pathlib.PurePosixPath(name).suffix.lower() in {
                ".pfx", ".p12", ".pem", ".key"}:
            issues.append("Historical sensitive-looking file: " + name)
except (OSError, subprocess.CalledProcessError):
    issues.append("Git history unavailable: manual audit incomplete")

if issues:
    for issue in issues:
        print("CHECK:", issue, file=sys.stderr)
    raise SystemExit(1)

print("PASS: basic working-tree / history filename checks.")
print("NOTE: this is not a complete credentials or historical blob scan.")
