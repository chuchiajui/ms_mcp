# Contributing to MSMCP

MSMCP is a Windows-local Office MCP project under the MIT License.

**GitHub Actions are prohibited.** Do not add .github/workflows, trigger hosted
Action runs or require Action-based checks. All verification is local.

Before opening a PR:

1. Run scripts/verify.ps1 on Windows with .NET 10 SDK.
2. For COM changes, use harmless Office fixture documents.
3. Record consent, conflicts, verification, undo and formatting results.
4. Never attach personal documents or credentials.
5. Update docs/LOCAL_ACCEPTANCE.md and SECURITY.md as behavior changes.

For vulnerabilities, follow SECURITY.md, without public exploit details.
