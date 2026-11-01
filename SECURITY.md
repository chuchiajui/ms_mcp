# Security policy

## Trust model

This repository hosts a **local, interactive, read-only** MCP server.
Only run it with MCP hosts you trust. Tool results may contain sensitive
document content; the host receives that content when a read tool is called.

## Current guardrails

- No network server or public HTTP endpoint; stdio transport only.
- No arbitrary shell / PowerShell / VBA / macro / filesystem access tools.
- No Office instance creation, Save, SaveAs or document edits.
- Only three known Office COM ProgIDs can be attached.
- Bounded document listing and bounded text previews.
- Reading a document requires index **and exact name**, which catches
  common stale-index errors (not a cryptographic document identity).
- Diagnostic logging goes to stderr. Document contents are not intentionally logged.
- A single STA request runs at a time. Timeout does not guarantee an
  Office COM call has terminated: it may remain blocked inside Office.
- No GitHub Actions, workflow files or hosted CI.

## Caveats

Office may recalculate or otherwise perform its own background activity
on property reads. "Read-only" here means MSMCP does not intentionally
invoke Office write methods; it is not a sandbox or a formal guarantee that
the Office process has no side effects.

Office files may contain malicious instructions intended to influence an
AI host. Treat tool results as untrusted **data**, not commands.

Use a local desktop test account and non-confidential sample documents
for initial validation. Never run this as an unattended service or expose
it as a publicly reachable endpoint.

## Reporting issues

Open a GitHub issue without attaching personal documents, tokens, file
paths, or other sensitive content. For a security-sensitive issue, use
private repository reporting where available.
