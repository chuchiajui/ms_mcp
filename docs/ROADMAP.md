# MSMCP roadmap

## Scope

MSMCP is a local-first MCP bridge for Microsoft Office desktop applications.
It is not affiliated with or endorsed by Microsoft.

### v0.1 — read-only proof of concept (code added; Windows acceptance pending)

- [x] C# MCP stdio server skeleton
- [x] Detect an already-running Word, Excel, or PowerPoint instance via COM ROT
- [x] List document names and 1-based indices (up to 100)
- [x] Preview text from one explicitly selected document
- [x] Require the expected name when reading a document, to detect a changed index
- [x] Bound text, sheet, slide and paragraph previews
- [x] Default-deny document content: allow only locally saved file paths explicitly listed in MSMCP_ALLOWED_FILES
- [x] Local policy assertions (not yet executed in Windows environment)
- [x] Serialize Office operations on STA with a timeout
- [x] No write, Save, macro, UI automation or arbitrary command execution tools
- [x] Local-only verification instructions; no GitHub Actions
- [x] Documented a step-by-step manual Windows acceptance checklist
- [ ] Restore and compile on Windows with .NET 10
- [ ] Execute local allowlist policy tests
- [ ] Verify MCP initialize, tools/list and tool calls locally
- [ ] Validate behavior in real Word, Excel and PowerPoint
- [ ] Check error behavior for an unresponsive or elevated Office instance

### v0.2 — safety foundations before any write tools

- Stronger file identity and explicit window scope (v0.1 has absolute-path allowlist)
- Per-operation authorization and a user-visible change preview
- Backup, rollback, idempotency and integrity checks
- Object identity stronger than document index plus name
- Integration tests against Office fixtures on a local Windows host
- Permission boundary and prompt injection review

### v0.3 — controlled edits

- Word text changes
- Excel cell/formula changes
- PowerPoint slide changes
- Read-back verification, conflict detection and rollback

### Later

- Cross-document transaction orchestration (best-effort with compensating actions)
- Microsoft Graph / OneDrive permissions and cloud files
- Optional Office.js backend for macOS and web

## Project rule: NO GITHUB ACTIONS

Do not add .github/workflows, use a GitHub Actions workflow, or make CI a release prerequisite.
Use local developer-run build, test and validation scripts. Review and merge are manual.

## Known v0.1 limitations

- Windows interactive desktop only, one accessible running COM application instance per app.
- COM ROT registration can lag application startup.
- A timed-out COM call cannot be safely aborted inside a thread; this implementation
  blocks additional Office requests until the prior STA worker exits.
- Data exposed by MCP tools is sent to the configured MCP client; do not connect
  this server to an untrusted client or read confidential documents inadvertently.
- Output is a bounded preview, not a lossless document export.
- Unsaved documents, cloud-backed URLs and files not explicitly allowlisted are deliberately inaccessible.
- MSMCP_ALLOWED_FILES uses | as delimiter, which is not permitted within a Windows local file name.
- No claim of successful local compilation or Windows/Office integration testing yet.
