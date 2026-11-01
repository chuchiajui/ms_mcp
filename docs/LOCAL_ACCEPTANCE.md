# MSMCP v0.1 — Windows local acceptance checklist

**Never use GitHub Actions for MSMCP.** All commands below run on your own Windows machine.

## Prerequisites

1. Windows 10/11 with .NET 10 SDK installed.
2. Microsoft Word, Excel and PowerPoint desktop applications, or whichever of these you plan to test.
3. Python 3 for the local MCP protocol smoke test.
4. A trusted local MCP host supporting stdio and per-server environment variables.

Run tests with **non-sensitive** sample files only. Do not use personal, work or school documents containing private information.

## A. Build and static policy checks

From the repo root in PowerShell:

~~~powershell
.\scripts\verify.ps1
~~~

Expected:
- Restore/build succeeds with warnings treated as errors.
- Document scope policy checks pass.
- MCP initialize, tools/list and default-deny discovery tests pass.
- No .github/workflows directory exists.

The script runs on your computer; it does not invoke GitHub Actions.

## B. Default deny

1. Start the server **without** MSMCP_ALLOWED_FILES.
2. Call OfficeListApplications; it may report running applications.
3. Call OfficeListDocuments with application = "word".
4. Expect an error code scope_required, **even if Word is running**.
5. Call OfficeReadDocument with application = "word", documentIndex = 1,
   expectedDocumentName = "anything".
6. Expect scope_required (or invalid_index if you deliberately supplied a nonpositive index).

## C. Exact file scope

Create and save two harmless sample documents, e.g.:

- C:\MSMCP-Test\allowed.xlsx (some cell values and formulas)
- C:\MSMCP-Test\blocked.xlsx (different dummy values)

Use an absolute path for the local server environment:

~~~powershell
$env:MSMCP_ALLOWED_FILES = 'C:\MSMCP-Test\allowed.xlsx'
~~~

Start the MCP server from the process that inherits this variable, or put the same variable in the MCP client's per-server environment configuration. **Restart the server after editing environment variables.**

1. Open both workbooks yourself in Excel.
2. Call OfficeListDocuments("excel").
3. Expect only the permitted workbook to be included. Its **index** is its
   position in Excel's complete Workbooks collection and may be greater than 1.
4. Call OfficeReadDocument with the returned index and exact name.
5. Expect a bounded preview from only allowed.xlsx.
6. Call OfficeReadDocument with another index, even if you know the name.
   Expect document_not_allowed.
7. Call with the right index but a different expectedDocumentName.
   Expect stale_document.
8. Remove the allowlist, restart MSMCP and verify no files are listed or readable.

Note: the v0.1 allowlist compares local, fully qualified paths lexically. It is
not an OS-level sandbox, and cloud URLs/unsaved files are intentionally unsupported.

## D. Word and PowerPoint fixtures

Repeat the allowed-file test with a saved Word file and a saved PowerPoint file.
Confirm paragraph/slide previews are bounded and no edit/save action occurs.

## E. Unresponsive Office and multi-instance behavior

These are **manual diagnostics**, not automated pass criteria:

- If Office is busy with a modal dialog, MSMCP may time out.
- A timed-out COM call can remain blocked on its STA thread; restart MSMCP
  after resolving a stuck Office process.
- Multiple Office instances may not all appear in the COM Running Object Table.
- Never run MSMCP as an unattended service or public endpoint.

## Acceptance record (fill in locally)

| Check | PASS/FAIL/SKIP | Notes |
| --- | --- | --- |
| .NET 10 restore/build | | |
| Document scope checks | | |
| MCP protocol smoke | | |
| Default deny | | |
| Excel allowed/blocked fixtures | | |
| Word preview | | |
| PowerPoint preview | | |
| Office stays unmodified | | |
| No GitHub Actions used | | |

Do not remove the Draft PR status or merge to main until actual Windows test results have been reviewed.
