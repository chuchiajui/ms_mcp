# MSMCP v1 candidate — Windows local acceptance test

**Manual testing only. GitHub Actions are prohibited.**

Use harmless, saved local files containing no personal data. On Windows 10/11
install .NET 10 SDK, desktop Word/Excel/PowerPoint and optionally Python 3.

## 1. Build, protocol and source gate

In repository root:

~~~powershell
.\scripts\verify.ps1
~~~

Expected: .NET restore/build succeeds with warnings treated as errors,
allowlist policy checks pass, protocol handshake lists **seven MCP tools**,
document discovery without allowlist is refused, and undo with writes disabled
is refused. This does not invoke GitHub Actions.

## 2. Read-only default deny

Start MSMCP with neither MSMCP_ALLOWED_FILES nor MSMCP_ENABLE_WRITES defined.
OfficeListApplications may detect apps; OfficeListDocuments("word") must
return scope_required, regardless of whether Word is open.
OfficeUndoLastEdit must return write_disabled.

## 3. Explicit saved-file scope

Create and save distinct harmless fixtures:

- C:\MSMCP-Test\allowed.xlsx, with Sheet1!A1 = BEFORE; Sheet1!A2 = 2
- C:\MSMCP-Test\blocked.xlsx, with Sheet1!A1 = PRIVATE-NOT-READABLE
- C:\MSMCP-Test\report.docx, with first paragraph: Old paragraph
- C:\MSMCP-Test\slides.pptx, with slide 1 shape 1 text: Old slide text

Configure MCP server environment:

~~~powershell
$env:MSMCP_ALLOWED_FILES = 'C:\MSMCP-Test\allowed.xlsx|C:\MSMCP-Test\report.docx|C:\MSMCP-Test\slides.pptx'
~~~

Launch the MCP server through a client inheriting this variable, or configure
the client's per-server environment. **Restart** server after any env change.

Open fixtures in Office yourself. Verify:

1. OfficeListDocuments("excel") shows allowed.xlsx but not blocked.xlsx.
2. OfficeReadDocument only accepts the allowed workbook's actual index and
   exact expected name.
3. Reading the blocked workbook yields document_not_allowed.
4. A different expected document name returns stale_document.
5. Word and PowerPoint content preview works on permitted files.
6. Unsaved files, relative paths and cloud URL files remain inaccessible.

## 4. Write gate

Set MSMCP_ENABLE_WRITES=1 in the per-server environment and restart MSMCP.
Test each tool on only the permitted fixture, never production documents.

**Excel:**
- First record the workbook's actual index, name, cell's current Formula.
- Invoke OfficeSetExcelCell(index, name, "Sheet1", "A1", "BEFORE", "AFTER").
- Deny Windows dialog: confirm A1 stays BEFORE.
- Repeat and approve: confirm A1 becomes AFTER and file remains unsaved.
- Submit stale expectedFormula "BEFORE" again; expect edit_conflict.
- Call OfficeUndoLastEdit, approve: A1 becomes BEFORE.
- Independently change A1, then invoke undo; expect conflict refusal.
- Test a formula cell, numeric value, blank cell and leading-zero string;
  record any type/coercion or locale difference.

**Word:**
- Call OfficeReplaceWordParagraph on paragraph index 1, expected "Old paragraph",
  replacement "New paragraph".
- Reject dialog; confirm no change. Approve; verify text, paragraph mark,
  surrounding paragraphs and inline styling.
- Undo and inspect the same properties.

**PowerPoint:**
- Call OfficeReplacePowerPointShapeText for slide index 1, shape index 1,
  expected "Old slide text" and replacement "New slide text".
- Reject dialog; confirm no change. Approve; verify shape text and formatting.
- Undo and inspect the same properties.

**Saving:** No tool may call Save or SaveAs. The Office title bar should show
unsaved changes after an approved edit. Save or discard them **manually**.

## 5. Timeout and conflict recovery

- Try a busy/modal Office application; observe timeouts.
- If a request times out, inspect the document manually before retrying:
  a COM operation may continue running after timeout.
- Test changing document order between discovery and read.
- Test multiple instances of Excel/Word and note any missed ROT instances.
- Test closing an allowed document before editing, and restarting MSMCP
  before undo. Both should refuse or return an understandable error.

## 6. Publication / stable release checklist

- [ ] Windows .NET build passes
- [ ] Seven-tool MCP smoke test passes
- [ ] Default-deny, allowlist and blocked fixture checks pass
- [ ] Excel edit / reject / conflict / undo pass
- [ ] Word edit / reject / conflict / undo pass
- [ ] PowerPoint edit / reject / conflict / undo pass
- [ ] Formatting and Excel typing are documented from observations
- [ ] Office timeout and restart behavior reviewed
- [ ] Git history checked for privacy before public visibility
- [ ] GitHub Actions disabled in Settings
- [ ] No workflow files exist

If any unchecked item remains, publish only as **source release candidate**;
do not label a stable production v1.0.0 binary/tag.
