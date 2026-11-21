# MSMCP

**MSMCP** is an open-source, local-first Model Context Protocol (MCP) server for
**Microsoft Word, Excel, and PowerPoint** on an interactive Windows desktop.

> **Public-source release candidate — not an accepted stable v1.0 build.**
> The implementation has **not yet passed an actual Windows/.NET/Office integration
> test**. See [release gates](docs/RELEASE_CHECKLIST.md) and
> [manual acceptance](docs/LOCAL_ACCEPTANCE.md).
> Not affiliated with or endorsed by Microsoft.

## What it does

MSMCP attaches to Microsoft Office processes **already open** in your current
Windows user session. It never launches an Office instance or opens a file.

| Tool | Default | Description |
| --- | --- | --- |
| OfficeListApplications | Available | Detect accessible running Office applications (no document contents) |
| OfficeListDocuments | Scoped read | List **only** approved, saved local documents |
| OfficeReadDocument | Scoped read | Bounded preview of an approved open document |
| OfficeSetExcelCell | Off | Compare-and-set one Excel cell or formula; local human approval |
| OfficeReplaceWordParagraph | Off | Replace one paragraph's content (not its paragraph mark) |
| OfficeReplacePowerPointShapeText | Off | Replace one slide shape's text |
| OfficeUndoLastEdit | Off | Revert only the latest MSMCP edit if it still matches |

Ordinary edit tools **never automatically save** a file. A separate
WordSaveDocument tool can save an already-open, allowlisted .docx only when
MSMCP_ENABLE_FILE_IO=1 and MSMCP_ENABLE_WRITES=1 are locally set and the user
approves the native Windows Yes/No prompt. Review changes inside Microsoft Office. One-step undo is in-memory only and disappears
when MSMCP restarts.

### Core safety properties

1. Document access is **default-deny**. Only exact absolute file paths listed
   in MSMCP_ALLOWED_FILES may be read or edited.
2. Editing is disabled unless MSMCP_ENABLE_WRITES=1 is provided **locally**.
3. Every edit requires a native Windows Yes/No dialog. Default button is **No**.
   An MCP host cannot confirm that dialog by simply calling a tool.
4. Every edit checks the expected existing content before changing it, and
   reads back the result afterwards.
5. No shell, PowerShell, VBA/macro, remote HTTP or cloud API tools are implemented.
   Normal edits never save. Explicit file tools support consent-gated Save,
   SaveAs2 to a temporary DOCX followed by a no-overwrite move, and copying
   a saved file. Existing destination files must never be overwritten.
6. **No recurring GitHub Actions.** One expressly authorized one-time manual Windows build may be run from the separate main-branch workflow; otherwise all checks are local.

This is not a Windows sandbox. An MCP client receiving a document preview can
see its contents. Only connect trusted clients. Read
[SECURITY.md](SECURITY.md).

## Word advanced prototype (development branch)

The Word extension contains **313 Word-specific tool definitions** beyond the
seven pre-existing Office tools (**320 MCP tools total**). They include structured reads and limited,
individually approved edits in many Word domains.

- Read built-in document properties and protection/write-state metadata.
- Insert, update and unlink fields in exact body ranges; only allowlisted safe
  fields are updated, and external/database/DDE/INCLUDETEXT/mail-merge fields
  are refused for insert/update operations.
- Inspect text spans, paragraphs, tables, section setup, styles, bookmarks,
  hyperlinks, fields, footnotes, endnotes, comments, revisions, equations,
  headers/footers, shapes, content controls, proofing and view state.
- Controlled edits (saved local **.docx** only; .docm/.doc/legacy write operations
  explicitly refused): text span, character/paragraph formatting, style, table
  cell text, section size/orientation, vertical alignment, section start mode and text columns,
  bookmarks, review comments,
  change-tracking state, table of contents, simple lists, header/footer text,
  inline image alternative text, content controls, proofing language and zoom.
- Numbered/bulleted-list indentation/outdentation and restart-numbering tools
  with explicit previous-state checks; other list items may be renumbered.
- Add rich-text, plain-text, date and two-option dropdown content controls;
  update Title/Tag or lock states on existing controls. All are scoped to
  saved, allowlisted .docx files and require native confirmation.
- Inspect reviewer metadata (author/initials/date, privacy-sensitive) and
  remove exactly one unthreaded comment while verifying its document text
  anchor remains intact; comments with replies are refused.
- Window-specific Word print/outline/draft modes, formatting-mark and field-code
  visibility toggles. Also supports paragraph reading direction, scoped proofing
  language, section gutter, one safe visible Unicode scalar insertion, and
  consent-gated hyperlink removal. View changes are user-visible and require
  local confirmation; they do not auto-save a document.
- Word-native literal and wildcard Find with actual range offsets; guarded
  replace-all (up to 100 matches), text insertion/deletion, exact UI selection,
  paragraph split/merge and page/section break insertion. Wildcard search is
  bounded to 400,000 characters; clipboard and global Undo/Redo are not exposed.
- Reference tools for Word statistics, footnotes, endnotes, HTTPS hyperlinks,
  removing bookmarks and inserting TOC.
- Rectangular-table geometry inspection, appending one row/column, setting
  row height (preserving the current HeightRule) and column width, toggling the first-row repeat-header flag,
  applying an existing table style, and setting AutoFit to fixed/content/window;
  merged/nonrectangular tables are rejected by structural dimension operations.
- Inspect existing inline/floating shape geometry, edit floating-shape alt text,
  and adjust an inline shape's width with aspect-ratio lock.
- Insert PAGE/NUMPAGES fields into a selected, unlinked header or footer;
  toggle first-page/odd-even header modes and link/unlink individual variants
  to the previous section with explicit content preview.
- Create, rename and modify a limited subset of custom paragraph styles,
  while refusing to modify built-in Word style definitions.
- Advanced character formatting: range highlight, single/double strikethrough,
  superscript/subscript, character spacing, horizontal scaling, small/all caps,
  and East Asian font family. All ten operations require exact range text and
  expected old values; mixed-format state is explicit.
- Inspect paragraph tab stops, add a single tab stop with alignment/leader,
  set paragraph shading background color using Word WdColor values, and set
  individual paragraph/table-cell border line styles while preserving width/color.
- Inspect table cell ranges/text/shading/borders, change one cell's background
  color, and set a single edge's border line style while preserving width/color.
  All edits use old-value and stable-range checks. No arbitrary
  picture-file import is exposed in this branch.
- Consent-gated creation of a bounded table and export to a **new** PDF file.
  PDF export additionally requires MSMCP_EXPORT_DIRECTORY to name an existing
  local directory; existing output files are rejected.

**These are source implementations, not validated Office functionality.**
There are [280 atomic Word capabilities](docs/WORD_CAPABILITY_MATRIX.csv)
across 16 domains; 280 have narrowly scoped source mappings; 0 unmapped in this curated catalog. Some backends need credentials or local services and do NOT match all native Word semantics.
The official Word Ribbon identifiers list and Word COM API reference are both
linked from [Word audit](docs/WORD_FEATURE_AUDIT.md). The repository also
includes a **local importer for every row of the official Word control list**;
see that audit for instructions. It does not turn every UI command into a
supported MCP feature.

The newer Word operations use Word's own Undo where appropriate;
OfficeUndoLastEdit covers only edits made through the older Office edit tools.
PDF export writes a new file; it does **not** save the original DOCX.

The local verification script additionally runs a Word post-consent
document-identity test program using fake Word objects; this does **not**
establish that the COM implementation works with real Word.

Run the dedicated [Word acceptance protocol](docs/WORD_LOCAL_ACCEPTANCE.md)
on an interactive Windows machine before trusting the implementation.

## System requirements

- Windows 10/11, signed-in **interactive desktop**, supported Office desktop apps
- .NET 10 SDK for building from source
- A local MCP host with stdio support
- Optional Python 3 for the MCP protocol smoke test

macOS, Office Online and remote Microsoft 365/Graph are **not supported** by
the current COM backend.

## Core Word functions (development branch, NOT live-verified)

The first user-workflow repairs add four source-implemented Word tools:

- `WordSaveDocument`: save an existing .docx to the **same path**, requiring
  `MSMCP_ENABLE_WRITES=1`, `MSMCP_ENABLE_FILE_IO=1`, a file allowlist, matching
  previous Saved state, and an explicit local confirmation. Saving is never
  implicitly triggered by another editing tool. A separate create, copy, and Save As workflow
  exists. Save As publishes to a new, explicitly allowlisted path without
  overwriting files; it is not live-verified in Word yet.
- `WordInsertInlinePicture`: insert a PNG/JPG embedded image at an exactly
  verified, collapsed body position. Supply explicit image paths in
  `MSMCP_ALLOWED_ASSETS` (pipe-separated, exact absolute paths, no wildcards).
  Image file size is limited to 10 MB; linked images are not supported.
- `WordMergeAdjacentCells`: merge a pair of horizontally adjacent cells
  in one simple table row with exact old text and table structure checks.
- `WordConvertTextToEquation`: promote an exact plain-text expression into
  a native Word math zone; Word's professional rendering must be checked.

**These are unverified C# source additions.** Run `npm test` and conduct
`docs/WORD_LOCAL_ACCEPTANCE.md` with disposable files. Neither tool safety nor
Word interoperability is established by a compile alone. The server remains
local Windows + stdio; it does not open or launch Office automatically.

## Document lifecycle and table structure (development, NOT Office-verified)

Four more file lifecycle operations are now registered:

- `WordOpenDocument`: open a previously saved, local, exactly allowlisted .docx
  in **already-running** Word after native approval. This does not start Word.
- `WordCreateDocument`: create a blank/new .docx with up to 10,000 characters
  of initial plain text. It needs BOTH exact `MSMCP_ALLOWED_FILES` and
  `MSMCP_ALLOWED_NEW_FILES` entries for the output path. A Word temp save is
  published with `File.Move(..., overwrite: false)`; the target cannot be
  overwritten. It reopens the new document; check the result in Word.
- `WordCloseSavedDocument`: close only if Word reports no unsaved changes;
  approval is required. Does not silently discard unsaved changes.
- `WordCopySavedDocument`: copy only currently saved on-disk DOCX bytes to
  an unused new allowlisted path. It does **not** copy unsaved Word edits.
- `WordSaveAsNewDocx`: save the active document, including pending edits, to
  a new exact allowlisted DOCX path using a temporary SaveAs2 and a no-overwrite
  file move; reopens the new file. Inspect partial failures and recover
  temporary files if Word or the filesystem stops mid-operation.

File creation/opening requires `MSMCP_ENABLE_WRITES=1` and
`MSMCP_ENABLE_FILE_IO=1` plus per-file allowlisting and native approval.
The exact new target must also be in `MSMCP_ALLOWED_NEW_FILES`. These
settings must be supplied locally to the MCP server, not assumed from
the AI client. Use only test files until manual acceptance is complete.

New destructive table operations: `WordInspectTableSnapshot` provides an
exact table range, dimensions, and SHA-256 fingerprint to use with
`WordDeleteTable`, `WordDeleteTableRow`,
`WordDeleteTableColumn` and `WordSplitTableCell`. These are restricted to
small rectangular tables and require consent; Word formatting may change.
Neither deletion nor splitting automatically saves or provides rollback.

**Do not interpret successful npm test as a live Microsoft Word integration
test.** Manually test with disposable fixture documents before public release.

## Essential layout controls (development, unverified)

Five additional Word tools cover work that was previously impossible or overly
restricted: `WordInsertTableAtPosition`, `WordSetPaperSizePreset` (Letter/A3/A4/
A5/B5), `WordInsertTextBox`, `WordSetTextBoxText`, and
`WordSetFloatingShapeWrap`. Changes require exact preconditions and local
consent, do not auto-save and may reflow pages. Inspect placement, layout,
text content, and Word Undo using disposable fixtures before trusting output.

## Everyday Word edits, review, exporting and proofing (source-only)

The previous practical batch added 25 Word MCP tool definitions, including:

- Single/all tracked revision decisions, backed by a complete bounded snapshot
  of all pending revisions, exact old values and native Yes/No confirmation.
  These edits can be destructive; bulk actions refuse multi-story documents\n  because unexamined header/footer revisions must not be changed. Use test documents.
- Direct-font-format reset, applying existing character styles, standard bullet
  or numbered lists, and native Word equation linear/professional display.
- Spelling/grammar issue locations and Word spelling suggestions (read-only).
  No automatic proofreading corrections or translation services.
- Inline-image crop, floating-shape positioning, rectangle/ellipse creation,
  shape RGB fill/line updates and table captions.
- Word document-variable inspection/add/update (variables may contain private
  document data).
- Native print preview and **single-copy physical printing**. Printing is
  separately disabled unless `MSMCP_ENABLE_PRINTING=1`; Word also requires
  write opt-in, matching active printer and explicit native confirmation.
  Printing returns submitted/unverified; printer output is not guaranteed.
- XPS export to a new file in `MSMCP_EXPORT_DIRECTORY`, using a temporary
  file and a no-overwrite move.
- Same-document `Range.FormattedText` copy/paste, without the system clipboard,
  plus table-to-tabbed-text and tab-delimited-text-to-table conversions. Those
  conversions can alter layout or formatting and do not auto-save.

**No real Office acceptance has occurred for the new batch.** Matrix statuses
remain `code_present_unverified`; it would be inaccurate to claim complete
Word feature parity or production readiness.

## Academic document references and structured formatting (development, not verified)

Eleven additional Word tool definitions target serious reports and long documents:

- Word-native bookmark cross-reference, heading/caption target listing and
  insertion. Cross-references use Word field codes, not text copied by the AI.
  Targets are re-read before a consented insertion. In this version heading
  references support page numbers; caption references support page, entire
  caption, and caption label/number.
- Generate a Table of Figures from an existing localized caption label.
  Mark XE index entries and generate a real alphabetic index.
- Sort a rectangular table on one column (ascending or descending), optionally
  keeping a header. Exact whole-table text SHA-256 is required before consent,
  and the row-text multiset is compared after sorting. Word's language-specific
  ordering and styling still require visual inspection.
- Change a **custom** paragraph/character style's base style, rejecting
  built-in style mutation, incompatible style types, apparent cycles and
  uninspectable ancestry.
- Continue Word numbering from an existing compatible prior list using its
  original ListTemplate. Word may renumber neighboring paragraphs.
- Replace one embedded Word picture in place using a separately allowed PNG/JPG,\n  an exact old-image snapshot and local approval. The new image may lose crop\n  or other formatting; inspect it in Word before saving.\n- Configure a section's native line numbering (count interval, starting
  number and restart mode). Retrieve Word's cached readability metrics
  without launching any external correction/translation service.

As in the existing prototype, these operate on an already-open, explicitly
allowlisted .docx, require local write opt-in and native Yes/No approval for
changes, recheck the document scope after approval, and **do not save the
document automatically**. No actual Windows Word acceptance has been recorded.

## Styles, page layout, comparison and legacy forms (unverified)

This development batch adds eight MCP tool definitions:

- `WordDeleteCustomStyle` deletes only an explicitly named, non-built-in
  paragraph/character style with unchanged style count and native consent.
  Styles in use can be reformatted when it is deleted.
- `WordSetSectionColumnLayout` updates spacing and the dividing line for
  existing evenly spaced, multi-column sections. The column count remains
  unchanged; use the previously available section column-count tool first.
- `WordSetSectionPageBorder` changes one side's page-border line style
  (none or single), without rewriting the other three sides.
- `WordCompareOpenDocuments` compares two *already-open, saved*, exactly
  allowlisted local DOCX files using native Word tracked revisions. Comparison
  is generated into a NEW unsaved Word window; originals are not saved.
  The result is not automatically placed on the allowlist, and needs
  manual review and saving. No silent merge or overwrite is attempted.
- `WordListLegacyFormFields`, `WordInsertLegacyCheckbox`,
  `WordInsertLegacyTextInput` and `WordSetLegacyCheckboxState` support
  native legacy form fields (not modern ContentControls). Changes require
  native permission; a document protected for filling forms remains
  outside this prototype's Word write scope.

All operations above are **code-present only**; none have been compiled or
accepted against a real desktop Word installation in this environment.
These additions are not a promise of complete Word feature parity.

## Document diagnostics and legacy form values (source-only)

Eight additional Word MCP tools are now registered:

- `WordInspectCompatibilityMode` reads Word's current CompatibilityMode,
  SaveFormat and running Word version; it does not convert the document.
- `WordInspectRangeProofingLanguage` reports Word's assigned LanguageID,
  LanguageIDFarEast and NoProofing state for an exactly matched text range.
  This is **not** automatic language detection.
- `WordInspectPermissionStatus` reads Word protection/read-only state and
  whether IRM appears enabled, without listing individual users or altering
  permissions. Unknown IRM state is returned as null, not guessed.
- `WordInspectPrivacyMetadata` lists built-in document-property names and
  values, which **may include private names and comments**. This is an
  inspection tool, **not** full document inspection or metadata removal.
- `WordThesaurusSuggestions` uses the locally installed Word thesaurus
  and a specified language ID. It makes no document edits and does not
  contact an MSMCP translation service.
- `WordInspectLegacyTextInputOptions`, `WordSetLegacyTextInputResult`, and
  `WordSetLegacyTextInputDefault` read or update a named legacy text-form
  field. Write operations require native approval and verify the previous
  value; 255-character default/result limits apply. This covers legacy
  text-input options, **not** every type of form control.

The generic native Word permission dialog now accurately distinguishes
ordinary edits from explicit Save/Save As/file operations. File-writing
operations still require their separate local opt-ins.

All added implementations remain **unverified in real Word** and must be
tested with disposable files before a production release.

## Advanced list templates and structured content controls (25 tools; UNVERIFIED)

The latest Word batch adds **25 distinct MCP tool definitions** backed by
native Word COM methods/properties (10 list-template tools, 15 content-control
tools). See [the full method checklist](docs/WORD_25_TOOL_BATCH.md).

**List templates (10):** enumerate existing document templates/levels; create a
new named 9-level outline template; apply a document-owned template to an exact
paragraph; set its number format, number style, trailing separator, start
value, tab position and numbering alignment. Existing document-owned templates
can be **shared across multiple paragraphs**: editing one level may reformat
the entire document. Built-in list galleries are not edited.

**Content controls (15):** inspect complete dropdown/combo option
labels/values and a SHA-256 snapshot; add, rename, change stored value,
remove, clear, select, move up/down; inspect advanced control
attributes; change appearance, color and date display/storage/locale.
These tools require an exact original control ID, unchanged option snapshot,
a native Windows approval for mutations, and post-consent identity rechecks.
Controls bound to XML are **refused for editing**, not silently unbound.
Selecting a dropdown entry returns `invoked_unverified` until visible
Word content is checked. Each tool uses the existing write opt-in and never
saves the document automatically.

A successful MCP list response or successful `npm test` does **not** prove
real-Office compatibility. Exercise the acceptance cases on disposable
Windows DOCX files before making this branch production-ready.

## Native charts, comments, templates and Word window view (22 tools)

This source-only batch adds **22 distinct MCP tools**:

- **12 chart operations**: list/inspect native inline and floating charts,
  insert new inline/floating charts, and set type, style, title visibility/
  text, legend visibility/position and row/column plotting. Word may activate
  an embedded Office chart workbook. Existing workbook source data is NOT
  modified through these tools; chart-data editing remains unsupported.
- **4 comment-thread operations**: list and inspect threaded comments, reply
  to an existing root comment, and set its native Done flag. Microsoft Word's
  redesigned comments UI may not visibly apply Done; this must be verified
  with both legacy and new comments experiences.
- **3 template operations**: inspect the currently attached template, list
  AutoText entry names, and attach a macro-free **.dotx** from an exactly
  configured `MSMCP_ALLOWED_TEMPLATES` path. Dotm/macros, symlinked files,
  network locations and unapproved templates are refused. The file's SHA-256
  is checked again after native confirmation. No implicit DOCX Save occurs.
- **3 active-window view operations**: inspect view options, toggle bookmark
  indicators, and show/hide Hidden text. These do not change document content.

All changes are scoped to an already-open allowlisted document, require
`MSMCP_ENABLE_WRITES=1` and local Windows approval, and are revalidated
after confirmation. These are *source-present, Windows-UNVERIFIED*; do not
interpret the higher tool count as production readiness.

Full list and acceptance plan: [Word 22-tool batch](docs/WORD_22_TOOL_BATCH.md).

## Latest Word completion engineering and Windows CI

The current development branch adds **28** actual Word MCP methods
(WordFinishEssentials, WordSmartArtEssentialTools, WordLocalMailMergeTools,
WordFinalLayoutTools, WordEmbeddedChartDataTools,
WordBibliographyEssentials, WordProtectionEssentialTools).

They include local Undo/Redo with a separate opt-in; Final flag; themes and
Normal font; East Asian ruby and combined-line typography; SmartArt
insertion and node text; local CSV-only mail merge to a **new unsaved**
document; nested tables and grouping; embedded-only chart data cells;
existing Word bibliography citations; and local password protection.
The password is typed into a masked native Windows dialog, never passed
as a tool argument. Each mutation requires the document allowlist and
local approval, plus separate opt-ins for high-impact operations.

**Build/test status is separate from source status.** The new
`npm test` runs a Windows .NET 10 build, policy checks, static audits, and an MCP handshake with all dangerous write flags disabled. Run it locally on Windows, except the one authorized single-run build workflow on main. No source/build check can verify live Word COM behavior.
The remaining feature matrix entries are not automatically reclassified
because a partially related diagnostic tool exists.

## Newly implemented content, layout and custom XML workflows

Further additions include formatted text moving, font animation, built-in
Heading 1–9 numbering, two-document main-story concatenation into a **new
unsaved file**, section header image/text watermark insertion, and local
SVG vector icons. SVG import is limited to explicit paths in
`MSMCP_ALLOWED_ICONS` and a strict no-script/no-external-resource XML
subset.

Custom XML is document-scoped: `MSMCP_ENABLE_CUSTOM_XML=1` is required to
add bounded DTD-free parts and link a currently unmapped, unlocked content
control by simple absolute element path. Existing approved macro-free DOTX
BuildingBlocks have separate opt-in `MSMCP_ENABLE_BUILDING_BLOCKS=1`.
No arbitrary XML entity, network reference or legacy template macro is run.

**The matrix's remaining 10 gaps are not claimed as implemented** simply
because Word can expose a dialog or a related inspection tool. See
[the completion audit](docs/WORD_COMPLETION_AUDIT.md) before announcing
Word feature parity.

## Word full-capability qualification exam

To check a **real running Word** instance without granting write access:
open `.word-exam/fixtures/research_report.docx` in Word and run
`python scripts/word-live-read-smoke.py --fixture research_report.docx`.
This performs three read-only Word MCP calls against one synthetic file;
it does **not** mark any of the 313 exam cases as passed.

The Word MCP **313-method exam framework** is now included. It generates
one independent question per actual source-registered Word tool, produces
synthetic 50-section DOCX and other fixtures, and keeps a fail-closed
evidence ledger and seven separate release gates.

Read [the backend capability limits](docs/WORD_BACKEND_LIMITS.md) and [the exam specification](docs/WORD_FULL_EXAM.md). For the next interactive Windows Word session, use the [midday checklist](docs/WORD_MIDDAY_CHECKLIST.md) and run:
    
~~~powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\word-midday-preflight.ps1
~~~

This prepares local checks, the 313-case inventory and synthetic fixtures; it does not perform any real Word operations. Alternatively, use these individual commands:

~~~powershell
npm run test:source
npm run exam:inventory
npm run exam:fixtures
python scripts/word_exam.py init --require-count 313 --run-dir .word-exam/runs/qualification-001
python scripts/word_exam.py report --run-dir .word-exam/runs/qualification-001
~~~

All generated records and evidence belong in the ignored `.word-exam/`
folder and must not be uploaded to the public repository. **No Word tool has
been marked as desktop-verified by creating this framework.**
All live Word qualification steps must run locally. Do not add new GitHub Actions workflows or rerun the one-time exception.

## npm verification entrypoint (Windows)

Node.js 20+ is optional; the server itself is **C#/.NET 10**, not npm.
The npm scripts are convenience wrappers over the actual local verification.

~~~powershell
npm test                # .NET release build, policy checks, Word scope checks, Python source audits and MCP handshake
npm run test:source     # Source/catalog checks only; does NOT compile or talk to Office
npm run test:office     # Print manual Office acceptance requirements; NOT a passing test
~~~

Full `npm test` requires Windows, .NET 10 SDK and Python 3; a passing exit
code **does not certify Word/Excel/PowerPoint desktop behavior**. Before any
stable release, follow `docs/WORD_LOCAL_ACCEPTANCE.md` and
`docs/LOCAL_ACCEPTANCE.md` with harmless local fixtures and record the result.
Run `npm test` locally on Windows. The sole manual one-time build exception cannot replace Word acceptance.

## Build and verify locally

Clone the repository and open PowerShell from the project root:

~~~powershell
dotnet restore .\src\MSMCP\MSMCP.csproj
dotnet build .\src\MSMCP\MSMCP.csproj -c Release
.\scripts\verify.ps1
~~~

Verification runs locally, including a policy test program and an MCP handshake smoke test if Python is installed. **No new or recurring GitHub Actions are authorized; only the single manual main-branch build exception is allowed.**

A passing build alone is not sufficient for release: test with actual desktop
Office and harmless fixtures using
[docs/LOCAL_ACCEPTANCE.md](docs/LOCAL_ACCEPTANCE.md).

## Configure an MCP client

Example of a common stdio MCP configuration (client syntax may vary):

~~~json
{
  "mcpServers": {
    "msmcp": {
      "command": "dotnet",
      "args": [
        "C:\\YOUR\\PATH\\ms_mcp\\src\\MSMCP\\bin\\Release\\net10.0-windows\\MSMCP.dll"
      ],
      "env": {
        "MSMCP_ALLOWED_FILES": "C:\\MSMCP-Test\\demo.xlsx|C:\\MSMCP-Test\\report.docx|C:\\MSMCP-Test\\slides.pptx"
      }
    }
  }
}
~~~

Replace paths with your own local **saved test documents**. Office must be opened
by you first. The pipe character (|) separates allowlisted file paths;
directory entries and wildcard grants are not supported.

At startup, the write features remain disabled. To **opt in**, add the
following per-server environment variable:

~~~json
"MSMCP_ENABLE_WRITES": "1"
~~~

No tool exposed by MSMCP can bypass the local Windows confirmation dialog.
If you can't see a dialog, do not use write tools. Restart MSMCP when changing
environment variables.

**Important:** Do not put sensitive production documents in the allowlist when
testing with a cloud-hosted AI model; the model-hosting client may receive
the returned document content.

## Sample use

Read-only:

1. Open a harmless local Word/Excel/PPT file in Office.
2. Call OfficeListApplications.
3. Call OfficeListDocuments("excel").
4. Call OfficeReadDocument using the returned one-based document index and
   exact name. Preview output is deliberately bounded.

Excel editing (only after enabling writes):

1. First inspect the workbook via OfficeReadDocument.
2. Call OfficeSetExcelCell with its document index, exact name, worksheet name,
   single A1 address, current formula/text, and desired replacement formula/text.
3. Verify the **Windows native confirmation dialog**, then approve or decline.
4. Check the returned status. Inspect the changed Excel workbook.
5. Call OfficeUndoLastEdit if needed, or save/discard in Excel yourself.

Word edits affect one paragraph and may change **inline text formatting**.
PowerPoint text replacement may change **formatting inside the chosen shape**.
Excel Formula can coerce strings to numbers or dates. Verify visual output,
formulas and styles before saving.

MSMCP does not currently provide full Word feature parity, transactions across
several Office applications, binary releases, Outlook tools, Graph integration,
or screen-based validation.

## Privacy, limitations and support

- Exact local-path allowlist only; no unsaved/cloud document previews.
- No guarantee that Office has no background activity from COM property reads.
- COM ROT attachment can be delayed or incomplete with multiple Office instances.
- A slow Office COM call can time out while the underlying STA operation is
  still blocked; **inspect Office before retrying**.
- Undo is only one step and only while this server process remains running.
- Release acceptance is manual and documented, not CI-backed.

To create a local Windows release-candidate ZIP **after completing manual
Office acceptance**, run:

~~~powershell
.\scripts\release-local.ps1 -ManualAcceptanceCompleted
~~~

This creates a local ZIP and prints its SHA-256 without needing hosted release automation
hash; it does not publish or upload artifacts on your behalf.

Further docs:
[Security](SECURITY.md) ·
[Roadmap](docs/ROADMAP.md) ·
[Acceptance](docs/LOCAL_ACCEPTANCE.md) ·
[Release checklist](docs/RELEASE_CHECKLIST.md) ·
[Word capability audit](docs/WORD_FEATURE_AUDIT.md) ·
[Word local acceptance](docs/WORD_LOCAL_ACCEPTANCE.md) ·
[Changelog](CHANGELOG.md).

## License

MIT License — see [LICENSE](LICENSE).

**Verification policy:** This Word feature branch contains no GitHub Actions workflow. Only one explicitly authorized manual build workflow on main may be executed once. All subsequent checks and Office interaction are local; no automated releases.
