# Word MCP acceptance: local-only fixtures, no GitHub Actions

This file is a **test protocol**, not a claim that tests were executed.
Every tool in this branch is source-implemented but unverified with actual Word.

## Preconditions

1. Install the .NET 10 SDK and desktop Microsoft Word on Windows 10/11.
2. Run PowerShell locally: .\scripts\verify.ps1
3. Create **new, synthetic, non-sensitive** files in C:\MSMCP-Test.
4. Set per-MCP-server MSMCP_ALLOWED_FILES to explicit full paths.
5. Enable edits only for the test MCP server by setting MSMCP_ENABLE_WRITES=1.
   Word write tools must refuse macro-enabled .docm and legacy .doc files.
6. For PDF exports, create C:\MSMCP-Test\Exports and set
   MSMCP_EXPORT_DIRECTORY to that absolute directory.
7. Never configure a network share, unattended service or public MCP endpoint.
8. Never enable or execute GitHub Actions.

## Fixture A — document.docx

Prepare a file manually in Word with:

- Five paragraphs (different named styles and inline bold/italic formatting).
- One 3×3 table, including one merged-cell specimen in a second table.
- An active numbered list and an active bulleted list.
- Two sections (different page sizes/orientations).
- Header and footer, including one section linked to previous.
- One bookmark, one hyperlink, one field, one TOC.
- One footnote, one endnote and a source comment.
- A tracked insertion and a tracked deletion.
- One picture with alternative text and one floating shape.
- One built-in equation and one rich-text content control.
- A non-English paragraph with explicit proofing language.

Create a separate protected and read-only test document.

## Required local read behavior

- [ ] WordOverview returns expected counts without mutating document.
- [ ] WordReadTextSpan supports valid start/end and rejects out-of-range input.
- [ ] WordListParagraphs paginates and preserves offsets and names.
- [ ] WordListTables and WordReadTableCell handle regular tables.
- [ ] Merged table cells return a controlled error when index is unavailable.
- [ ] WordListSections returns dimensions in points.
- [ ] WordListStyles and WordInspectStyle return expected styles.
- [ ] WordListBookmarks, WordListHyperlinks, WordListFields expose only the allowed document.
- [ ] WordListComments and WordListRevisions expose reviewer data only when explicitly requested.
- [ ] WordListContentControls and WordInspectContentControl return expected IDs and types.
- [ ] WordListNotes supports both endnote and footnote.
- [ ] WordListToc, WordListEquations and WordListInlineShapes paginate correctly.
- [ ] WordListFloatingShapes returns type and alt text.
- [ ] WordProofingOverview reports counts and language without auto-correction.
- [ ] WordReadView reads the active Word window state.
- [ ] WordReadHeaderFooter handles primary, first, even and missing variants.
- [ ] WordFindText returns correct bounded offsets and truncation flag.

## Consent-gated writes

For **each** write tool:

- [ ] Without MSMCP_ENABLE_WRITES, return write_disabled.
- [ ] Refuse file not in allowlist and refuse protected/read-only files.
- [ ] Refuse stale document index and mismatching expected name.
- [ ] Refuse mismatched expected old value without showing a confirmation dialog.
- [ ] Confirmation defaults to **No**.
- [ ] Clicking No does not mutate document.
- [ ] Clicking Yes mutates exactly the intended target.
- [ ] Read-back matches expected value (or returns verification_failed).
- [ ] No source document is auto-saved.
- [ ] Source document supports Word UI Undo where applicable.
- [ ] A timed-out call does not silently claim success.

### Tool-specific Word checks

| Tool | Specimen and additional expectation |
| --- | --- |
| WordReplaceTextSpan | Replace short plain span; do not overwrite final paragraph mark |
| WordSetFont | Bold, Italic, Underline, Size, Name, Color |
| WordSetParagraphFormat | Alignment, indents, line spacing, keep-with-next |
| WordSetParagraphStyle | Use existing style, reject nonexistent name |
| WordSetTableCellText | Regular 3×3 table, check end-of-cell marker |
| WordSetPageDimension | Margins and paper dimensions in points |
| WordSetPageOrientation | Portrait / landscape in selected section |
| WordSetTrackChanges | Toggle document-level revision tracking |
| WordAddBookmark | Unique name and expected range |
| WordAddComment | Correct anchor and author identity |
| WordUpdateToc | Observe field and page number changes |
| WordInsertTableAtEnd | Creates one bounded table; count changes by exactly one |
| WordSetHeaderFooterText | Refuses linked-to-previous until manually unlinked |
| WordSetSimpleList | Bullet/number/none; inspect linked list side effects |
| WordSetContentControlText | Unlocked rich/plain text only |
| WordSetInlineShapeAltText | Updates one image's alternative text |
| WordSetParagraphLanguage | Changes proofing language, not document content |
| WordSetZoom | Affects intended open window |
| WordExportPdf | Requires configured existing output directory, produces NEW file, refuses overwrite |

## Publication / completion gates

- [ ] All documented tool cases executed using actual Word on Windows.
- [ ] Word formatting changes inspected for style loss and unexpected reflow.
- [ ] PDF export inspected for content and tracked-change privacy.
- [ ] Office COM timeout, disconnected object and modal-dialog behavior tested.
- [ ] Review security impacts of inline/hyperlink content and reparse paths.
- [ ] All source feature matrix statuses updated with evidence and dates.
- [ ] No GitHub Actions.
- [ ] Do not claim *full Word coverage* while matrix contains not_implemented rows.

Keep statuses as code_present_unverified until tests pass. 
