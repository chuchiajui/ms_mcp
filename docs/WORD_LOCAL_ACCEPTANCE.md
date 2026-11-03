# Word MCP acceptance: local-only fixtures, no GitHub Actions

This file is a **test protocol**, not a claim that tests were executed.
Every tool in this branch is source-implemented but unverified with actual Word.

## Preconditions

1. Install the .NET 10 SDK and desktop Microsoft Word on Windows 10/11.
2. Run PowerShell locally: .\scripts\verify.ps1 (includes 10
   fake-document Word post-consent identity and permission checks)
3. Create **new, synthetic, non-sensitive** files in C:\MSMCP-Test.
4. Set per-MCP-server MSMCP_ALLOWED_FILES to explicit full paths.
5. Enable edits only for the test MCP server by setting MSMCP_ENABLE_WRITES=1.
   Word write tools must refuse macro-enabled .docm and legacy .doc files.
6. For PDF exports, create C:\MSMCP-Test\Exports and set
   MSMCP_EXPORT_DIRECTORY to that absolute directory.
7. Never configure a network share, unattended service or public MCP endpoint.
8. Never enable or execute GitHub Actions.

## Priority core workflow acceptance — unverified until checked in real Word

Use **disposable** files only. Run npm test first, then launch a trusted MCP
host connecting to the locally built stdio server.

- [ ] With MSMCP_ENABLE_WRITES unset, all four WordCoreTools writes refuse
      with write_disabled, without editing or saving.
- [ ] With writes enabled but MSMCP_ENABLE_FILE_IO unset,
      WordSaveDocument refuses with file_io_disabled.
- [ ] Save: use an already-open, already-saved, allowlisted .docx that has
      unsaved harmless changes. Call WordSaveDocument(expectedSaved=false).
      Decline the native dialog and verify disk bytes remain unchanged.
      Approve a second time, verify the file is saved to the same path,
      and reopen it to confirm the change persists. Verify stale name/path,
      Saved-state mismatch, protected/readonly state and disabled opt-in.
- [ ] Picture: set MSMCP_ALLOWED_ASSETS to ONE exact local harmless PNG/JPG
      path. Check rejection of another path, network path, >10 MB file,
      stale surrounding text or stale insertion offset. Decline once; verify
      the document and shape count unchanged. Approve once; verify a single
      embedded InlineShape and no auto-save. Inspect size/wrapping visually.
- [ ] Table: prepare a 3x3 unmerged table. Inspect its rangeStart, row cell
      count and two neighboring cell contents. Decline then approve merge.
      Confirm one fewer cell in that row; both original texts remain visible
      and original DOCX stays unsaved. Test stale texts, merged/nonuniform
      tables and invalid indices. Inspect formatting and Word Undo.
- [ ] Equation: insert a plain-text expression into a test paragraph and
      capture its exact range offsets. Decline once, then approve. Confirm
      Word shows a native editable equation (not merely formatted text).
      Test stale ranges, final paragraph mark and text already in an equation.
- [ ] After any Office timeout, inspect Word manually before retrying.
      A timeout does not prove that the COM operation had no effect.

Core source now supports an explicit Save operation only after local
permission and approval. The older rule **normal edits do not auto-save**
still applies; do not infer that other tools persist changes.

## Priority document lifecycle and table structure — manual checks

- [ ] `WordOpenDocument`: refuse an unallowlisted or network/legacy document;
      reject duplicate open; No means nothing opens; Yes opens an existing
      .docx in the already-running Word instance, then list it again.
- [ ] `WordCreateDocument`: only succeeds when the exact NEW target path
      is in both MSMCP_ALLOWED_FILES and MSMCP_ALLOWED_NEW_FILES, and file I/O
      and writes are enabled. Decline permission; confirm no file. Approve,
      reopen and verify initial text. Try existing target; it must refuse
      overwrite. Test a destination race, Word COM failure, and temp cleanup.
- [ ] `WordCloseSavedDocument`: refuse an unsaved/modified document; decline
      confirmation; confirm no close. Close a saved disposable file and verify
      WordListDocuments no longer lists it.
- [ ] `WordCopySavedDocument`: refuse a source with unsaved edits, a new
      target outside the exact allowlists, or existing target. Accept a copy;
      verify identical disk bytes. Original must stay open and unchanged.
- [ ] `WordSaveAsNewDocx`: use a disposable open document with unsaved edits.
      Decline once (no output); approve and verify the new file contains the
      edits while the old file remains unchanged. Reject existing destination.
      Test failure after temporary SaveAs2, destination race, and failure to
      reopen; manually recover any temp file before retrying.
- [ ] `WordInspectTableSnapshot`: record exact range, rows, columns,
      and SHA-256. Change cell text after inspection and verify destructive
      operations reject stale fingerprints.
- [ ] `WordDeleteTable`, `WordDeleteTableRow`, `WordDeleteTableColumn`:
      test declined consent, wrong hash, wrong range, merged cells, removing
      only the intended row/column/table, and no automatic save.
- [ ] `WordSplitTableCell`: split ordinary cell; verify the expected
      number of row cells afterward and inspect all text/formatting in Word.

No live acceptance evidence has yet been attached to these new tools.\n\n## Essential layout actions — manual checks\n\n- [ ] Insert a table at a specific offset between verified left/right text anchors; test an offset inside an existing table, stale table count and declined consent.\n- [ ] Set A4 and Letter sizes on two different sections, validate Word Page Setup and page count changes; reject stale expected size.\n- [ ] Insert a text box, verify visible text and actual position/dimensions; update text by verified shape name; check a non-text-box refusal.\n- [ ] Set one floating shape to square, top/bottom and in-front wrapping; verify unchanged unrelated shapes, stale anchor rejection and native UI.\n- [ ] No action should implicitly save the source DOCX; no GitHub Actions are used.

## Everyday Word functionality — mandatory real-Office checks

- [ ] WordRevisionSnapshot returns a stable hash for unchanged revision set;
      reject changed revision count, revised text, author/type, multi-story bulk decisions and a revision
      text exceeding 3000 chars. Test individual accept/reject and bulk
      accept/reject on disposable tracked-change files.
- [ ] WordClearDirectCharacterFormatting resets only the target character
      range and leaves its text unchanged. Inspect inherited style after.
- [ ] WordApplyCharacterStyle refuses non-character styles and stale text;
      verify an actual character style is shown in Word.
- [ ] WordSetParagraphBulletOrNumbering supports bullet/number/none; inspect
      neighboring list numbering and indentation. No global list edits.
- [ ] WordConvertEquationDisplay toggles linear and professional display
      and refuses a stale equation index or source text.
- [ ] WordInspectProofingErrors reads both spelling and grammar issues;
      WordSpellingSuggestions reflects installed dictionaries and does
      not silently replace text.
- [ ] WordSetInlinePictureCrop works per edge on embedded pictures;
      WordMoveFloatingShape repositions only a matching named shape.
      Create both a rectangle and ellipse, inspect RGB fill/line.
- [ ] WordListDocumentVariables, WordSetDocumentVariable and
      WordAddDocumentVariable preserve private values and only modify
      exactly allowlisted disposable documents.
- [ ] WordShowPrintPreview does not submit pages to a printer. Only with
      MSMCP_ENABLE_PRINTING=1 and deliberate approval, verify
      WordPrintOneCopy targets the exact expected active printer and is
      limited to one copy. Print submission is not proof of physical output.
- [ ] WordInsertTableCaption uses an existing localized Word caption
      label and creates a numbered caption attached to the intended table.
- [ ] WordExportXps creates a new .xps file without overwriting and
      without saving the original Word file; inspect XPS visually.
- [ ] WordDuplicateFormattedText copies bold, italic, font size and
      mixed spans between two separate offsets in one document; reject
      embedded fields, tables, pictures and paragraph boundaries.
- [ ] WordConvertTableToText and WordConvertTextToTable preserve
      expected cell contents with tab delimiters, refuse merged tables,
      reject stale snapshots, and do not auto-save.

None of these checks are marked as passed without real Windows Word results.

## Academic references, sorting and layout — manual acceptance (unverified)

- [ ] `WordInsertBookmarkCrossReference` inserts a live page/content reference
      only to an existing unchanged bookmark; reject stale insertion context
      and bookmarks deleted while native approval is pending.
- [ ] `WordListCrossReferenceTargets` returns the correct current 1-based
      Word heading/caption item indexes; test localized captions, page limits,
      and a document with no reference targets.
- [ ] `WordInsertCrossReferenceToTarget` inserts the intended heading page
      or caption number/text, not a different heading after an index shifts.
      Reject changed target text, changed title/index, and table anchors.
- [ ] `WordInsertTableOfFigures` uses the existing caption label,
      produces a real Word list with fields, and refuses mismatched original
      table-of-figures count.
- [ ] `WordMarkIndexEntry` creates one XE field on the precise source span;
      `WordInsertAlphabeticIndex` generates an index containing only
      the intended entries. Inspect page numbers and field refresh.
- [ ] `WordSortTableByColumn` sorts one rectangular table while retaining
      every complete row's text, protecting header when requested. Test
      duplicate sort keys, multilingual data, merged/nonrectangular tables,
      changed text hashes, and layout/formatting effects.
- [ ] `WordSetCustomStyleBase` changes only an allowed custom style,
      rejects built-in styles, incompatible base style types and inheritance
      cycles; inspect formatting changes throughout the document.
- [ ] `WordContinuePreviousList` joins an eligible list and rejects
      incompatible bullet/numbered templates or stale list text.
- [ ] `WordReplaceInlinePicture` rejects unallowlisted/non-image files,\n      linked/OLE shapes, stale range/dimensions/alt text and changed source\n      file hash. On approved replacement inspect image content, width, crop\n      and inline positioning. Declined consent must leave Word unchanged.\n- [ ] `WordConfigureSectionLineNumbering` tests active/inactive state,
      restart mode and count intervals on distinct sections.
- [ ] `WordReadabilityStatistics` returns native cached statistics or a
      clear unavailable response, without triggering correction or writing.
- [ ] Repeat all mutation cases with declined consent and document rename,
      protection and allowlist changes while permission dialog is displayed.
- [ ] In every case, confirm that the document is not automatically saved.

All cases remain UNVERIFIED until exercised in native desktop Word.

## Word styles, page borders, comparison and legacy forms

- [ ] `WordDeleteCustomStyle`: refuse built-in styles and changed counts;
      decline and verify nothing changed; approve deletion on disposable
      custom styles both in use and unused. Inspect any reformatting.
- [ ] `WordSetSectionColumnLayout`: use an actual multi-column section,
      verify spacing in points and vertical dividing lines, refuse stale
      expected spacing/column count and uneven columns.
- [ ] `WordSetSectionPageBorder`: set and remove top/bottom/left/right
      borders individually; confirm the three unselected sides remain
      unchanged and no document auto-save occurs.
- [ ] `WordCompareOpenDocuments`: test two different saved, open,
      allowlisted DOCX files, decline and approve comparison. Confirm a
      NEW unsaved result window containing tracked differences, while both
      originals remain unchanged on disk. Test an unallowlisted second
      document, unsaved changes in either document and index changes.
      Test accidental duplicates and error/timeout before retrying.
- [ ] `WordListLegacyFormFields`: verify field names/types and checkbox
      states in a disposable test document.
- [ ] `WordInsertLegacyCheckbox` and `WordInsertLegacyTextInput`:
      reject duplicate names, stale form-field counts, wrong body offsets,
      protected documents and declined consent. Confirm inserted field types.
- [ ] `WordSetLegacyCheckboxState`: flip a named checkbox and refuse
      a stale name, wrong type or stale previous checked state. Confirm no
      file is auto-saved.

These are unexecuted manual acceptance cases, not passed test results.

## Document diagnostics, local language tools and legacy text fields

- [ ] `WordInspectCompatibilityMode`: compare reported compatibility and
      save format to Word File > Info, across current and legacy DOCX fixtures.
- [ ] `WordInspectRangeProofingLanguage`: test a fixed English span, a
      Traditional Chinese span and a mixed-language span; reject stale offsets.
      Do not claim inferred language identification.
- [ ] `WordInspectPermissionStatus`: compare normal/protected/read-only
      fixtures. Verify absent IRM support returns unknown rather than false.
- [ ] `WordInspectPrivacyMetadata`: read an unset built-in property and
      known Author/Last Saved By fields without throwing. The values can
      contain private information; never print them to a public log.
- [ ] `WordThesaurusSuggestions`: test an installed proofing language and
      a missing dictionary. Word dictionary results must not change the file.
- [ ] `WordInspectLegacyTextInputOptions`: validate type, default, result,
      format and width against a disposable Word legacy form.
- [ ] `WordSetLegacyTextInputResult` and `WordSetLegacyTextInputDefault`:
      refuse stale old values, wrong field types, changed names, protected
      documents and cancelled approval. Compare actual result/default in Word.
- [ ] Confirm ordinary edit approval wording and explicit save consent
      wording accurately explain whether disk files may change.

None of these new tools is marked as passing until tested on desktop Word.

## List indentation, navigation and native equation editing

- [ ] WordInspectListLevelIndents returns the real paragraph list type, level, number and text position, before any modification.\n- [ ] WordSetListLevelIndents refuses changed list type, level or paragraph text, and rechecks template indent positions. Inspect all other paragraphs sharing the list template for unintended changes.
- [ ] WordSetNavigationPane reads actual Navigation pane visibility before and after toggling. Decline approval to confirm no UI state change.
- [ ] WordReplaceEquationExpression refuses stale range/text/count, modifies an existing OMath formula only with native approval, and reports partial failures rather than assuming rollback. Inspect the normalized equation, its display, and nearby content.
- [ ] No action automatically saves the underlying DOCX.

All new operations remain unverified until Windows Word acceptance.

## Advanced list templates and content controls — 25-tool batch

See [WORD_25_TOOL_BATCH.md](WORD_25_TOOL_BATCH.md) for all 25
individual MCP method names and a detailed manual acceptance matrix.

- [ ] Native Word COM exposes all 25 tools, with 233 total MCP definitions.
- [ ] A named 9-level list template is created only after exact count/name
      validation, and is applied only to the chosen paragraph.
- [ ] Six level property setters (number format/style, trailing character,
      starting number, tab position and alignment) re-read old state and
      verify the new state. A shared list template's unintended side effects
      are inspected in Word.
- [ ] Content control option operations compare the entire SHA-256 option
      snapshot before and after native confirmation, and inspect actual
      option order, display labels and stored values.
- [ ] Dropdown selection is manually checked in the Word UI; the API does not
      claim independently verified display text.
- [ ] Date content-control display/storage format and locale, appearance
      and color edits all require an exact ID, prior value and native approval.
- [ ] A control mapped to Custom XML is refused before mutation, regardless
      of the intended option/value change.
- [ ] `MSMCP_ENABLE_WRITES` unset/0 rejects all 21 mutation endpoints; no
      new method writes a source DOCX implicitly.
- [ ] No tooling or CI uses GitHub Actions.

The entire batch is source-present and remains UNVERIFIED on desktop Word.

## 22 native chart, comment, attached-template and Word view tools

See [WORD_22_TOOL_BATCH.md](WORD_22_TOOL_BATCH.md) for the 22 exact MCP
method names and per-feature acceptance cases.

- [ ] Expected MCP handshake count: 255 tools.
- [ ] 12 native chart methods: create inline/floating charts and inspect
      chart types/styles, titles, legends and plot orientation. Check
      embedded chart-workbook UI behavior.
- [ ] 4 comment thread methods: private author/text reads, current reply
      counts and scoped add-reply; test legacy Done flag in both old and
      redesigned comments experience.
- [ ] 3 template methods: read existing attachment and AutoText, attach
      an exactly allowed **local .dotx** with matching file hash. No dotm,
      macros, network paths or unapproved template files.
- [ ] 3 Word-window view methods: inspect and toggle bookmark indicators
      and hidden text; confirm the settings are window-specific.
- [ ] Reject denied native confirmation, stale target, protected document,
      removed write opt-in, changed template bytes and invalid chart types.
- [ ] No tool automatically saves or silently replaces original DOCX files.

All cases remain unverified until native desktop Word tests are recorded.

## Word document diagnostics and alternative text (7 new tools)

- [ ] WordAuditInlinePictureAltText: test missing versus populated alt text, paged images, and linked/unsupported shape types. A missing alt-text report is NOT a full accessibility check.
- [ ] WordSetInlinePictureAltText: test exact index/range/type/previous text; verify refusal after moving or replacing an image, and native decline leaves it unchanged.
- [ ] WordAuditFloatingShapeAltText: distinguish decorative drawings from meaningful figures, check page limits and shape anchors.
- [ ] WordSetFloatingShapeAltText: verify exact name, anchor and old text; reject stale targets and protected documents.
- [ ] WordInspectDocumentNormalStyle: verify localized Normal name and current font/size in Word. Inspection must not mutate the Normal style.
- [ ] WordInspectMailMergeConfiguration: inspect an unconnected document and a saved mail-merge main document; verify that no source connection or merge execution is initiated.
- [ ] WordInspectContentControlValidity: report lock and XML mapping states. Do not interpret the results as XML schema validation.
- [ ] All two new alt-text mutations require MSMCP_ENABLE_WRITES=1 and explicit native approval; no implicit disk save.

These remain unverified until actual Windows Word integration tests.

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
- [ ] Insert PAGE and NUMPAGES fields in primary/first/even headers and footers;
      refuse linked-to-previous sections and header/footer tables; verify values.
- [ ] Toggle first-page and odd/even modes on sections with populated variants;
      inspect whether content is hidden/revealed and whether links are preserved.
- [ ] Link and unlink individual header/footer variants; verify that linking
      can replace independent text with previous-section content.
- [ ] Safe field insertion must preserve anchor text and add exactly one
      allowlisted field at the requested before/after position.
- [ ] Safe field update must refuse the entire range if any field type is not
      allowlisted; verify partial failure reporting and no automatic save.
- [ ] Unlink a field with exact type/code/result/range; verify field count -1 and
      unchanged visible result; refuse while Track Changes is enabled.
- [ ] Document properties must tolerate unset/unavailable built-in properties;
      do not expose password values. Verify protection type mapping.
- [ ] WordFindText returns Word-native Range.Start and Range.End offsets; verify Unicode
      surrogate pairs and mixed Chinese/English text. Reject Word ^ escape sequences.
- [ ] All reference/footnote/endnote statistics and insertion operations pass
      with explicit old-count and document identity checks.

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
- [ ] Change the document path/name/permission while the Yes/No dialog is open;
      expect a scope_changed refusal before mutation.
- [ ] WordExportPdf never overwrites a file that appears between permission
      dialog and destination commit. Check temporary-file cleanup.
- [ ] Row/column append must refuse merged/nonrectangular tables, stale row or
      column counts, changed rangeStart, and document moves during confirmation.
- [ ] Table style change must reject non-table styles and track possible
      changes to cell formatting, page breaks and table widths.
- [ ] Inline image resize must reject unlocked aspect ratio or changed dimensions;
      compare observed widths/heights with floating-point tolerance.
- [ ] Floating-shape alternative text must reject a changed shape name or
      edited text while the native approval dialog is open.
- [ ] Custom paragraph style must reject built-in style mutation and duplicate
      names; inspect cascading formatting changes in all affected paragraphs.
- [ ] Rename a style in use and verify all paragraphs, TOC/outline references
      and style based-on relationships remain intact.
- [ ] Verify all three table AutoFit modes and resulting preferred width,
      column geometry, wrapping and pagination.
- [ ] Verify table row/column dimension changes do not silently mutate another
      table after a reorder; merged-cell tables must refuse dimension writes.
- [ ] Verify repeating header row on a multi-page table and verify it does not
      affect a different section or adjacent table.
- [ ] Verify tab-stop alignment and leader enums in Word's ruler and dialog.
      Duplicate positions and stale paragraph ranges must be rejected.
- [ ] Verify paragraph shading preserves text and unrelated borders/formatting.
- [ ] Verify cell shading does not alter cell text, borders, neighboring cells or
      the table's row/column geometry; reject merged cells where Word can't map
      the requested cell coordinates consistently.
- [ ] Verify border edge mapping (-1 top, -2 left, -3 bottom, -4 right) and
      ensure width/color remain unchanged when the line style changes.
- [ ] Verify paragraph border changes apply to only the target paragraph and
      do not leak into adjacent paragraphs or linked style definitions.
- [ ] For all ten advanced font operations, test consent decline, stale range,
      mixed-format expected sentinel, invalid values, read-back and Word Undo.
- [ ] Fourth batch list: verify old list type and correct WdListType values;
      bullets must not be restarted as numbered lists. Check collateral numbering changes.
- [ ] Fourth batch forms: ensure a collapsed insertion does not replace
      the anchor text. Check type constants 0/1/4/6, dropdown entries,
      control counts, document protection and approval rejection.
- [ ] Fourth batch review: inspect author privacy, avoid deleting replies,
      verify comment count falls by one and anchor text remains unchanged.
- [ ] For third batch, exercise five window display operations against
      multiple open Word windows, stale window handles and dismissed approvals.
- [ ] Verify paragraph reading direction and proofing language on Chinese,
      English, Arabic and mixed-format text without unexpectedly changing glyphs.
- [ ] Verify gutter reflows layout only in requested section; check mirrored margins.
- [ ] Verify Unicode insertion with one visible BMP scalar, a supplementary
      scalar, disallowed control/format/private-use characters and a stale anchor.
- [ ] Verify hyperlink removal preserves text, rejects mismatched addresses
      and reports any unavoidable formatting loss.
- [ ] For text operations, test consent decline, stale target/context, invalid
      offsets, final paragraph marker protection, Unicode boundaries, read-back,
      partial replace-all failure, and that no tool saves the original document.
- [ ] Confirm wildcard find and replace-all operate only on the main document
      story and report scan/result truncation instead of claiming full coverage.
- [ ] Confirm clipboard, global Undo and global Redo are not exposed.
- [ ] Verify Word's documented mutual-exclusion side effects for strike pairs,
      superscript/subscript and small-caps/all-caps.

### Tool-specific Word checks

| Tool | Specimen and additional expectation |
| --- | --- |
| WordReplaceTextSpan | Replace short plain span; do not overwrite final paragraph mark |
| WordFindTextWithWildcards | Test Word wildcard patterns, match-case and whole-word options; verify exact offsets, no wrapping and scan/result caps |
| WordReplaceAllOccurrences | Replace 1, 2 and 100 literal occurrences; reject 0/mismatched/>100 and >400k scan; test case variants, replacement containing the search string, decline and mid-run failure |
| WordInsertTextBefore | Insert plain text before an exact anchor; verify inserted and shifted anchor offsets |
| WordInsertTextAfter | Insert plain text after an exact anchor; verify inserted and unchanged anchor offsets |
| WordDeleteSelectedText | Delete exact plain range; reject paragraph/cell/final markers; verify surrounding context and document length |
| WordSelectCursorRange | Select exact text and collapsed cursor; verify Word selection changes without document text mutation |
| WordSplitParagraph | Split ordinary body paragraph at ASCII, CJK and supplementary Unicode boundaries; reject surrogate split, table paragraphs and numbered/bulleted lists |
| WordMergeParagraphs | Merge adjacent ordinary paragraphs; reject tables/lists/stale styles; verify first style retained and second style loss disclosed |
| WordInsertPageBreak | Insert at exact left/right context; verify Word page-break marker and no selected text replacement |
| WordInsertSectionBreak | Test nextPage/continuous/evenPage/oddPage before/after ordinary non-list paragraph; verify section count and WdSectionStart mapping; inspect headers/footers and pagination |
| WordSetFont | Bold, Italic, Underline, Size, Name, Color |
| WordSetRangeHighlightColor | Apply/remove WdColorIndex on an exact range; verify 0 clears highlight |
| WordSetFontStrikeThrough | Enable/disable single strike; enabling clears double strike |
| WordSetFontDoubleStrikeThrough | Enable/disable double strike; enabling clears single strike |
| WordSetFontSuperscript | Enable/disable superscript; enabling clears subscript |
| WordSetFontSubscript | Enable/disable subscript; enabling clears superscript |
| WordSetFontCharacterSpacing | Test negative, zero and positive point spacing; inspect wrapping and pagination |
| WordSetFontScaling | Test 1, 100 and 600 percent; reject outside 1–600 |
| WordSetFontSmallCaps | Enable/disable small caps; enabling clears all-caps |
| WordSetFontAllCaps | Enable/disable all-caps; enabling clears small-caps |
| WordSetEastAsianFont | Change NameFarEast with exact old font; verify CJK text and do not claim font installation |
| WordSetParagraphFormat | Alignment, indents, line spacing, keep-with-next |
| WordSetParagraphStyle | Use existing style, reject nonexistent name |
| WordSetTableCellText | Regular 3×3 table, check end-of-cell marker |
| WordSetPageDimension | Margins and paper dimensions in points |
| WordSetPageOrientation | Portrait / landscape in selected section |
| WordSetSectionVerticalAlignment | Top/center/justify/bottom; verify only the selected section changes |
| WordSetSectionStartMode | Change section 2+ start mode; verify new-page/continuous/even/odd behavior and reject section 1 |
| WordSetSectionColumnCount | Set 1–12 equal-width columns; inspect width, gutter, pagination and neighboring sections |
| WordSetTrackChanges | Toggle document-level revision tracking |
| WordAddBookmark | Unique name and expected range |
| WordAddComment | Correct anchor and author identity |
| WordDeleteComment | Delete one non-threaded comment only, with exact author/body/scope/count; reject replies and verify anchor text survives |
| WordInspectReviewerInfo | Read only bounded comment/revision author metadata (max 20 per page); verify privacy warning and no document changes |
| WordUpdateToc | Observe field and page number changes |
| WordInsertTableAtEnd | Creates one bounded table; count changes by exactly one |
| WordSetHeaderFooterText | Refuses linked-to-previous until manually unlinked |
| WordInsertPageNumberField | Append PAGE/NUMPAGES to unlinked header/footer; verify field count and rendered result |
| WordSetSectionHeaderFooterMode | Toggle first-page and odd/even modes; inspect variant content and page output |
| WordSetHeaderFooterLinkToPrevious | Link/unlink one variant; verify previous content preview and resulting section text |
| WordSetSimpleList | Bullet/number/none; inspect linked list side effects |
| WordAdjustListLevel | Indent/outdent exactly one level; reject level 1 outdent, level 9 indent and mismatched list type/text |
| WordRestartNumbering | Restart numbered list only (not bullets), using existing template; confirm old ListValue, list level and CanContinuePreviousList; inspect neighboring numbering |
| WordSetContentControlText | Unlocked rich/plain text only |
| WordInsertRichTextControl | Insert new rich-text control at collapsed anchor without replacing source text; count +1 |
| WordInsertPlainTextControl | Insert plain-text control at exact anchor; inspect placeholder and surrounding text |
| WordInsertDateControl | Insert date picker; confirm Type=6 and exact Title/Tag; inspect date placeholder |
| WordInsertDropdownControl | Insert dropdown with exactly two distinct options; inspect entries, Title/Tag and count |
| WordSetContentControlTitleTag | Update Title or Tag with exact control ID, type and original text; reject locked controls |
| WordSetContentControlLocks | Toggle LockContents or LockContentControl on same ID/type; check post-consent state and source text |
| WordSetInlineShapeAltText | Updates one image's alternative text |
| WordSetParagraphLanguage | Changes proofing language, not document content |
| WordSetZoom | Affects intended open window |
| WordSetViewPrintLayout | Switch to print layout Type=3; refuse stale window or old view type; verify window and read-back |
| WordSetViewOutline | Switch to outline Type=2; test Word returning wdMasterView=5 for non-master outlines |
| WordSetViewDraft | Switch to draft/normal Type=1; ensure document content unchanged |
| WordSetShowFormattingMarks | Toggle View.ShowAll with exact old state; verify only intended document window |
| WordSetShowFieldCodes | Toggle View.ShowFieldCodes with exact old state; verify existing field results remain intact |
| WordSetParagraphReadingDirection | Set RTL=0 and LTR=1 on a paragraph; verify alignment and text unchanged |
| WordSetRangeProofingLanguage | Set bounded language IDs on exact text; exercise mixed-format old state and unsupported language refusal |
| WordSetPageGutter | Change section gutter 0–144 pt; verify mirroring margins and repagination effects |
| WordInsertUnicodeSymbol | Insert visible BMP and supplementary symbols; reject surrogates/controls/invisible/private-use and table cells |
| WordRemoveHyperlink | Remove one exact link by index/range/address; verify link count -1 and display text preserved; inspect formatting |
| WordExportPdf | Exports through private temporary file; destination is atomically claimed without overwrite; test filename race and cleanup |
| WordInsertFootnote | Count increments, automatic reference marker; inspect paragraph, footnote area and style |
| WordInsertEndnote | Count increments, reference marker; inspect endnote placement |
| WordInsertHttpsHyperlink | Refuse non-HTTPS and credential-bearing URLs; preserve anchor text |
| WordDeleteBookmark | Deletes marker only, preserves surrounding text and coordinates |
| WordInsertTocAtStart | TOC count changes; check heading levels 1–3 and first-page reflow |
| WordStatistics | Compare Word native words/characters/pages/lines with Word UI and Far East text |
| WordReadDocumentProperties | Compare built-in property values to Word File > Info; handle unset properties without failing |
| WordReadDocumentProtection | Check no-protection, comments, forms, revisions, read-only, open-password and write-reserved states |
| WordInsertSafeField | Insert allowlisted PAGE/DATE/metadata fields before/after exact body anchor; reject unsafe field kinds |
| WordUpdateSafeFields | Update allowlisted PAGE/DATE/metadata fields; refuse external, DDE, database, INCLUDETEXT and merge fields |
| WordUnlinkField | Convert exact selected field to its current result; refuse when Track Changes is enabled |
| WordInspectTable | Read table index/range start/rows/columns/style for a rectangular and merged table |
| WordAppendTableRow | Append blank row; verify row count +1, no content changes, decline and stale-range rejection |
| WordAppendTableColumn | Append blank column; verify column count +1, no content changes, decline and stale-range rejection |
| WordSetTableStyle | Apply pre-existing table style; inspect changed formatting and table dimensions |
| WordInspectInlineShape | Read inline shape size, type and ratio lock |
| WordInspectFloatingShape | Read shape name, alt text and floating coordinates |
| WordSetFloatingShapeAltText | Verify correct shape name and old alt text; decline and approve |
| WordResizeInlineShapeWidth | Locked aspect ratio only; verify resulting width and proportion within tolerance |
| WordCreateParagraphStyle | Create new name once with expected Styles.Count; verify built-in false and count +1; reject duplicate |
| WordSetCustomParagraphStyleFont | Change Bold/Italic/Size/Name on custom paragraph style only; reject built-in and changed old value |
| WordRenameCustomParagraphStyle | Rename custom paragraph style; reject built-in style and a name collision introduced during confirmation |
| WordInspectTableRow | Inspect row range, height and repeat-header state |
| WordInspectTableColumn | Inspect first/last cell ranges and column width; merged cells must fail closed |
| WordSetTableRowHeight | Set row height with stable table/row ranges and read-back |
| WordSetTableColumnWidth | Set column width with stable first/last cell ranges and read-back |
| WordSetFirstRowRepeatHeader | Toggle first-row HeadingFormat after old-state and table-identity checks |
| WordListParagraphTabStops | Enumerate exact position/alignment/leader in points |
| WordAddParagraphTabStop | Add a single unique position with old count and exact paragraph-range checks |
| WordSetParagraphShadingColor | Change WdColor background, verify old and new values in Word UI |
| WordInspectTableCellFormatting | Verify cell visible text, table range, cell range and WdColor |
| WordSetTableCellShadingColor | Change only selected cell shading; reject changed table/cell range or text |
| WordSetTableCellBorderStyle | Change only selected top/left/bottom/right line style; preserve width/color |
| WordSetTableAutoFitBehavior | Exercise fixed/content/window modes and inspect width, wrapping and pagination |
| WordSetParagraphBorderLineStyle | Change selected paragraph edge style; preserve width/color |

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

## Final six-gap provider boundary and new-tool regression (not yet performed)

- [ ] Run `python tests/test_word_gap_contract.py` locally. It checks source presence and honest statuses, **not** real COM execution.
- [ ] For `WordImportMathMlFromClipboard`, set `MSMCP_ENABLE_CLIPBOARD_IO=1` only in a disposable test session. Reject DTD, malformed XML, unsafe URI attributes and missing target anchors. Decline one approval and verify clipboard/document unchanged. Import a simple mfrac equation, then verify actual editable native OMath, formatting, unchanged adjacent text, no file save and successful clipboard restoration.
- [ ] If MathML paste yields plain XML/text instead of an editable equation, mark it failed and stop: source presence does not guarantee the installed Word importer is supported.
- [ ] For `WordValidateContentControlValue`, verify required/blank, email, numeric, YYYY-MM-DD, dropdown choice, stale control ID, >100 entries refusal and no mutation. Test controls with mapped XML separately; this is not XSD validation.
- [ ] For `WordInspectDigitalSignatures`, use synthetic or test-only certificate metadata. Do not publish real signer names. For `WordSignWithCertificatePicker`, explicitly enable both signature and file I/O flags in a separate disposable session. Test cancellation, stale saved state, invalid certificate and signed-file trust. Never use production certificates.
- [ ] For `WordCheckGrammarText`, verify that only a Boolean result is returned, without inventing rewrite suggestions. Set the Word proofing language and dictionaries explicitly in acceptance records.
- [ ] For `WordOpenPictureCompressionDialog` and `WordOpenAccessibilityChecker`, verify correct UI invocation and native human choices; document whether UI is modal and causes COM timeouts. A dialog opening is **not** a programmatically verified compression or full accessibility result.
- [ ] For `WordInspectScreenReaderNavigation`, test heading level jumps, bookmarks, non-body story omissions and NVDA/Narrator behavior; do not claim HTML/ARIA landmark parity.
- [ ] Record the six still unimplemented full-semantic capabilities from `docs/WORD_BACKEND_LIMITS.md` in the release decision. Do not change their status to `code_present_unverified` merely because a partial tool exists.

## 313-tool scoped backend acceptance (source present, real tests pending)

These tools are source-implemented and have not been qualified by running this document.

- [ ] **Azure Translator:** with `MSMCP_ENABLE_TRANSLATION_NETWORK=0`, verify no request is possible. With a disposable selected phrase, explicit allowlist, test Azure credential, `MSMCP_ENABLE_TRANSLATION_NETWORK=1` and native Yes/No, decline once and verify no data was sent. Approve once and confirm correct language pair, exact phrase, response, no Word mutation, no secret exposure and usage quota handling.
- [ ] **Local LanguageTool:** verify `127.0.0.1:8081` is bound to the local host and has no proxy or public fallback; reject unapproved documents and stale range text, then test a grammatically incorrect synthetic sentence and verify offsets, alternatives, category and no Word changes.
- [ ] **JPEG compression:** with source and destination each individually allowlisted, test explicit deny, nonexistent/new path, existing destination rejection, read-only/saved state, signed DOCX rejection, ZIP-bomb caps, untouched original checksum, new valid DOCX and lower JPEG payload bytes. Visually compare all images, layout, metadata and page count in real Word. For a PNG-only DOCX expect zero JPEG modifications.
- [ ] **OOXML accessibility:** build a synthetic file with missing `wp:docPr/@descr`, empty hyperlinks, skipped Heading1→Heading3, tables missing first-row `w:tblHeader` and empty title; verify counts and bounded item output. A document with unsaved edits must be rejected. Compare with Word's actual Accessibility Checker; never call the subset report a complete pass.
- [ ] **Landmark outline:** inspect saved DOCX containing headers, footers, nested headings and tables. Confirm story-level ordering, 100-result cap, correct scope and no claim of NVDA/Narrator compatibility. Test with Windows Narrator/NVDA separately.
- [ ] **Recovery:** place a synthetic disposable ASD/WBK candidate on the exact recovery allowlist and a fresh target on BOTH file/new-file lists. Decline once. Preserve it, compare SHA-256, enforce no-overwrite and verify the candidate remains intact. Open approved candidate **read-only** in Word and assess actual recovered content. Failure to open does not mean an intact recovery; report it as such.

All provider credentials must remain in local secret stores or environment variables. Do not commit fixtures containing user documents, cloud key values, real signed content or local test evidence. No GitHub Actions are needed for Office desktop acceptance.
