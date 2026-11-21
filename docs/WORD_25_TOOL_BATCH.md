# Word batch: 25 distinct MCP tools — source-only

Branch: `feat/word-full-capability-foundation`; PR #4 remains Draft. GitHub
Actions are prohibited. These are **actual public `[McpServerTool]`
method definitions**, not 25 catalog rows or aliases. No new method is
considered verified on Windows Word until manual acceptance.

## Methods

| # | MCP tool method | Scope | Status |
|---:|---|---|---|
| 1 | `WordInspectDocumentListTemplates` | List native document-owned templates and their names/outline flags | source-only; real Word pending |
| 2 | `WordInspectDocumentListLevel` | Inspect one list level's numbering and indentation properties | source-only; real Word pending |
| 3 | `WordCreateOutlineListTemplate` | Create a named nine-level list template; reject duplicates and changed count | source-only; real Word pending |
| 4 | `WordApplyDocumentListTemplate` | Apply an existing document-owned template to one verified paragraph | source-only; real Word pending |
| 5 | `WordSetListLevelNumberFormat` | Change a shared list level's numeric/bullet display format | source-only; real Word pending |
| 6 | `WordSetListLevelNumberStyle` | Change a level's native Word number style enum | source-only; real Word pending |
| 7 | `WordSetListLevelTrailingCharacter` | Change trailing tab/space/nothing after numbering | source-only; real Word pending |
| 8 | `WordSetListLevelStartAt` | Change the level's starting numeral | source-only; real Word pending |
| 9 | `WordSetListLevelTabPosition` | Change the shared list-level tab stop position | source-only; real Word pending |
| 10 | `WordSetListLevelNumberAlignment` | Change left/center/right alignment of the level's number | source-only; real Word pending |
| 11 | `WordInspectContentControlOptions` | Read all dropdown choices and a full SHA-256 snapshot | source-only; real Word pending |
| 12 | `WordAddContentControlOption` | Append a unique label/value option | source-only; real Word pending |
| 13 | `WordRenameContentControlOption` | Rename one option without changing its stored value | source-only; real Word pending |
| 14 | `WordSetContentControlOptionValue` | Change an option's underlying stored value | source-only; real Word pending |
| 15 | `WordDeleteContentControlOption` | Delete one option; refuse deleting last option | source-only; real Word pending |
| 16 | `WordClearContentControlOptions` | Remove all options with explicit confirmation | source-only; real Word pending |
| 17 | `WordSelectContentControlOption` | Select an option; result is unverified pending visual review | source-only; real Word pending |
| 18 | `WordMoveContentControlOptionUp` | Move a choice up by one position | source-only; real Word pending |
| 19 | `WordMoveContentControlOptionDown` | Move a choice down by one position | source-only; real Word pending |
| 20 | `WordInspectAdvancedControlSettings` | Inspect ID/type/display/color/date settings and XML mapping status | source-only; real Word pending |
| 21 | `WordSetContentControlAppearance` | Change control appearance | source-only; real Word pending |
| 22 | `WordSetContentControlColor` | Change control border/accent color (WdColor) | source-only; real Word pending |
| 23 | `WordSetDateControlDisplayFormat` | Change a date picker display format | source-only; real Word pending |
| 24 | `WordSetDateControlStorageFormat` | Change a date picker XML date storage format | source-only; real Word pending |
| 25 | `WordSetDateControlLocale` | Change a date picker display locale ID | source-only; real Word pending |

## Windows/Word acceptance protocol

Use disposable, saved DOCX files in the exact `MSMCP_ALLOWED_FILES` allowlist.
First run `npm test` with all write opt-ins removed. Check the MCP handshake
count (**233**) and the default-deny requests. Then, if explicitly testing
writes, set `MSMCP_ENABLE_WRITES=1` locally and accept only chosen native
Windows confirmation dialogs. These new tools do NOT require or grant
additional file-creation permission and do not auto-save.

### Outline list templates

1. Inspect templates and level 1–9 properties in a disposable document with
   an existing multi-level heading/list. Record all shared uses of one level.
2. Decline `WordCreateOutlineListTemplate`: confirm no new template. Approve:
   confirm name uniqueness and a new native document-owned template.
3. Reject stale template count and existing name. Apply the new template
   only to the specified paragraph. Verify other paragraphs do not change
   unexpectedly, or record that Word intentionally shares a template.
4. On a test template, set number format, style, trailing character, starting
   numeral, tab position and alignment. Verify each old value gate before
   writing and read back with `WordInspectDocumentListLevel`.
5. Test a bullet list (one-character bullet format required), a nine-level
   outline and a paragraph with an unsupported list type; expect clean refusal.
6. On declined native confirmation, document state and disk bytes must remain
   unchanged. After accepted edits, disk DOCX remains unsaved until explicitly
   saved by the user.

### Modern content controls

1. Create a Word dropdown and combo control with at least three options.
   Inspect complete labels, values and SHA-256. Validate the displayed ID
   matches the Word control actually selected.
2. Add/rename/change value/delete/clear options; move up/down; select a
   specific entry. Verify *actual* changed list membership/order, not just
   `Count`. Selection status is `invoked_unverified` until inspected in Word.
3. Change an option after taking the snapshot but before approving a second
   operation; it must reject the stale SHA-256. Test changed control ID,
   locked controls, duplicate labels, 100+ options, long Unicode values and
   empty option sets. Inspect the file before and after consent.
4. Bind a dropdown to custom XML and verify editing is denied with
   `mapped_xml_unsupported`, without altering the XML data store.
5. Inspect a date picker, then set date display format, date storage format
   and locale. Verify all old-value checks and Word's actual UI behavior.
6. Update appearance and control color on a disposable text/date control;
   verify the expected old setting, native approval and read-back. Locked or
   XML-mapped controls must refuse writes.
7. Never conclude a successful MCP response means the resulting DOCX has
   been visually accepted. Compare the document in real Word and confirm no
   automatic Save or SaveAs occurred.

## Known limitations

- Word-specific COM automation, per-version enum behavior and rendering are
  untested here. `code_present_unverified` does not imply release-ready.
- The Word capability matrix has **280 category entries**, but several
  tool methods can correspond to one catalog entry. The method count and
  matrix count must be reported separately.
- The remaining unmapped capabilities include chart/SmartArt editing,
  mail merge, protected-document editing, template automation and external
  service features. This batch does not invent support for those tasks.
