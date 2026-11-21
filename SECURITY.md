# MSMCP security policy

**Current status: public-source v1 candidate; not yet validated with real Office on Windows.**
Do not use this software on confidential documents until you have evaluated it
in your own environment.

## Trust boundaries

MSMCP is a locally launched **stdio** server and is designed for interactive
Windows desktop Office. Its MCP host and locally running Office applications
are part of the trusted environment.

- **Default deny:** MSMCP_ALLOWED_FILES must name each saved local file explicitly.
  No wildcard, folder-level or remote URL access is supported.
- Listing and document reads both re-check the allowed path.
- **Writes disabled:** MSMCP_ENABLE_WRITES must be exactly 1 to expose a
  successful write operation. Even then, writing requires a **local native Windows
  confirmation dialog** with "No" as the default response.
- Write tools compare expected content to the current Office object immediately
  before modification. A mismatch fails closed.
- Word edits target paragraph text without its paragraph delimiter; PPT edits
  target one shape; Excel edits target one cell.
- The original OfficeUndoLastEdit supports only the most recent edit made through
  the original Office edit tools. New Word operations use native Word UI Undo;
  there is **no reliable MSMCP-wide undo stack**.
- Ordinary edit tools do **not** save. The separate WordSaveDocument tool can
  Save an already-open, allowlisted .docx only with MSMCP_ENABLE_FILE_IO=1,
  MSMCP_ENABLE_WRITES=1 and native local approval; the source disk file cannot be overwritten by the Save As workflow.
  WordSaveAsNewDocx writes to a temporary file and moves it into an unused
  allowed destination; the active Word document may change identity, so
  partial failures must be manually reconciled before retrying.\n- WordCreateDocument creates a *new* file only after exact MSMCP_ALLOWED_NEW_FILES\n  approval and no-overwrite publication. WordCopySavedDocument copies only\n  already saved disk bytes, not unsaved document edits. Creation uses a\n  temporary Word SaveAs2 and then a no-overwrite file move. Test for partial\n  failure before relying on these operations.
- WordInsertInlinePicture embeds explicitly allowlisted local images only
  (MSMCP_ALLOWED_ASSETS); never pass sensitive files while testing.
- Logs are sent to stderr, not MCP stdio stdout. No intentional logging of
  document contents.
- Word PDF export writes only a new file inside an explicitly configured
  MSMCP_EXPORT_DIRECTORY; it refuses existing files and does not Save/SaveAs
  the original Word document. Output is not automatically scanned for private
  comments or tracked-change information; inspect PDFs before sharing.
- All new Word editing operations are restricted to saved local .docx files.
  Macro-enabled .docm and legacy .doc write operations are refused by this backend.
- Newly added Word COM operations are not yet verified with a real Windows Word installation.\n- WordPrintOneCopy requires an additional MSMCP_ENABLE_PRINTING=1 opt-in. It\n  requires a native confirmation and matching printer name. A successful COM\n  return means submitted, not a verified physical print.\n- WordExportXps refuses an existing output, remote paths and symlink export\n  folder; like PDF export, it does not automatically save the original DOCX.\n- WordCompareOpenDocuments requires two saved, separately allowlisted open\n  DOCX files and creates an unsaved comparison window; it never uses the\n  originals as the tracked-difference destination. The result is not\n  automatically accessible through the saved-document allowlist.\n- WordDeleteCustomStyle may cause widespread text reformatting; only a\n  non-built-in style with a matching count is eligible, and confirmation\n  is required.\n- Native chart insertion can activate an embedded Office workbook; chart\n  data/workbook editing is not implemented by this batch and the output\n  must be inspected before use.\n- Threaded comment text/author information is private. Done is version-\n  sensitive in redesigned Word comments; it does not certify visible resolution.\n- Template attachment permits only local macro-free .dotx paths in an\n  exact MSMCP_ALLOWED_TEMPLATES allowlist. It rechecks SHA-256 and rejects\n  network, symlink and macro-enabled template files.\n- Advanced document list templates are shared Word structures; a single\n  level change can affect multiple paragraphs. Each write requires native\n  user consent and exact old value checks; no operation edits list galleries.\n- Dropdown/combo changes use a complete bounded SHA-256 option snapshot\n  and revalidate after consent. XML-mapped content controls are rejected\n  to avoid unintended custom-XML updates, and dropdown selection returns\n  invoked_unverified instead of claiming confirmed displayed text.\n- WordInspectPrivacyMetadata may reveal author/last-editor and custom document\n  descriptors; use exact document read allowlists and do not publish results.\n- WordInspectPermissionStatus does not enumerate IRM user identities or\n  grant permissions. An unavailable IRM provider reports an unknown state.\n- WordSetLegacyTextInputResult/Default require native consent and do not\n  bypass protected documents.\n- Native approval text distinguishes ordinary edits from explicit disk\n  writes; never infer that an approved Save/Save As leaves disk unchanged.\n- Legacy form-field insertion and checkbox changes require local write\n  permission and do not bypass Word protection or enable macros.\n- WordReplaceInlinePicture replaces a snapshot-verified embedded picture only\n  using exact MSMCP_ALLOWED_ASSETS paths and a matching source image hash;\n  any partial failure needs manual review before further edits.\n- WordDuplicateFormattedText copies formatting inside the *same* document;\n  the system clipboard is never accessed.\n- Review accept/reject operations can be destructive and require full bounded\n  revision snapshots and local confirmation; never use them on important\n  documents without verified backup copies.
- No public network listener; stdio only.
- No GitHub Actions or hosted Actions-based CI.

## Residual risks

- The MCP client receives requested content and may send it to an external AI
  service. Allowlisting is not data loss prevention.
- A sufficiently privileged program can manipulate the local Windows desktop,
  including the confirmation prompt. The prompt is a user-consent safeguard,
  not an anti-malware boundary.
- Office COM access may cause Office background actions. An application can
  recalculate, trigger prompts, or process document-side features.
- Office COM calls cannot be forcibly interrupted safely. A request timeout
  does not prove that a mutation failed. Inspect the document before retrying.
- The allowlist compares normalized path strings, not a volume/file identity.
  NTFS junctions/reparse points and filesystem races are **not** defended
  against as a hostile security boundary.
- Restarting a numbered list and changing its nesting level can renumber
  neighboring paragraphs. Native confirmation and expected-level checks are
  safeguards, not a guarantee of isolated formatting changes.
- Word form controls may introduce placeholders and affect pagination or nearby
  layout. Locking controls may affect later manual edits.
- Reviewer names, initials and review dates are personal metadata: only read
  from allowlisted documents and do not disclose without authorization.
- Comment deletion is restricted to unthreaded comments; comments containing
  replies are refused. The Word COM method can be irreversible after save.
- Table row/column insertion and applying styles can change adjacent table
  formatting or page layout; only uniform tables are accepted for appends.
  Merge/split/delete operations are not yet provided in the Word extension.
- Shape resize can reflow pagination, and shape indexes are not stable
  identifiers across document edits.
- Word paragraph replacement and PowerPoint shape replacement may lose
  inline text formatting. Excel formulas can coerce or reformat values.
- Undo is not durable. Power loss, app crash or an Office restart removes the
  in-memory undo state, and a best-effort rollback may fail.
- Unsaved files and cloud URLs are intentionally outside this v1 backend.
- There is no guarantee that the first matching Office ROT instance is the
  intended one if multiple Office instances are running. Full name and exact
  path are checked before all edits.

## Local verification

Run scripts/verify.ps1 on your Windows machine and manually execute
docs/LOCAL_ACCEPTANCE.md. Only publish a stable release after the
docs/RELEASE_CHECKLIST.md gates are satisfied.

Do not upload real personal files as bug reports or tests.

## Reporting a vulnerability

Report it privately via GitHub's private vulnerability reporting mechanism if
enabled on the repository. If unavailable, request a private communication
channel in a public issue **without disclosing exploit details or secrets**.

## Completion-batch file and execution boundaries

- `MSMCP_ENABLE_UNDO_REDO`, `MSMCP_ENABLE_CHART_DATA`, `MSMCP_ENABLE_MAIL_MERGE`, `MSMCP_ENABLE_PROTECTION`, `MSMCP_ENABLE_CUSTOM_XML`, and `MSMCP_ENABLE_BUILDING_BLOCKS` are separately default-deny. CI clears these flags.
- Passwords for Word protection are entered in a masked Windows dialog and never transmitted through MCP tool parameters. They must not be logged.
- Only local CSV merge output to a new document is attempted; no printing or outgoing email.
- SmartArt, chart data, SVG icons, theme files, XML parts and watermark shape operations must be visually accepted in native Windows Word before release.
