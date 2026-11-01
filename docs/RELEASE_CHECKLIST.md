# MSMCP release gate (manual; NO GitHub Actions)

## Privacy / public-readiness checklist

- [x] Default-deny access to document content.
- [x] Edit features require MSMCP_ENABLE_WRITES=1 AND a local Windows Yes/No prompt.
- [x] No automatic Save, SaveAs, VBA, arbitrary command execution or cloud endpoint.
- [ ] Validate WordSaveDocument and WordOpenDocument / WordCreateDocument / WordCloseSavedDocument / WordCopySavedDocument / WordSaveAsNewDocx in real Word, including failure, cancellation and file-race behavior.\n- [ ] Test WordInspectTableSnapshot / delete row, column, table / split cell with synthetic tables and verify data preservation boundaries.\n- [ ] Test WordInsertTableAtPosition, WordSetPaperSizePreset, WordInsertTextBox, WordSetTextBoxText and WordSetFloatingShapeWrap in real Word; inspect layout, page reflow, and Undo.\n- [ ] Verify all revision accept/reject paths and no truncated review snapshots; test large/multi-story revisions and partial failures.\n- [ ] Test basic formatting, Word proofing result reads, document variables, table captions and Word drawing crop/move/fill.\n- [ ] Test native print preview, physical print opt-in and actual printer selection with one disposable page (only if intentionally authorized).\n- [ ] Test XPS no-overwrite export, same-document formatted-copy and two directions of table/text conversion.\n- [ ] Test style deletion, existing-column spacing, page border sides, two-document native comparison and legacy checkbox/text form fields with real Word.\n- [ ] Test Word compatibility info, assigned proofing-language IDs, IRM uncertainty, built-in privacy metadata, local thesaurus and legacy form default/result editing.\n- [ ] Verify the native approval wording is truthful for both ordinary edits and explicit Save/Save As operations.\n- [ ] Test WordSetListLevelIndents on shared template lists; WordSetNavigationPane in active window; WordReplaceEquationExpression with real OMath and failure handling.\n- [ ] Test all 25 methods in docs/WORD_25_TOOL_BATCH.md against real Word: native list-template changes (including shared-level effects) and dropdown/date controls (including XML-linked refusal and stale option hashes).\n- [ ] Test all 22 native charts/comment threads/attached templates/window view operations in docs/WORD_22_TOOL_BATCH.md on Windows Word; verify embedded chart editor behavior, redesigned comments, DOTX allowlist, and cancellation.
- [x] No sample personal documents, environment files, secrets or credentials added.
- [x] MIT LICENSE added.
- [x] Security disclosure guidance and installation instructions documented.
- [x] GitHub Actions workflows forbidden, none added.
- [ ] Confirm entire Git **history** contains no secrets/personal files before public visibility.
- [ ] Disable GitHub Actions at repository Settings → Actions → General.

## Word feature expansion gate

- [ ] Execute docs/WORD_LOCAL_ACCEPTANCE.md with actual desktop Word.
- [ ] Review docs/WORD_CAPABILITY_MATRIX.csv and link test evidence to each verified capability.
- [ ] Resolve the 36 not_implemented Word items or explicitly narrow the announced
      v1.0 scope. Do not advertise complete Word parity.
- [ ] Inspect export PDF privacy, graphics, tracked changes and rich-text preservation.
- [ ] No GitHub Actions used.

## Release-quality criteria

- [ ] Execute scripts/verify.ps1 successfully on Windows with .NET 10 SDK.
- [ ] Confirm MCP initialize/tools/list/tools/call works in the intended clients.
- [ ] Validate allowlist and blocked-document cases with saved local fixtures.
- [ ] Perform approved and declined write UX for Excel, Word and PowerPoint.
- [ ] Validate stale-data rejection and in-memory undo for all three apps.
- [ ] Verify Word inline formatting and PPT text formatting consequences.
- [ ] Validate Excel formula, numeric, text-leading-zero and blank-cell behavior.
- [ ] Test Office modal dialogs, slow COM calls, application restarts and multiple instances.
- [ ] Perform manual source review and inspect the local build output.
- [ ] Stable v1.0.0 tag and binary distribution only after gates pass.
- [ ] Source RC may be merged to main with an explicit unverified status; do not call that a stable release.

Source can be made public as a **release candidate** for code review after
privacy checks. This is distinct from claiming that a production-quality
v1.0.0 binary has shipped.

## No hosted CI policy

Do not create .github/workflows. Do not invoke GitHub Actions through the web,
API, commit status checks, or repository automation. Build and test only locally.
