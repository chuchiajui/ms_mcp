# MSMCP release gate (local-first; one manual Windows build exception)

## Privacy / public-readiness checklist

- [x] Default-deny access to document content.
- [x] Edit features require MSMCP_ENABLE_WRITES=1 AND a local Windows Yes/No prompt.
- [x] No automatic Save, SaveAs, VBA, arbitrary command execution or cloud endpoint.
- [ ] Validate WordSaveDocument and WordOpenDocument / WordCreateDocument / WordCloseSavedDocument / WordCopySavedDocument / WordSaveAsNewDocx in real Word, including failure, cancellation and file-race behavior.
- [ ] Test WordInspectTableSnapshot / delete row, column, table / split cell with synthetic tables and verify data preservation boundaries.
- [ ] Test WordInsertTableAtPosition, WordSetPaperSizePreset, WordInsertTextBox, WordSetTextBoxText and WordSetFloatingShapeWrap in real Word; inspect layout, page reflow, and Undo.
- [ ] Verify all revision accept/reject paths and no truncated review snapshots; test large/multi-story revisions and partial failures.
- [ ] Test basic formatting, Word proofing result reads, document variables, table captions and Word drawing crop/move/fill.
- [ ] Test native print preview, physical print opt-in and actual printer selection with one disposable page (only if intentionally authorized).
- [ ] Test XPS no-overwrite export, same-document formatted-copy and two directions of table/text conversion.
- [ ] Test style deletion, existing-column spacing, page border sides, two-document native comparison and legacy checkbox/text form fields with real Word.
- [ ] Test Word compatibility info, assigned proofing-language IDs, IRM uncertainty, built-in privacy metadata, local thesaurus and legacy form default/result editing.
- [ ] Verify the native approval wording is truthful for both ordinary edits and explicit Save/Save As operations.
- [ ] Test WordSetListLevelIndents on shared template lists; WordSetNavigationPane in active window; WordReplaceEquationExpression with real OMath and failure handling.
- [ ] Test all 25 methods in docs/WORD_25_TOOL_BATCH.md against real Word: native list-template changes (including shared-level effects) and dropdown/date controls (including XML-linked refusal and stale option hashes).
- [ ] Test all 22 native charts/comment threads/attached templates/window view operations in docs/WORD_22_TOOL_BATCH.md on Windows Word; verify embedded chart editor behavior, redesigned comments, DOTX allowlist, and cancellation.
- [x] No sample personal documents, environment files, secrets or credentials added.
- [x] MIT LICENSE added.
- [x] Security disclosure guidance and installation instructions documented.
- [x] GitHub Actions workflows forbidden; the previously added PR workflow was deleted.
- [ ] Confirm entire Git **history** contains no secrets/personal files before public visibility.
- [x] Remove the prohibited GitHub Actions workflow from the Word development branch.

## Word feature expansion gate

- [ ] Execute docs/WORD_LOCAL_ACCEPTANCE.md with actual desktop Word.
- [ ] Review docs/WORD_CAPABILITY_MATRIX.csv and link test evidence to each verified capability.
- [ ] Resolve six scoped-provider gaps (native parity) or explicitly narrow the announced
      v1.0 scope. Do not advertise complete Word parity.
- [ ] Inspect export PDF privacy, graphics, tracked changes and rich-text preservation.
- [ ] Ensure every branch and the intended release history contains no prohibited `.github/workflows` files.

## Word 313-method qualification exam

- [ ] Run `npm run test:source` including the Word exam harness and fixture tests.
- [ ] Generate the full live Word inventory with `python scripts/word_exam.py inventory --require-count 313`.
- [ ] Generate synthetic exam fixtures and verify OOXML/ZIP can open in desktop Word.
- [ ] Prepare additional real Word fixtures (SmartArt, chart workbooks, comments, signatures, templates, protected files) without using private data.
- [ ] Create one run with `word_exam.py init`, then exercise every listed method with positive, negative, before and after evidence.
- [ ] Earn PASS 90+ for every tool; independently mark seven release gates with evidence and real examiner identity.
- [ ] Record zero unmapped catalog rows **and separately resolve native-parity/limited-scope gaps** before claiming complete Word parity.
- [ ] Confirm `word_exam.py report --require-qualified` exits 0 before a full-feature v1.0 claim.
- [ ] Keep evidence in ignored `.word-exam/`, never publish local document contents or passwords.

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

## Local-only verification policy

**Do not create any additional or recurring GitHub Actions workflows** for MSMCP. The separate main-branch workflow is authorized for one manual build and protocol check only; remove it after use. All interactive Word COM acceptance must run on a local Windows workstation with evidence preserved locally. Build or MCP handshake alone cannot certify Word functionality.
