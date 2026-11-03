# MSMCP — Windows/Word midday hands-on checklist

**Release state:** development PR #4, not merged; 313 Word MCP methods and 280 curated Word capabilities, of which 280 have source-only mappings and six have reduced scope and need independent provider/Word testing. No desktop Word test has been recorded as PASS merely by generating this checklist. **One manual Windows build on main was expressly authorized; no recurring or additional GitHub Actions are permitted.**

## 1. Update the local checkout safely

Use your existing clone of chuchiajui/ms_mcp. Check for any local edits before changing branch or pulling:

    git status --short
    git branch --show-current

Fetch origin/feat/word-full-capability-foundation and update that branch with a fast-forward only. Never use git reset --hard, force-push, rebase away local changes, or create a GitHub Actions workflow for this test.

## 2. Run one local preflight

From the repository root in Windows PowerShell with .NET 10 SDK, Node.js 22+ and Python 3 installed:

    powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\scripts\word-midday-preflight.ps1

This performs npm test (Release build with warnings-as-errors, policy and scope tests, source audits, fixture tests and MCP protocol smoke test), generates a 313-tool inventory and synthetic fixtures, and initializes an evidence ledger in .word-exam/runs/qualification-001. The script leaves all dangerous MSMCP write / file I/O flags **disabled**. It does not open Word or claim to pass the exam.

If a command fails, stop there and preserve the complete terminal error output. Do not continue to Word COM testing with a failing build.

## 3. Open only synthetic files in Microsoft Word

Open disposable copies from .word-exam/fixtures, especially research_report.docx, forms.docx, tables.docx, review_A.docx, and review_B.docx. The generated research document has 50 synthetic sections and forced page breaks; actual rendered pagination must be inspected in Word.

In the MCP server's own local environment, set MSMCP_ALLOWED_FILES to explicit full paths for only the chosen disposable documents, following the README. Use a separate local session for experiments; enable MSMCP_ENABLE_WRITES=1 **only** when intentionally testing mutations. Keep MSMCP_ENABLE_FILE_IO off until explicitly testing a Save/Save As operation. Decline one native approval prompt and confirm the file remains unchanged. There must be **no** implicit save.

## 4. Priority interactive checks

1. **Read and policy boundary:** list/read only allowlisted already-open documents; reject a non-allowlisted document and a stale document name.
2. **Consent and edits:** edit one disposable paragraph; decline once; approve once; confirm expected-state conflicts are rejected and no write is auto-saved.
3. **Bibliography regression:** WordListBibliographySources must show only the current document's sources, never global master sources. Use WordAddBibliographyBookSource with a unique tag on a disposable .docx; verify a real native source appears, duplicates/stale counts fail, cancellation makes no change, and WordInsertExistingBibliographyCitation resolves the current-document source.
4. **Tables / forms:** read cells and table layout, then perform one consented table mutation in a throwaway copy; confirm content controls / dropdown choices and stale hashes.
5. **Layout / graphics / review:** spot-check a real native chart, equation, a tracked change and a comment thread. Create complex Office-native fixtures manually where the Python fixture generator cannot.
6. **Files and privacy:** specifically authorize one explicit save only after verifying unsaved modifications. Reject mismatched paths, protected/readonly documents and attempts to read external sources. Do not physically print, sign, send mail or access real files during preflight.

For every tool, collect four evidence artifacts: positive, negative, before and after; include actual Word observations and document integrity checks. Use docs/WORD_LOCAL_ACCEPTANCE.md and docs/WORD_FULL_EXAM.md for the full verification protocol.

## 5. View real results

    python scripts/word_exam.py report --run-dir .word-exam/runs/qualification-001

The report is **not** a PASS until actual evidence is recorded for all 313 methods and all seven release gates, and the six scoped feature gaps have been resolved or explicitly excluded under a versioned scope contract. A successful build or static audit alone must never be called a stable v1.0 release.

**Do not commit .word-exam, real documents, certificates, passwords, private paths or exam evidence.** Keep the branch Draft until the relevant checks pass.
