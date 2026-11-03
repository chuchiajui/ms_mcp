# MSMCP roadmap

## v1.0 — local desktop MCP source release candidate

| Item | Status |
| --- | --- |
| .NET 10 MCP stdio server | Implemented; local compile pending |
| Word / Excel / PowerPoint running app detection | Implemented; real Office validation pending |
| List only allowed saved local files | Implemented; real Office validation pending |
| Read a bounded Office document preview | Implemented; real Office validation pending |
| Exact file allowlist (fail closed) | Implemented; test execution pending |
| Excel compare-and-set single cell/formula | Implemented; Office validation pending |
| Word replace one paragraph | Implemented; style/paragraph validation pending |
| PowerPoint replace one text shape | Implemented; style validation pending |
| Windows local approval with default No | Implemented; UX validation pending |
| Single edit rollback, conflict-detecting | Implemented; failure-case tests pending |
| No automatic Save/SaveAs | Implemented |
| Local PowerShell + Python protocol test | Implemented; execution pending |
| Open-source README, MIT license, security policy | Implemented |
| GitHub Actions workflows | **No recurring CI. One manually authorized, single-run Windows build exception on main only** |
| Stable v1.0 tag/public binary release | **Blocked on real Windows acceptance** |

This first public-source candidate is not a guaranteed supported production
release and not a feature-complete cross-Office orchestration engine.

## Word coverage expansion (in separate development PR)

- 280 atomic Word capability records across 16 categories.
- 274/280 curated Word capabilities have source-only mappings; **none verified on real Word yet**.
- 6 curated capabilities remain not implemented; do not claim full Word parity.
- 306 Word-specific MCP tool definitions exist, beyond 7 baseline Office tools; compile and live acceptance still pending.
- Run scripts/word-midday-preflight.ps1 locally and follow docs/WORD_MIDDAY_CHECKLIST.md.
- Dedicated local Word acceptance protocol and source-level catalog audit.
- Existing non-Word Office functionality remains unchanged.

## v1.x — after Windows acceptance

- Add explicit file identity checks stronger than path comparison.
- Improve Excel formula/value typing and preview precision.
- Preserve Word and PowerPoint rich text formatting where possible.
- Add robust read pagination, document-specific conflict tokens and audit log.
- Add recovery journal, durable rollback proposals and more extensive offline tests.
- Test multi-instance COM behavior and modal dialogs.
- Publish repeatable local binaries after safety review.

## Future

- Transaction-aware cross-document operation plans with compensating actions.
- Optional Office.js backend for macOS/web, separate from Windows COM.
- Optional Microsoft Graph/OneDrive cloud integration with explicit OAuth scopes.
- Additional apps only if tested and supportable.

## Non-negotiable

**No recurring GitHub Actions.** The user explicitly authorized one manual Windows build on main; do not create other `.github/workflows` files or use hosted CI/release automation after that single run. Missing GitHub checks must not be treated as a blocker.
Use only local/manual verification.

See docs/RELEASE_CHECKLIST.md for authoritative acceptance gates.
