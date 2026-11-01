# Changelog

## [Unreleased] — v1.0 release candidate source

- Implemented MCP stdio server for desktop Word, Excel and PowerPoint.
- Added default-deny exact local-file allowlist for document reading.
- Added optional locally approved edits to one Excel cell, one Word paragraph,
  or one PowerPoint text shape, with expected-content conflict detection.
- Added single-step, in-memory undo when target content still matches.
- Added explicit Windows UI approval with default **No** for edits and undo.
- Prevented automatic Save/SaveAs, VBA execution, app startup and shell execution.
- Added local PowerShell build/verification and protocol smoke tests.
- Added public-source security and scope documentation.
- Kept GitHub Actions forbidden, with zero workflow files.

**Not yet accepted for stable 1.0**: Windows compilation, Microsoft Office
integration tests and local approval UX remain unverified. Do not treat the
repository as a supported binary release until these gates pass.
