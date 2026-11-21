# Changelog

## [Unreleased] — Word capability foundation

- Added 280-row, 16-domain Word capability coverage matrix with official source references.
- Added built-in document property and protection/write-state read tools.
- Added 125 source-only Word tools for structured document inspection and consent-gated edits.
- Added fourth 10-tool batch: list level/restart, four content-control types,
  content-control metadata/locks, reviewer metadata and controlled comment delete.
  Threaded comments with replies are explicitly rejected.
- Added ten window/view, reading order, proofing language, binding gutter,
  Unicode symbol and hyperlink-removal tools with explicit consent and read-back.
- Added section page-layout controls for vertical alignment, section start mode and equal-width text column count.
- Added ten guarded text/paragraph operations: Word wildcard search, literal replace-all,
  insertion before/after anchors, exact text deletion, UI range selection, paragraph
  split/merge, and page/section breaks. Global clipboard and Undo/Redo APIs remain excluded.
- Added allowlisted built-in field insertion, safe field updates and guarded field unlink; external/database/DDE/mail-merge fields are refused for insert/update.
- Added ten advanced character-formatting tools: highlight, strike/double-strike,
  superscript/subscript, character spacing, scaling, small caps, all caps and
  East Asian font family; exact range and expected-value checks are required.
- Added table cell formatting inspection, guarded cell shading and per-edge border line-style edits.
- Added paragraph border line-style editing and border inspection.
- Added paragraph tab stop inspection/insertion and paragraph shading color.
- Added table AutoFit fixed/content/window behavior with layout reflow warnings.
- Added table row/column inspection, row height with preserved HeightRule, column width and repeat-header controls.
- Added paragraph first-line/hanging indent, keep-together, page-break-before, widow control and outline level.
- Added PAGE/NUMPAGES field insertion, first-page/odd-even mode controls and per-variant link-to-previous operations.
- Added custom paragraph style rename; built-in styles remain blocked.
- Added limited custom paragraph style creation/font edits (built-in styles blocked).
- Added table inspection/append/style operations and shape inspection,
  alternative text and aspect-locked resize (source-only, unverified).
- Added native Word Find offsets, protected PDF export commit, post-consent
  document identity checks and reference tools (notes/hyperlinks/bookmark/TOC).
- Added Word-only file access/consent gate, bounded reads, PDF export output-scope guard,
  local Word acceptance protocol and static catalog consistency tests.
- **No Windows compile or live Office validation has been performed.**
- No GitHub Actions.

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
