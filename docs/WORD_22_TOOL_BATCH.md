# Word native charts, comments, templates and view — 22 MCP tools

**Branch:** `feat/word-full-capability-foundation`  
**PR:** #4 (Draft, not merged)  
**Status:** source-present, not compiled/verified on Windows Word. GitHub Actions are prohibited.

There are **22 new `[McpServerTool]` definitions** in this batch (not merely
22 rows in the capability matrix). The matrix now maps **240/280** Word
capabilities and still marks **40** items not implemented.

| # | Area | MCP method | Role | Acceptance |
|---:|---|---|---|---|
| 1 | Charts | `WordListNativeCharts` | Read native chart positions | source-only |
| 2 | Charts | `WordInspectNativeInlineChart` | Inspect a native inline chart | source-only |
| 3 | Charts | `WordInspectNativeFloatingChart` | Inspect a native floating chart | source-only |
| 4 | Charts | `WordInsertNativeInlineChart` | Insert an inline chart | source-only |
| 5 | Charts | `WordInsertNativeFloatingChart` | Insert a floating chart | source-only |
| 6 | Charts | `WordSetNativeChartType` | Set chart type | source-only |
| 7 | Charts | `WordSetNativeChartStyle` | Set chart style | source-only |
| 8 | Charts | `WordSetNativeChartTitleVisibility` | Show/hide chart title | source-only |
| 9 | Charts | `WordSetNativeChartTitleText` | Edit chart title | source-only |
| 10 | Charts | `WordSetNativeChartLegendVisibility` | Show/hide legend | source-only |
| 11 | Charts | `WordSetNativeChartLegendPosition` | Change legend position | source-only |
| 12 | Charts | `WordSetNativeChartPlotBy` | Plot from rows/columns | source-only |
| 13 | Comments | `WordListCommentThreads` | List root comments | source-only |
| 14 | Comments | `WordInspectCommentThread` | Inspect thread and replies | source-only |
| 15 | Comments | `WordReplyToCommentThread` | Reply to existing root thread | source-only |
| 16 | Comments | `WordSetCommentThreadDone` | Set legacy Done flag | source-only |
| 17 | Templates | `WordInspectAttachedTemplate` | Inspect attached template | source-only |
| 18 | Templates | `WordListAttachedTemplateAutoText` | List AutoText names | source-only |
| 19 | Templates | `WordAttachLocalDotx` | Attach exact macro-free .dotx template | source-only |
| 20 | View | `WordInspectViewVisibility` | Inspect view settings | source-only |
| 21 | View | `WordSetViewShowBookmarks` | Toggle bookmark indicators | source-only |
| 22 | View | `WordSetViewShowHiddenText` | Toggle hidden-text visibility | source-only |

## Native Office acceptance — charts

- [ ] In a new, saved, allowlisted test DOCX, insert a simple inline chart.
      Verify anchor and shape count; inspect whether Word activates the
      embedded Office workbook. Accept/decline the native Windows consent.
- [ ] Insert a floating chart at specified coordinates, inspect its anchor
      and ensure the existing shapes are unchanged.
- [ ] Inspect inline and floating chart type, style, title and legend. Set
      supported chart types, styles 1–48, legend position and chart title.
- [ ] Switch plot orientation row/column and check actual series in Word.
      The chart's underlying data workbook must not be silently modified
      by the server. Chart-data editing is **not included**.
- [ ] Test a non-chart shape, unsupported chart type, stale anchor, stale
      old setting, protected DOCX, and refused consent. There must be no
      implicit document Save or SaveAs.

## Native Office acceptance — comments

- [ ] List and inspect threads with zero, one and several replies; compare
      root comment author/text, reply count and original scope.
- [ ] Reply to the exactly matching thread. Reject stale reply count,
      stale root text and resolved root comments. Verify reply visible in
      the Word UI, including the new Comments experience.
- [ ] Change `Done` and read back. Test modern and legacy comments UI:
      **Word's Done flag may not visually resolve modern comments**, so the
      result is not a universal "resolved" guarantee.
- [ ] Verify no comment modification can occur with writes disabled or
      without local consent. Treat authors and comment bodies as private.

## Native Office acceptance — template trust boundary

- [ ] Inspect the attached template's actual name/path and AutoText entries.
- [ ] Set `MSMCP_ALLOWED_TEMPLATES` to a *specific* local .dotx file
      (pipe-separated if several), and use exactly that file.
- [ ] Reject a macro-enabled .dotm, a UNC/network path, a symlink, a path
      outside the allowlist, a replaced file or modified bytes before consent.
- [ ] Approve and inspect attached template path; verify that the document's
      styles and AutoText behave as expected. No implicit Save occurs.

## Native Office acceptance — view

- [ ] Inspect the active Word window's bookmark/hidden-text visibility.
- [ ] Change each with exact previous state and local consent, then
      read back and compare the Word UI.
- [ ] Confirm active-window setting changes do not modify saved DOCX
      content or unintentionally expose hidden text during sharing.

## Required local verification

```bat
git switch feat/word-full-capability-foundation
git pull --ff-only
npm test
```

Expected tool count is **255** (248 Word methods + 7 existing Office tools).
Only the static checks and tool inventory have been revised here. Real
Windows compilation, native Word object model behavior and integration tests
are still outstanding. **Do not merge PR #4** until those results are recorded.
