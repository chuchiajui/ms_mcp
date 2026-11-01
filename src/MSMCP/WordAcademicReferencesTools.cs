using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Native, field-backed references and academic indexes. All insertions
/// require exact current anchors and native local approval. No auto-save.
/// </summary>
[McpServerToolType]
public static class WordAcademicReferencesTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    private static bool SafeRangeText(string? text) =>
        text is not null && text.Length <= 100 &&
        text.IndexOfAny(new[] { '\r', '\n', '\a' }) < 0;

    [McpServerTool, Description(
        "Insert a live Word bookmark cross-reference showing its page number or " +
        "content. Requires an existing bookmark, exact text anchors, and consent.")]
    public static string WordInsertBookmarkCrossReference(
        int documentIndex, string expectedDocumentName, int position,
        string expectedLeftText, string expectedRightText, string bookmarkName,
        string referenceKind = "page") =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (position < 0 || !SafeRangeText(expectedLeftText) ||
                !SafeRangeText(expectedRightText) ||
                string.IsNullOrWhiteSpace(bookmarkName) || bookmarkName.Length > 60 ||
                referenceKind is not ("page" or "content"))
                return WordContext.Error("invalid_reference",
                    "Use a valid bookmark, exact body text anchors, and page/content.");

            object? range = null, body = null, bookmark = null, bookmarkRange = null;
            try
            {
                body = d.Content;
                if (position < expectedLeftText.Length ||
                    position + expectedRightText.Length >= (int)((dynamic)body).End)
                    return WordContext.Error("invalid_range", "Reference offset must lie inside body text.");
                if (!(bool)d.Bookmarks.Exists(bookmarkName))
                    return WordContext.Error("bookmark_missing", "Bookmark does not exist.");
                bookmark = d.Bookmarks.Item(bookmarkName);
                bookmarkRange = ((dynamic)bookmark).Range;
                int bookmarkStart = (int)((dynamic)bookmarkRange).Start;
                int bookmarkEnd = (int)((dynamic)bookmarkRange).End;
                string bookmarkText = WordContext.Short((string)((dynamic)bookmarkRange).Text, 2000);
                range = d.Range(position, position);
                dynamic anchor = range;
                int oldFields = (int)d.Fields.Count;
                bool Matches()
                {
                    object? left = null, right = null;
                    try
                    {
                        left = d.Range(position - expectedLeftText.Length, position);
                        right = d.Range(position, position + expectedRightText.Length);
                        return (int)anchor.Start == position && (int)anchor.End == position &&
                            (int)anchor.Tables.Count == 0 &&
                            (string)((dynamic)left).Text == expectedLeftText &&
                            (string)((dynamic)right).Text == expectedRightText &&
                            (int)d.Fields.Count == oldFields &&
                            (bool)d.Bookmarks.Exists(bookmarkName) &&
                            (int)((dynamic)bookmarkRange).Start == bookmarkStart &&
                            (int)((dynamic)bookmarkRange).End == bookmarkEnd &&
                            WordContext.Short((string)((dynamic)bookmarkRange).Text, 2000) == bookmarkText;
                    }
                    catch { return false; }
                    finally { OfficeCom.Release(right); OfficeCom.Release(left); }
                }
                if (!Matches()) return WordContext.Error("edit_conflict", "Source bookmark or insertion offset changed.");
                string oldPath = (string)d.FullName;
                if (!WordContext.Approve("Insert bookmark cross-reference",
                    "character offset " + position + "; bookmark " + bookmarkName,
                    "No new field", "Insert live " + referenceKind + " reference to bookmark"))
                    return WordContext.Error("cancelled", "Local user declined cross-reference.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, oldPath) || !Matches())
                    return WordContext.Error("scope_changed", "Bookmark or document changed during consent.");
                // WdReferenceType.Bookmark=2; WdReferenceKind.PageNumber=7, ContentText=-1.
                anchor.InsertCrossReference(ReferenceType: 2,
                    ReferenceKind: referenceKind == "page" ? 7 : -1,
                    ReferenceItem: bookmarkName, InsertAsHyperlink: true);
                int nowFields = (int)d.Fields.Count;
                return Json(new {
                    status = nowFields > oldFields ? "applied" : "invoked_unverified",
                    bookmarkName, referenceKind, saved = false,
                    note = "Update fields in Word if pagination changes. Inspect reference text."
                });
            }
            finally
            {
                OfficeCom.Release(range); OfficeCom.Release(bookmarkRange);
                OfficeCom.Release(bookmark); OfficeCom.Release(body);
            }
        });

    [McpServerTool, Description(
        "Insert a live Word table-of-figures at a collapsed main-story offset " +
        "for an already configured caption label (for example Table/Figure). " +
        "Must match current existing table-of-figures count and exact anchors.")]
    public static string WordInsertTableOfFigures(
        int documentIndex, string expectedDocumentName, int position,
        string expectedLeftText, string expectedRightText,
        string existingCaptionLabel, int expectedFigureTableCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (position < 0 || !SafeRangeText(expectedLeftText) ||
                !SafeRangeText(expectedRightText) ||
                string.IsNullOrWhiteSpace(existingCaptionLabel) ||
                existingCaptionLabel.Length > 60 ||
                expectedFigureTableCount is < 0 or > 1000)
                return WordContext.Error("invalid_figures", "Provide a pre-existing label and exact insertion offset.");
            object? body = null, app = null, labels = null, label = null;
            object? range = null, inserted = null;
            try
            {
                body = d.Content;
                if (position < expectedLeftText.Length ||
                    position + expectedRightText.Length >= (int)((dynamic)body).End)
                    return WordContext.Error("invalid_range", "Figure table insertion must be within the Word body.");
                app = d.Application;
                labels = ((dynamic)app).CaptionLabels;
                label = ((dynamic)labels).Item(existingCaptionLabel);
                if (!string.Equals((string)((dynamic)label).Name, existingCaptionLabel,
                    StringComparison.OrdinalIgnoreCase))
                    return WordContext.Error("caption_label_missing", "Caption label is not available.");
                range = d.Range(position, position);
                dynamic anchor = range;
                bool Matches()
                {
                    object? left = null, right = null;
                    try
                    {
                        left = d.Range(position - expectedLeftText.Length, position);
                        right = d.Range(position, position + expectedRightText.Length);
                        return (int)anchor.Start == position && (int)anchor.End == position &&
                            (int)anchor.Tables.Count == 0 &&
                            (int)d.TablesOfFigures.Count == expectedFigureTableCount &&
                            (string)((dynamic)left).Text == expectedLeftText &&
                            (string)((dynamic)right).Text == expectedRightText;
                    }
                    catch { return false; }
                    finally { OfficeCom.Release(right); OfficeCom.Release(left); }
                }
                if (!Matches()) return WordContext.Error("edit_conflict", "Figure table count or body text changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Insert Word table of figures",
                    "offset " + position + ", caption label " + existingCaptionLabel,
                    expectedFigureTableCount + " existing lists",
                    "New Word-generated caption index, may span multiple pages"))
                    return WordContext.Error("cancelled", "User declined the figure table.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Caption list or document changed.");
                inserted = d.TablesOfFigures.Add(Range: range, Caption: existingCaptionLabel,
                    IncludeLabel: true, UseHeadingStyles: false,
                    IncludePageNumbers: true, UseHyperlinks: true);
                int count = (int)d.TablesOfFigures.Count;
                return Json(new {
                    status = count == expectedFigureTableCount + 1 ? "applied" : "verification_failed",
                    count, captionLabel = existingCaptionLabel, saved = false,
                    note = "Inspect page breaks and caption coverage; field update may be needed."
                });
            }
            finally
            {
                OfficeCom.Release(inserted); OfficeCom.Release(range);
                OfficeCom.Release(label); OfficeCom.Release(labels);
                OfficeCom.Release(app); OfficeCom.Release(body);
            }
        });

    [McpServerTool, Description(
        "Mark a real Word index entry (XE field) immediately after an exact " +
        "existing text span. Requires native consent and unchanged field count.")]
    public static string WordMarkIndexEntry(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string entry) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || string.IsNullOrEmpty(expectedText) ||
                expectedText.Length > 2000 || expectedText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                string.IsNullOrWhiteSpace(entry) || entry.Length > 150 ||
                entry.IndexOfAny(new[] { '\r', '\n', '\a', '"' }) >= 0)
                return WordContext.Error("invalid_index_entry", "Provide a short entry and exact source text.");
            object? body = null, range = null, field = null;
            try
            {
                body = d.Content;
                if (start + expectedText.Length >= (int)((dynamic)body).End)
                    return WordContext.Error("invalid_range", "Index entry cannot include document's last paragraph mark.");
                range = d.Range(start, start + expectedText.Length);
                dynamic r = range;
                int oldFields = (int)d.Fields.Count;
                bool Matches() => (int)r.Start == start &&
                    (int)r.End == start + expectedText.Length &&
                    (string)r.Text == expectedText &&
                    (int)r.Tables.Count == 0 &&
                    (int)d.Fields.Count == oldFields;
                if (!Matches()) return WordContext.Error("edit_conflict", "Index entry text or fields changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Mark Word index entry", "characters " + start,
                    expectedText, "XE index entry: " + entry))
                    return WordContext.Error("cancelled", "User declined index marking.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document or entry changed.");
                field = d.Indexes.MarkEntry(Range: range, Entry: entry);
                return Json(new {
                    status = field is not null ? "invoked_unverified" : "verification_failed",
                    entry, saved = false,
                    note = "Word may store XE fields in a different story/field collection. Inspect field codes."
                });
            }
            finally { OfficeCom.Release(field); OfficeCom.Release(range); OfficeCom.Release(body); }
        });

    [McpServerTool, Description(
        "Generate a native Word alphabetic index from XE fields at an exact " +
        "collapsed body position, checking old index count and native approval.")]
    public static string WordInsertAlphabeticIndex(
        int documentIndex, string expectedDocumentName, int position,
        string expectedLeftText, string expectedRightText, int expectedIndexCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (position < 0 || !SafeRangeText(expectedLeftText) ||
                !SafeRangeText(expectedRightText) ||
                expectedIndexCount is < 0 or > 200)
                return WordContext.Error("invalid_index", "Use a collapsed body offset and old index count.");
            object? body = null, range = null, inserted = null;
            try
            {
                body = d.Content;
                if (position < expectedLeftText.Length ||
                    position + expectedRightText.Length >= (int)((dynamic)body).End)
                    return WordContext.Error("invalid_range", "Index offset outside Word body.");
                range = d.Range(position, position);
                dynamic anchor = range;
                bool Matches()
                {
                    object? left = null, right = null;
                    try
                    {
                        left = d.Range(position - expectedLeftText.Length, position);
                        right = d.Range(position, position + expectedRightText.Length);
                        return (int)d.Indexes.Count == expectedIndexCount &&
                            (int)anchor.Start == position && (int)anchor.End == position &&
                            (int)anchor.Tables.Count == 0 &&
                            (string)((dynamic)left).Text == expectedLeftText &&
                            (string)((dynamic)right).Text == expectedRightText;
                    }
                    catch { return false; }
                    finally { OfficeCom.Release(right); OfficeCom.Release(left); }
                }
                if (!Matches()) return WordContext.Error("edit_conflict", "Index count or insertion offset changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Generate Word alphabetic index",
                    "character offset " + position,
                    expectedIndexCount + " existing indexes",
                    "Insert a new index from XE fields; may reflow many pages"))
                    return WordContext.Error("cancelled", "User declined index generation.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Index count or document changed.");
                inserted = d.Indexes.Add(Range: range, RightAlignPageNumbers: true,
                    NumberOfColumns: 1);
                return Json(new {
                    status = (int)d.Indexes.Count == expectedIndexCount + 1
                        ? "applied" : "verification_failed",
                    saved = false,
                    note = "Inspect generated entries and update fields after pagination changes."
                });
            }
            finally { OfficeCom.Release(inserted); OfficeCom.Release(range); OfficeCom.Release(body); }
        });
}
