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
                string bookmarkText = (string)((dynamic)bookmarkRange).Text;
                if (bookmarkText.Length > 2000)
                    return WordContext.Error("bookmark_too_large",
                        "Refuse a bookmark whose full text cannot be revalidated.");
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
                            (string)((dynamic)bookmarkRange).Text == bookmarkText;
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

    [McpServerTool, Description(
        "List available cross-reference targets in Word's current heading or " +
        "caption index. Returns bounded current item numbers and titles for " +
        "subsequent exact-target cross-reference insertion; read-only.")]
    public static string WordListCrossReferenceTargets(
        int documentIndex, string expectedDocumentName,
        string referenceType, string captionLabel = "", int startIndex = 1,
        int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (referenceType is not ("heading" or "caption") ||
                (referenceType == "caption" &&
                    (string.IsNullOrWhiteSpace(captionLabel) || captionLabel.Length > 60)) ||
                startIndex is < 1 or > 20000 || pageSize is < 1 or > 30)
                return WordContext.Error("invalid_reference_type",
                    "Specify heading or an existing caption label; startIndex 1+, pageSize 1-30.");
            object? items = null;
            try
            {
                // Word's VARIANT result is a 1-based SAFEARRAY; preserve
                // its actual lower bound as the ReferenceItem index.
                items = d.GetCrossReferenceItems(
                    referenceType == "heading" ? (object)1 : captionLabel);
                if (items is not Array values || values.Rank != 1)
                    return WordContext.Error("reference_unavailable",
                        "Word did not return a one-dimensional cross-reference item list.");
                int first = values.GetLowerBound(0), last = values.GetUpperBound(0);
                var result = new List<object>();
                for (int index = Math.Max(startIndex, first);
                     index <= Math.Min(last, startIndex + pageSize - 1); index++)
                {
                    string title = Convert.ToString(values.GetValue(index)) ?? "";
                    result.Add(new {
                        itemIndex = index,
                        title = WordContext.Short(title, 300),
                        eligibleForInsertion = title.Length is > 0 and <= 300
                    });
                }
                return Json(new {
                    referenceType, captionLabel, total = values.Length,
                    arrayLowerBound = first, startIndex, items = result,
                    note = "Target positions may change after editing captions/headings. Read immediately before insertion."
                });
            }
            catch
            {
                return WordContext.Error("reference_unavailable",
                    "Word cannot provide cross-reference targets for this type or label.");
            }
            finally { OfficeCom.Release(items); }
        });

    [McpServerTool, Description(
        "Insert a Word-native cross-reference to an existing heading or caption " +
        "identified by WordListCrossReferenceTargets, with exact current target " +
        "display text and body anchors. Supported outputs: page, full caption, " +
        "label and number. Uses native approval; no automatic save.")]
    public static string WordInsertCrossReferenceToTarget(
        int documentIndex, string expectedDocumentName, int position,
        string expectedLeftText, string expectedRightText,
        string referenceType, string captionLabel,
        int targetIndex, string expectedTargetDisplayText, string referenceKind) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (position < 0 || !SafeRangeText(expectedLeftText) ||
                !SafeRangeText(expectedRightText) ||
                referenceType is not ("heading" or "caption") ||
                (referenceType == "caption" &&
                    (string.IsNullOrWhiteSpace(captionLabel) || captionLabel.Length > 60)) ||
                targetIndex < 1 || targetIndex > 20000 ||
                string.IsNullOrWhiteSpace(expectedTargetDisplayText) ||
                expectedTargetDisplayText.Length > 300 ||
                referenceKind is not ("page" or "full_caption" or "label_number"))
                return WordContext.Error("invalid_reference",
                    "Use an inspected heading/caption target, exact text anchors and supported kind.");
            if (referenceType == "heading" && referenceKind != "page")
                return WordContext.Error("unsupported_reference_kind",
                    "Heading reference currently supports page number only.");
            object? body = null, range = null;
            try
            {
                body = d.Content;
                if (position < expectedLeftText.Length ||
                    position + expectedRightText.Length >= (int)((dynamic)body).End)
                    return WordContext.Error("invalid_range", "Reference insertion offset must lie inside document body.");
                range = d.Range(position, position);
                dynamic anchor = range;
                int fields = (int)d.Fields.Count;
                object referenceArg = referenceType == "heading" ? (object)1 : captionLabel;
                bool Matches()
                {
                    object? targets = null, left = null, right = null;
                    try
                    {
                        targets = d.GetCrossReferenceItems(referenceArg);
                        if (targets is not Array items || items.Rank != 1 ||
                            targetIndex < items.GetLowerBound(0) ||
                            targetIndex > items.GetUpperBound(0) ||
                            Convert.ToString(items.GetValue(targetIndex))
                                != expectedTargetDisplayText)
                            return false;
                        left = d.Range(position - expectedLeftText.Length, position);
                        right = d.Range(position, position + expectedRightText.Length);
                        return (int)anchor.Start == position && (int)anchor.End == position &&
                            (int)anchor.Tables.Count == 0 &&
                            (int)d.Fields.Count == fields &&
                            (string)((dynamic)left).Text == expectedLeftText &&
                            (string)((dynamic)right).Text == expectedRightText;
                    }
                    catch { return false; }
                    finally
                    {
                        OfficeCom.Release(right); OfficeCom.Release(left);
                        OfficeCom.Release(targets);
                    }
                }
                if (!Matches()) return WordContext.Error("edit_conflict", "Cross-reference item or text anchors changed.");
                string oldPath = (string)d.FullName;
                if (!WordContext.Approve("Insert Word heading/caption reference",
                    "offset " + position + " → " + expectedTargetDisplayText,
                    "No new reference field", "Insert " + referenceKind + " reference, linked to Word item " +
                    targetIndex))
                    return WordContext.Error("cancelled", "Local user declined cross-reference.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, oldPath) || !Matches())
                    return WordContext.Error("scope_changed",
                        "Cross-reference item or document changed during consent.");
                int kind = referenceKind switch {
                    "page" => 7, "full_caption" => 2, "label_number" => 3, _ => 7
                };
                anchor.InsertCrossReference(ReferenceType: referenceArg,
                    ReferenceKind: kind, ReferenceItem: targetIndex,
                    InsertAsHyperlink: true);
                int nowFields = (int)d.Fields.Count;
                return Json(new {
                    status = nowFields > fields ? "applied" : "invoked_unverified",
                    referenceType, targetIndex, referenceKind, saved = false,
                    note = "Inspect reference text and update fields after Word changes pagination."
                });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(body); }
        });

}
