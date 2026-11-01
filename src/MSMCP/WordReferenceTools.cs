using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Explicit Word reference operations grounded in Microsoft's Word COM object
/// model. All insertion/deletion operations require a saved allowlisted .docx,
/// opt-in writes and local Windows confirmation. Nothing is auto-saved.
/// </summary>
[McpServerToolType]
public static class WordReferenceTools
{
    private static string Json(object item) => JsonSerializer.Serialize(item);

    [McpServerTool, Description("Read Word's native word, character (with and without spaces), line, page and Far East character statistics. May trigger repagination.")]
    public static string WordStatistics(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
            Json(new {
                words = (int)d.ComputeStatistics(0),
                lines = (int)d.ComputeStatistics(1),
                pages = (int)d.ComputeStatistics(2),
                characters = (int)d.ComputeStatistics(3),
                charactersWithSpaces = (int)d.ComputeStatistics(5),
                farEastCharacters = (int)d.ComputeStatistics(6),
                note = "Statistics may differ from other applications and change when Word repaginates."
            }));

    [McpServerTool, Description("Insert an automatically numbered footnote at an exact Word text offset. Requires original text, existing count and native Windows confirmation.")]
    public static string WordInsertFootnote(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string footnoteText, int expectedFootnoteCount) =>
        InsertNote(documentIndex, expectedDocumentName, "footnote",
            start, expectedText, footnoteText, expectedFootnoteCount);

    [McpServerTool, Description("Insert an automatically numbered endnote at an exact Word text offset. Requires original text, existing count and native Windows confirmation.")]
    public static string WordInsertEndnote(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string endnoteText, int expectedEndnoteCount) =>
        InsertNote(documentIndex, expectedDocumentName, "endnote",
            start, expectedText, endnoteText, expectedEndnoteCount);

    private static string InsertNote(int documentIndex, string name, string kind,
        int start, string expectedText, string noteText, int expectedCount) =>
        WordContext.Write(documentIndex, name, (ct, d) =>
        {
            if (start < 0 || expectedText is null || expectedText.Length > 2000 ||
                string.IsNullOrWhiteSpace(noteText) || noteText.Length > 3000 ||
                noteText.Contains('\a') || expectedCount < 0)
                return WordContext.Error("invalid_note", "Invalid anchor, note text or count.");
            object? content = null, anchor = null, note = null;
            try
            {
                content = d.Content;
                int docEnd = (int)((dynamic)content).End;
                if (start + expectedText.Length >= docEnd)
                    return WordContext.Error("invalid_range", "Footnote anchor extends beyond document text.");
                anchor = d.Range(start, start + expectedText.Length);
                dynamic a = anchor;
                dynamic collection = kind == "footnote" ? d.Footnotes : d.Endnotes;
                try
                {
                    if ((string)a.Text != expectedText || (int)collection.Count != expectedCount)
                        return WordContext.Error("edit_conflict", "Word note anchor or count changed.");
                    string initialPath = (string)d.FullName;
                    if (!WordContext.Approve("Insert " + kind, $"offset {start}",
                        expectedText + $" | {expectedCount} existing notes", noteText))
                        return WordContext.Error("cancelled", "User declined note insertion.");
                    ct.ThrowIfCancellationRequested();
                    if (!WordContext.IsWritableTarget(d, name, initialPath) ||
                        (string)a.Text != expectedText || (int)collection.Count != expectedCount)
                        return WordContext.Error("edit_conflict", "Document target or anchor changed during confirmation.");
                    // Word Footnotes/Endnotes.Add(Range, Reference, Text).
                    note = collection.Add(anchor, Type.Missing, noteText);
                    int observed = (int)collection.Count;
                    return Json(new { status = observed == expectedCount + 1 ? "applied" : "verify_manually",
                        kind, count = observed, saved = false, automaticRollback = false });
                }
                finally { OfficeCom.Release(collection); }
            }
            finally
            {
                OfficeCom.Release(note); OfficeCom.Release(anchor); OfficeCom.Release(content);
            }
        });

    [McpServerTool, Description("Attach an HTTPS hyperlink to an existing exact Word text range. Refuses file, mailto and script URLs; approval required.")]
    public static string WordInsertHttpsHyperlink(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string url, int expectedHyperlinkCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || string.IsNullOrEmpty(expectedText) || expectedText.Length > 2000 ||
                expectedHyperlinkCount < 0 || !Uri.TryCreate(url, UriKind.Absolute, out Uri? parsed) ||
                parsed.Scheme != Uri.UriSchemeHttps || parsed.UserInfo.Length > 0 ||
                url.Length > 2000 || url.Any(char.IsControl))
                return WordContext.Error("invalid_hyperlink", "Only an HTTPS URL without embedded credentials is allowed.");
            object? content = null, anchor = null, link = null;
            try
            {
                content = d.Content;
                if (start + expectedText.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Hyperlink anchor exceeds Word content.");
                anchor = d.Range(start, start + expectedText.Length);
                dynamic r = anchor;
                if ((string)r.Text != expectedText || (int)d.Hyperlinks.Count != expectedHyperlinkCount)
                    return WordContext.Error("edit_conflict", "Hyperlink text/count changed.");
                string initialPath = (string)d.FullName;
                if (!WordContext.Approve("Insert HTTPS hyperlink", $"offset {start}",
                    expectedText, parsed.AbsoluteUri))
                    return WordContext.Error("cancelled", "User declined hyperlink creation.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, initialPath) ||
                    (string)r.Text != expectedText || (int)d.Hyperlinks.Count != expectedHyperlinkCount)
                    return WordContext.Error("edit_conflict", "Word content changed during confirmation.");
                link = d.Hyperlinks.Add(anchor, parsed.AbsoluteUri);
                int count = (int)d.Hyperlinks.Count;
                return Json(new { status = count == expectedHyperlinkCount + 1 ? "applied" : "verify_manually",
                    count, saved = false, automaticRollback = false });
            }
            finally { OfficeCom.Release(link); OfficeCom.Release(anchor); OfficeCom.Release(content); }
        });

    [McpServerTool, Description("Delete one named Word bookmark without deleting its contents. Checks bookmark range and exact text before local approval.")]
    public static string WordDeleteBookmark(int documentIndex, string expectedDocumentName,
        string bookmarkName, int expectedStart, string expectedText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (string.IsNullOrWhiteSpace(bookmarkName) || expectedStart < 0 ||
                expectedText is null || expectedText.Length > 5000)
                return WordContext.Error("invalid_bookmark", "Invalid bookmark parameters.");
            if (!(bool)d.Bookmarks.Exists(bookmarkName))
                return WordContext.Error("missing_bookmark", "Bookmark does not exist.");
            object? bookmark = null, anchor = null;
            try
            {
                bookmark = d.Bookmarks.Item(bookmarkName);
                dynamic b = bookmark;
                anchor = b.Range;
                dynamic r = anchor;
                if ((int)r.Start != expectedStart || (string)r.Text != expectedText)
                    return WordContext.Error("edit_conflict", "Bookmark range/text changed.");
                string initialPath = (string)d.FullName;
                if (!WordContext.Approve("Delete Word bookmark", bookmarkName,
                    expectedText, "Remove bookmark marker; preserve document text"))
                    return WordContext.Error("cancelled", "User declined bookmark removal.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, initialPath) ||
                    !(bool)d.Bookmarks.Exists(bookmarkName) ||
                    (int)r.Start != expectedStart || (string)r.Text != expectedText)
                    return WordContext.Error("edit_conflict", "Bookmark target changed during confirmation.");
                b.Delete();
                return Json(new { status = !(bool)d.Bookmarks.Exists(bookmarkName) ? "applied" : "verify_manually",
                    bookmarkName, saved = false });
            }
            finally { OfficeCom.Release(anchor); OfficeCom.Release(bookmark); }
        });

    [McpServerTool, Description("Insert a Word table of contents at the document start using built-in heading styles (levels 1–3), after a native Windows confirmation. No automatic rollback.")]
    public static string WordInsertTocAtStart(int documentIndex, string expectedDocumentName,
        int expectedTocCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (expectedTocCount < 0 || expectedTocCount > 100)
                return WordContext.Error("invalid_toc", "Expected table-of-contents count is invalid.");
            if ((int)d.TablesOfContents.Count != expectedTocCount)
                return WordContext.Error("edit_conflict", "Existing TOC count changed.");
            object? position = null, toc = null;
            try
            {
                position = d.Range(0, 0);
                string initialPath = (string)d.FullName;
                if (!WordContext.Approve("Insert Word table of contents", "document start",
                    $"{expectedTocCount} existing TOC objects",
                    "Insert headings levels 1–3 TOC (may repaginate the document)"))
                    return WordContext.Error("cancelled", "User declined TOC insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, initialPath) ||
                    (int)d.TablesOfContents.Count != expectedTocCount)
                    return WordContext.Error("edit_conflict", "TOC target changed during confirmation.");
                toc = d.TablesOfContents.Add(position, true, 1, 3);
                int count = (int)d.TablesOfContents.Count;
                return Json(new { status = count == expectedTocCount + 1 ? "applied" : "verify_manually",
                    count, saved = false, automaticRollback = false });
            }
            finally { OfficeCom.Release(toc); OfficeCom.Release(position); }
        });
    [McpServerTool, Description(
        "Insert one allowlisted built-in field in the main document story before or after an exact text anchor. " +
        "Allowed kinds: page, total_pages, date, time, word_count, character_count, filename, title, subject, author, revision, created, saved, last_saved_by.")]
    public static string WordInsertSafeField(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string position, int expectedDocumentFieldCount,
        string fieldKind) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || string.IsNullOrEmpty(expectedText) || expectedText.Length > 3000 ||
                expectedDocumentFieldCount is < 0 or > 10000 ||
                (position != "before" && position != "after"))
                return WordContext.Error("invalid_field_anchor", "Use a nonempty exact anchor, before/after position and valid field count.");
            int fieldType = fieldKind switch {
                "title" => 15, "subject" => 16, "author" => 17,
                "last_saved_by" => 20, "created" => 21, "saved" => 22,
                "revision" => 24, "total_pages" => 26, "word_count" => 27,
                "character_count" => 28, "filename" => 29, "date" => 31,
                "time" => 32, "page" => 33, _ => 0
            };
            if (fieldType == 0)
                return WordContext.Error("unsafe_field_type", "Requested field kind is not in the built-in field allowlist.");
            object? content = null, anchor = null, insertionRange = null, field = null;
            try
            {
                content = d.Content;
                int documentEnd = (int)((dynamic)content).End;
                if (start > documentEnd || expectedText.Length > documentEnd - start ||
                    start + expectedText.Length >= documentEnd)
                    return WordContext.Error("invalid_field_anchor", "Anchor extends beyond the editable document story.");
                anchor = d.Range(start, start + expectedText.Length);
                dynamic a = anchor;
                bool Matches() => (int)a.Start == start && (int)a.End == start + expectedText.Length &&
                    string.Equals((string)a.Text, expectedText, StringComparison.Ordinal);
                if (!Matches()) return WordContext.Error("edit_conflict", "Anchor range or text differs from expected.");
                int fieldCount = (int)d.Fields.Count;
                if (fieldCount != expectedDocumentFieldCount)
                    return WordContext.Error("edit_conflict", "Document field count differs from expected.");

                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Insert safe Word field",
                    $"main story at {position} anchor {start}–{start + expectedText.Length}",
                    $"{expectedText} | {fieldCount} document fields",
                    $"Insert {fieldKind} field"))
                    return WordContext.Error("cancelled", "User declined field insertion.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if (!Matches() || (int)d.Fields.Count != expectedDocumentFieldCount)
                    return WordContext.Error("edit_conflict", "Anchor or document field count changed during confirmation.");

                insertionRange = a.Duplicate;
                dynamic insertion = insertionRange;
                insertion.Collapse(position == "before" ? 1 : 0); // wdCollapseStart / wdCollapseEnd
                field = insertion.Fields.Add(insertionRange, fieldType, Type.Missing, true);
                int observedCount = (int)d.Fields.Count;
                bool verified = observedCount == expectedDocumentFieldCount + 1 &&
                    (int)((dynamic)field).Type == fieldType;
                return Json(new {
                    status = verified ? "applied" : "verification_failed",
                    fieldKind, position, fieldCount = observedCount,
                    fieldCode = WordContext.Short(Convert.ToString(((dynamic)field).Code.Text), 250),
                    result = WordContext.Short(Convert.ToString(((dynamic)field).Result), 250),
                    savedByMsmcp = false, automaticRollback = false
                });
            }
            catch
            {
                return WordContext.Error("field_insert_failed", "Word could not insert this field; inspect the document manually.");
            }
            finally
            {
                OfficeCom.Release(field); OfficeCom.Release(insertionRange);
                OfficeCom.Release(anchor); OfficeCom.Release(content);
            }
        });

    [McpServerTool, Description(
        "Unlink one exact Word field, converting it to its current displayed result text. " +
        "Checks field index/type/code/result/range and document field count; refuses while Track Changes is enabled.")]
    public static string WordUnlinkField(int documentIndex, string expectedDocumentName,
        int fieldIndex, int expectedDocumentFieldCount, int expectedFieldType,
        int expectedCodeStart, int expectedCodeEnd, int expectedResultStart, int expectedResultEnd,
        string expectedCode, string expectedResult) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (fieldIndex < 1 || expectedDocumentFieldCount is < 1 or > 10000 ||
                fieldIndex > expectedDocumentFieldCount || expectedCodeStart < 0 ||
                expectedCodeEnd < expectedCodeStart || expectedResultStart < 0 ||
                expectedResultEnd < expectedResultStart ||
                expectedCode is null || expectedCode.Length > 1000 ||
                expectedResult is null || expectedResult.Length > 5000 ||
                expectedCode.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_field", "Invalid field identity or bounded field text.");
            if ((bool)d.TrackRevisions)
                return WordContext.Error("track_changes_enabled", "Unlinking fields is refused while Track Changes is enabled.");
            if ((int)d.Fields.Count != expectedDocumentFieldCount)
                return WordContext.Error("edit_conflict", "Document field count differs from expected.");

            object? fieldObject = null, codeRange = null, resultRange = null;
            try
            {
                fieldObject = d.Fields.Item(fieldIndex);
                dynamic field = fieldObject;
                codeRange = field.Code;
                resultRange = field.Result;
                dynamic code = codeRange, result = resultRange;
                bool Matches() => (int)d.Fields.Count == expectedDocumentFieldCount &&
                    (int)field.Type == expectedFieldType &&
                    (int)code.Start == expectedCodeStart && (int)code.End == expectedCodeEnd &&
                    (int)result.Start == expectedResultStart && (int)result.End == expectedResultEnd &&
                    string.Equals((string)code.Text, expectedCode, StringComparison.Ordinal) &&
                    string.Equals((string)result.Text, expectedResult, StringComparison.Ordinal);
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Field type, code, result or range differs from expected.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Unlink Word field",
                    $"field {fieldIndex}, type {expectedFieldType}, code range {expectedCodeStart}–{expectedCodeEnd}",
                    WordContext.Short(expectedCode, 400),
                    "Replace field with its current displayed result: " + WordContext.Short(expectedResult, 400)))
                    return WordContext.Error("cancelled", "User declined field unlink.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if ((bool)d.TrackRevisions || !Matches())
                    return WordContext.Error("edit_conflict", "Field or review state changed during confirmation.");

                field.Unlink();
                int observedCount = (int)d.Fields.Count;
                object? verificationRange = null, verificationContent = null;
                try
                {
                    verificationContent = d.Content;
                    int contentEnd = (int)((dynamic)verificationContent).End;
                    int verifyStart = Math.Min(expectedResultStart, contentEnd);
                    int verifyEnd = Math.Min(verifyStart + expectedResult.Length, contentEnd - 1);
                    if (verifyEnd < verifyStart)
                        return WordContext.Error("verification_failed", "Unlinked result range could not be resolved.");
                    verificationRange = d.Range(verifyStart, verifyEnd);
                    string observed = (string)((dynamic)verificationRange).Text;
                    bool verified = observedCount == expectedDocumentFieldCount - 1 &&
                        string.Equals(observed, expectedResult, StringComparison.Ordinal);
                    return Json(new {
                        status = verified ? "applied" : "verification_failed",
                        fieldCount = observedCount, result = WordContext.Short(observed, 500),
                        savedByMsmcp = false, automaticRollback = false
                    });
                }
                finally
                {
                    OfficeCom.Release(verificationRange);
                    OfficeCom.Release(verificationContent);
                }
            }
            catch
            {
                return WordContext.Error("field_unlink_failed", "Word could not unlink the field; inspect the displayed result and field count manually.");
            }
            finally
            {
                OfficeCom.Release(resultRange); OfficeCom.Release(codeRange);
                OfficeCom.Release(fieldObject);
            }
        });

    [McpServerTool, Description(
        "Update only safe built-in Word fields (PAGE, NUMPAGES, DATE, TIME, word/character counts, filename, title, subject, author and revision/date metadata) inside one exact text range. " +
        "External, database, DDE, INCLUDETEXT, mail-merge and unknown fields cause a refusal.")]
    public static string WordUpdateSafeFields(int documentIndex, string expectedDocumentName,
        int start, string expectedText, int expectedFieldCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || string.IsNullOrEmpty(expectedText) || expectedText.Length > 8000 ||
                expectedFieldCount is < 1 or > 100)
                return WordContext.Error("invalid_field_range", "Expected 1–100 fields in a bounded, nonempty text range.");
            object? content = null, range = null, fields = null;
            var fieldTypes = new List<int>();
            try
            {
                content = d.Content;
                int documentEnd = (int)((dynamic)content).End;
                if (start > documentEnd || expectedText.Length > documentEnd - start)
                    return WordContext.Error("invalid_field_range", "Field range exceeds document content.");
                range = d.Range(start, start + expectedText.Length);
                dynamic r = range;
                if (WordContext.CleanText((string)r.Text, 8000) != expectedText)
                    return WordContext.Error("edit_conflict", "Field range text differs from expected.");
                fields = r.Fields;
                dynamic collection = fields;
                int count = (int)collection.Count;
                if (count != expectedFieldCount)
                    return WordContext.Error("edit_conflict", "Field count differs from expected.");

                var allowed = new HashSet<int> {
                    15, 16, 17, 20, 21, 22, 24, 26, 27, 28, 29, 31, 32, 33
                };
                var previews = new List<object>();
                for (int i = 1; i <= count; i++)
                {
                    object? item = null;
                    try
                    {
                        item = collection.Item(i);
                        dynamic field = item;
                        int type = (int)field.Type;
                        if (!allowed.Contains(type))
                            return WordContext.Error("unsafe_field_type",
                                $"Field {i} has type {type}, which is not in the safe-update allowlist; nothing was updated.");
                        fieldTypes.Add(type);
                        previews.Add(new {
                            index = i, type,
                            code = WordContext.Short(Convert.ToString(field.Code.Text), 250),
                            result = WordContext.Short(Convert.ToString(field.Result), 250)
                        });
                    }
                    finally { OfficeCom.Release(item); }
                }

                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Update safe Word fields",
                    $"document range {start}–{start + expectedText.Length}",
                    $"{count} allowlisted fields; {WordContext.Short(Json(previews), 650)}",
                    "Update field results; pagination and displayed values may change"))
                    return WordContext.Error("cancelled", "User declined field update.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity, permission or write opt-in changed.");
                if (WordContext.CleanText((string)r.Text, 8000) != expectedText ||
                    (int)collection.Count != expectedFieldCount)
                    return WordContext.Error("edit_conflict", "Field range or collection changed during confirmation.");

                var outcomes = new List<object>();
                int updated = 0, failed = 0;
                for (int i = 1; i <= expectedFieldCount; i++)
                {
                    object? item = null;
                    try
                    {
                        item = collection.Item(i);
                        dynamic field = item;
                        int type = (int)field.Type;
                        if (type != fieldTypes[i - 1] || !allowed.Contains(type))
                        {
                            failed++;
                            outcomes.Add(new { index = i, status = "identity_changed", type });
                            continue;
                        }
                        try
                        {
                            bool ok = (bool)field.Update();
                            if (ok) updated++; else failed++;
                            outcomes.Add(new {
                                index = i, type, status = ok ? "updated" : "not_updated",
                                result = WordContext.Short(Convert.ToString(field.Result), 250)
                            });
                        }
                        catch
                        {
                            failed++;
                            outcomes.Add(new { index = i, type, status = "update_failed" });
                        }
                    }
                    finally { OfficeCom.Release(item); }
                }
                return Json(new {
                    status = failed == 0 ? "applied" : updated > 0 ? "partial" : "failed",
                    fieldCount = expectedFieldCount, updated, failed, outcomes,
                    savedByMsmcp = false, automaticRollback = false
                });
            }
            finally
            {
                OfficeCom.Release(fields); OfficeCom.Release(range); OfficeCom.Release(content);
            }
        });

}
