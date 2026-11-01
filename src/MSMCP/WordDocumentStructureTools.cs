using System.ComponentModel;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Word table sorting, style inheritance and list continuation. Scope and
/// requested old state are checked again after the native permission dialog.
/// </summary>
[McpServerToolType]
public static class WordDocumentStructureTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);
    private static string Sha(string s) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(s)));

    [McpServerTool, Description(
        "Sort a small rectangular Word table by one column. Must match an exact " +
        "SHA-256 snapshot from WordInspectTableSnapshot. Checks row multiset " +
        "after sorting, preserves header when requested and never auto-saves.")]
    public static string WordSortTableByColumn(
        int documentIndex, string expectedDocumentName, int tableIndex,
        int expectedRangeStart, int expectedRows, int expectedColumns,
        string expectedTableTextSha256, int sortColumn,
        bool excludeHeader = true, bool descending = false) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex is < 1 or > 10000 || tableIndex > (int)d.Tables.Count ||
                expectedRangeStart < 0 || expectedRows is < 2 or > 100 ||
                expectedColumns is < 1 or > 30 ||
                (long)expectedRows * expectedColumns > 1000 ||
                sortColumn < 1 || sortColumn > expectedColumns ||
                expectedTableTextSha256 is not { Length: 64 } ||
                !expectedTableTextSha256.All(c => c is >= '0' and <= '9' or >= 'A' and <= 'F'))
                return WordContext.Error("invalid_sort",
                    "Inspect a 2–100 row rectangular table and supply exact snapshot and sort column.");
            object? table = null, range = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                range = t.Range;
                dynamic r = range;
                List<string>? Rows()
                {
                    try
                    {
                        var rows = new List<string>(expectedRows);
                        for (int i = 1; i <= expectedRows; i++)
                        {
                            object? row = null, rowRange = null;
                            try
                            {
                                row = t.Rows.Item(i);
                                dynamic rw = row;
                                if ((int)rw.Cells.Count != expectedColumns) return null;
                                rowRange = rw.Range;
                                rows.Add((string)((dynamic)rowRange).Text);
                            }
                            finally
                            {
                                OfficeCom.Release(rowRange);
                                OfficeCom.Release(row);
                            }
                        }
                        return rows;
                    }
                    catch { return null; }
                }
                bool Matches()
                {
                    try
                    {
                        if ((int)r.Start != expectedRangeStart ||
                            (int)t.Rows.Count != expectedRows ||
                            (int)t.Columns.Count != expectedColumns)
                            return false;
                        string text = (string)r.Text;
                        return text.Length <= 100_000 &&
                            Sha(text) == expectedTableTextSha256 &&
                            Rows() is not null;
                    }
                    catch { return false; }
                }
                if (!Matches()) return WordContext.Error("edit_conflict", "Table contents, dimensions or structure changed.");
                List<string>? before = Rows();
                if (before is null) return WordContext.Error("nonrectangular_table", "Merged rows cannot be sorted safely.");
                string oldPath = (string)d.FullName;
                if (!WordContext.Approve("Sort Word table by column " + sortColumn,
                    "table " + tableIndex + " at offset " + expectedRangeStart,
                    expectedRows + " rows, " + expectedColumns + " columns",
                    (descending ? "Descending" : "Ascending") +
                    (excludeHeader ? "; first row stays fixed" : "; all rows included") +
                    ". All row positions may change."))
                    return WordContext.Error("cancelled", "User declined table sorting.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, oldPath) || !Matches())
                    return WordContext.Error("scope_changed", "Table or document changed during approval.");
                try
                {
                    // WdSortOrder: 0=ascending, 1=descending. Word uses the
                    // installed proofing locale to compare text.
                    t.Sort(ExcludeHeader: excludeHeader,
                        FieldNumber: sortColumn, SortOrder: descending ? 1 : 0);
                }
                catch
                {
                    return WordContext.Error("partial_failure", "Word table Sort failed; row order may have changed.");
                }
                List<string>? after = Rows();
                if (after is null) return WordContext.Error("verification_failed",
                    "Word no longer exposes a rectangular table after sorting.");
                IEnumerable<string> previousData = excludeHeader ? before.Skip(1) : before;
                IEnumerable<string> currentData = excludeHeader ? after.Skip(1) : after;
                bool preserved = previousData.OrderBy(s => s, StringComparer.Ordinal)
                    .SequenceEqual(currentData.OrderBy(s => s, StringComparer.Ordinal),
                        StringComparer.Ordinal) &&
                    (!excludeHeader || before[0] == after[0]);
                return Json(new { status = preserved ? "applied" : "verification_failed",
                    tableIndex, sortedColumn = sortColumn, descending, excludeHeader,
                    saved = false, automaticRollback = false,
                    note = preserved
                        ? "Row text multiset was preserved. Verify Word's locale-dependent sort order and formatting."
                        : "Row text mismatch after sorting. Inspect the table before saving." });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(table); }
        });

    [McpServerTool, Description(
        "Set a custom Word paragraph or character style's base style by exact " +
        "old and new local style names. Built-in style edits and inheritance " +
        "cycles are refused. Uses native local consent and read-back.")]
    public static string WordSetCustomStyleBase(
        int documentIndex, string expectedDocumentName, string styleName,
        string expectedBaseStyleName, string newBaseStyleName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (string.IsNullOrWhiteSpace(styleName) || styleName.Length > 100 ||
                string.IsNullOrWhiteSpace(expectedBaseStyleName) ||
                string.IsNullOrWhiteSpace(newBaseStyleName) ||
                expectedBaseStyleName.Length > 100 || newBaseStyleName.Length > 100 ||
                styleName.Equals(newBaseStyleName, StringComparison.OrdinalIgnoreCase))
                return WordContext.Error("invalid_style", "Supply an existing custom style and a different existing base.");
            object? style = null, targetBase = null;
            try
            {
                style = d.Styles.Item(styleName);
                targetBase = d.Styles.Item(newBaseStyleName);
                dynamic st = style;
                dynamic target = targetBase;
                if ((bool)st.BuiltIn || (int)st.Type != (int)target.Type)
                    return WordContext.Error("style_not_supported",
                        "Only a custom style can be rebased, and both styles must have the same type.");
                string LocalName(object? value)
                {
                    if (value is string name) return name;
                    if (value is null) return "";
                    try { return Convert.ToString(((dynamic)value).NameLocal) ?? ""; }
                    catch { return Convert.ToString(value) ?? ""; }
                }
                string CurrentBase()
                {
                    object? x = null;
                    try
                    {
                        x = st.BaseStyle;
                        return LocalName(x);
                    }
                    catch { return "[style base unavailable]"; }
                    finally { OfficeCom.Release(x); }
                }
                // Check up to 30 links in the proposed base's ancestry. If
                // the chain cannot be inspected reliably, refuse to edit.
                object? current = null;
                try
                {
                    current = targetBase;
                    var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                    bool terminated = false;
                    for (int i = 0; i < 30; i++)
                    {
                        dynamic node = current;
                        string name = (string)node.NameLocal;
                        if (!seen.Add(name) || string.Equals(name, styleName, StringComparison.OrdinalIgnoreCase))
                            return WordContext.Error("style_cycle", "Proposed base has a cycle or includes the target style.");
                        object? next = null;
                        try { next = node.BaseStyle; }
                        catch { return WordContext.Error("style_base_unknown", "Cannot inspect complete style hierarchy."); }
                        string baseName = LocalName(next);
                        if (string.IsNullOrWhiteSpace(baseName) ||
                            string.Equals(baseName, name, StringComparison.OrdinalIgnoreCase))
                        {
                            OfficeCom.Release(next);
                            current = null;
                            terminated = true;
                            break;
                        }
                        object? resolved = null;
                        try { resolved = d.Styles.Item(baseName); }
                        catch
                        {
                            OfficeCom.Release(next);
                            return WordContext.Error("style_base_unknown", "Cannot resolve inherited base style.");
                        }
                        OfficeCom.Release(next);
                        if (!ReferenceEquals(current, targetBase)) OfficeCom.Release(current);
                        current = resolved;
                    }
                    if (current is not null && !ReferenceEquals(current, targetBase))
                        OfficeCom.Release(current);
                    if (!terminated)
                        return WordContext.Error("style_base_depth",
                            "Style ancestry exceeds 30 levels; refusing an unverified inheritance change.");
                }
                finally { /* The targetBase COM object is released at outer exit. */ }

                string Read() => (string)st.NameLocal == styleName && !(bool)st.BuiltIn
                    ? CurrentBase() : "[style identity changed]";
                void Write() => st.BaseStyle = newBaseStyleName;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Change Word custom style inheritance",
                    "style " + styleName,
                    expectedBaseStyleName, newBaseStyleName, Read, Write);
            }
            finally { OfficeCom.Release(targetBase); OfficeCom.Release(style); }
        });

    [McpServerTool, Description(
        "Continue numbering from an existing previous Word list, using current " +
        "paragraph identity, exact text, original list type and template. " +
        "Native confirmation is required; adjacent numbering may change.")]
    public static string WordContinuePreviousList(
        int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, int expectedListType) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex is < 1 or > 10000 ||
                paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrWhiteSpace(expectedParagraphText) ||
                expectedParagraphText.Length > 5000 ||
                expectedListType is < 2 or > 5)
                return WordContext.Error("invalid_list", "Select an existing numbered paragraph.");
            object? paragraph = null, range = null, format = null, template = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                dynamic r = range;
                format = r.ListFormat;
                dynamic list = format;
                template = list.ListTemplate;
                int start = (int)r.Start, end = (int)r.End;
                bool Matches()
                {
                    try
                    {
                        return (int)r.Start == start && (int)r.End == end &&
                            WordContext.CleanText((string)r.Text, 5000) == expectedParagraphText &&
                            (int)list.ListType == expectedListType &&
                            (int)list.CanContinuePreviousList(template) != 0;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("list_cannot_continue",
                        "Paragraph changed or Word will not allow continuing the previous list.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Continue Word list numbering",
                    "paragraph " + paragraphIndex + " at offset " + start,
                    "Existing list segment", "Join previous compatible list numbering sequence"))
                    return WordContext.Error("cancelled", "User declined list continuation.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "List or document changed during confirmation.");
                list.ApplyListTemplate(ListTemplate: template, ContinuePreviousList: true);
                return Json(new { status = "invoked_unverified",
                    paragraphIndex, saved = false,
                    note = "Inspect resulting numbering in Word; adjacent list items may change." });
            }
            finally
            {
                OfficeCom.Release(template); OfficeCom.Release(format);
                OfficeCom.Release(range); OfficeCom.Release(paragraph);
            }
        });
}
