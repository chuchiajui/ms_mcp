using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Bounded Word-only inspection tools. All document access is subject to
/// the default-deny file allowlist in WordContext.
/// </summary>
[McpServerToolType]
public static class WordReadTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);
    private static int Limit(int count, int ceiling = 40) => Math.Clamp(count, 1, ceiling);

    [McpServerTool, Description("Read document structure, counts, read-only/protection/unsaved status for an allowlisted Word file.")]
    public static string WordOverview(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
            Json(new
            {
                name = (string)d.Name,
                saved = (bool)d.Saved,
                readOnly = (bool)d.ReadOnly,
                protectionType = (int)d.ProtectionType,
                paragraphs = (int)d.Paragraphs.Count,
                tables = (int)d.Tables.Count,
                sections = (int)d.Sections.Count,
                fields = (int)d.Fields.Count,
                hyperlinks = (int)d.Hyperlinks.Count,
                bookmarks = (int)d.Bookmarks.Count,
                footnotes = (int)d.Footnotes.Count,
                endnotes = (int)d.Endnotes.Count,
                comments = (int)d.Comments.Count,
                revisions = (int)d.Revisions.Count,
                inlineShapes = (int)d.InlineShapes.Count,
                contentControls = (int)d.ContentControls.Count,
                tablesOfContents = (int)d.TablesOfContents.Count
            }));

    [McpServerTool, Description("Read a capped plain-text span by Word document character offsets (not a full rich-text export).")]
    public static string WordReadTextSpan(int documentIndex, string expectedDocumentName,
        int start, int length = 2000) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (start < 0 || length < 1 || length > 10000)
                return WordContext.Error("invalid_range", "start must be nonnegative, length 1–10000.");
            object? content = null;
            object? span = null;
            try
            {
                content = d.Content;
                dynamic source = content;
                int availableEnd = (int)source.End;
                if (start > availableEnd)
                    return WordContext.Error("invalid_range", "Offset beyond the end of the document.");
                span = d.Range(start, Math.Min(availableEnd, start + length));
                dynamic range = span;
                return Json(new { start, end = (int)range.End, text = (string)range.Text,
                    reachedEnd = (int)range.End >= availableEnd });
            }
            finally { OfficeCom.Release(span); OfficeCom.Release(content); }
        });

    [McpServerTool, Description("Inspect Word paragraphs with their indices, style and text, capped at 40 paragraphs and 800 characters each.")]
    public static string WordListParagraphs(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Paragraphs.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid paragraph startIndex.");
            var list = new List<object>();
            int end = Math.Min(total, startIndex + Limit(pageSize) - 1);
            for (int i = startIndex; i <= end; i++)
            {
                object? para = null;
                object? range = null;
                try
                {
                    para = d.Paragraphs.Item(i);
                    dynamic p = para;
                    range = p.Range;
                    dynamic r = range;
                    list.Add(new { index = i, text = WordContext.CleanText((string)r.Text, 800),
                        start = (int)r.Start, end = (int)r.End,
                        style = Convert.ToString(p.Style) ?? "" });
                }
                finally { OfficeCom.Release(range); OfficeCom.Release(para); }
            }
            return Json(new { total, startIndex, paragraphs = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Inspect Word table structure and names, not the full cell matrix.")]
    public static string WordListTables(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Tables.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid table index.");
            var list = new List<object>();
            int end = Math.Min(total, startIndex + Limit(pageSize, 30) - 1);
            for (int i = startIndex; i <= end; i++)
            {
                object? obj = null;
                try
                {
                    obj = d.Tables.Item(i);
                    dynamic t = obj;
                    int? rows = null, columns = null;
                    try { rows = (int)t.Rows.Count; } catch { /* merged rows can prevent uniform indexing */ }
                    try { columns = (int)t.Columns.Count; } catch { /* merged cells */ }
                    list.Add(new { index = i, rows, columns,
                        title = WordContext.Short(Convert.ToString(t.Title), 150) });
                }
                finally { OfficeCom.Release(obj); }
            }
            return Json(new { total, tables = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Read one Word table cell text with table/row/column coordinates. Complex merged cells may be unsupported.")]
    public static string WordReadTableCell(int documentIndex, string expectedDocumentName,
        int tableIndex, int rowIndex, int columnIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (tableIndex < 1 || rowIndex < 1 || columnIndex < 1 ||
                tableIndex > (int)d.Tables.Count || rowIndex > 10000 || columnIndex > 1000)
                return WordContext.Error("invalid_index", "Invalid Word table cell index.");
            object? table = null;
            object? cell = null;
            object? range = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                cell = t.Cell(rowIndex, columnIndex);
                dynamic c = cell;
                range = c.Range;
                dynamic r = range;
                return Json(new { tableIndex, rowIndex, columnIndex,
                    text = WordContext.CleanText((string)r.Text, 2000) });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(cell); OfficeCom.Release(table); }
        });

    [McpServerTool, Description("Inspect section dimensions and page layout in points; caps results at 30 sections.")]
    public static string WordListSections(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 10) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Sections.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid section index.");
            int end = Math.Min(total, startIndex + Limit(pageSize, 30) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? section = null;
                object? setup = null;
                try
                {
                    section = d.Sections.Item(i);
                    dynamic s = section;
                    setup = s.PageSetup;
                    dynamic p = setup;
                    object? columns = null;
                    try
                    {
                        columns = p.TextColumns;
                        list.Add(new { index = i, orientation = (int)p.Orientation,
                            pageWidthPt = (double)p.PageWidth, pageHeightPt = (double)p.PageHeight,
                            topMarginPt = (double)p.TopMargin, bottomMarginPt = (double)p.BottomMargin,
                            leftMarginPt = (double)p.LeftMargin, rightMarginPt = (double)p.RightMargin,
                            gutterPt = (double)p.Gutter, headerDistancePt = (double)p.HeaderDistance,
                            footerDistancePt = (double)p.FooterDistance,
                            verticalAlignment = (int)p.VerticalAlignment,
                            sectionStart = (int)p.SectionStart,
                            columns = (int)((dynamic)columns).Count });
                    }
                    finally { OfficeCom.Release(columns); }
                }
                finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
            }
            return Json(new { total, sections = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("List Word style names and types in pages, capped at 50 styles per call.")]
    public static string WordListStyles(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 25) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Styles.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid style index.");
            int end = Math.Min(total, startIndex + Limit(pageSize, 50) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? style = null;
                try
                {
                    style = d.Styles.Item(i);
                    dynamic s = style;
                    list.Add(new { index = i, name = (string)s.NameLocal,
                        type = (int)s.Type, builtIn = (bool)s.BuiltIn });
                }
                finally { OfficeCom.Release(style); }
            }
            return Json(new { total, styles = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("List Word bookmarks and their starting offsets, capped at 40 per call.")]
    public static string WordListBookmarks(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 25) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Bookmarks.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid bookmark index.");
            int end = Math.Min(total, startIndex + Limit(pageSize) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? obj = null, span = null;
                try
                {
                    obj = d.Bookmarks.Item(i);
                    dynamic bookmark = obj;
                    span = bookmark.Range;
                    dynamic r = span;
                    list.Add(new { index = i, name = (string)bookmark.Name,
                        start = (int)r.Start, end = (int)r.End });
                }
                finally { OfficeCom.Release(span); OfficeCom.Release(obj); }
            }
            return Json(new { total, bookmarks = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("List hyperlinks and addresses from an explicitly allowed Word document.")]
    public static string WordListHyperlinks(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Hyperlinks.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid hyperlink index.");
            int end = Math.Min(total, startIndex + Limit(pageSize) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? obj = null;
                try
                {
                    obj = d.Hyperlinks.Item(i);
                    dynamic h = obj;
                    list.Add(new { index = i, text = WordContext.Short((string)h.TextToDisplay, 200),
                        address = WordContext.Short((string)h.Address, 500) });
                }
                finally { OfficeCom.Release(obj); }
            }
            return Json(new { total, links = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("List Word field codes and results, capped at 30 fields per call.")]
    public static string WordListFields(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 15) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Fields.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid field index.");
            int end = Math.Min(total, startIndex + Limit(pageSize, 30) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? item = null, code = null, result = null;
                try
                {
                    item = d.Fields.Item(i);
                    dynamic field = item;
                    code = field.Code;
                    result = field.Result;
                    list.Add(new { index = i, type = (int)field.Type,
                        codeStart = (int)((dynamic)code).Start, codeEnd = (int)((dynamic)code).End,
                        resultStart = (int)((dynamic)result).Start, resultEnd = (int)((dynamic)result).End,
                        code = WordContext.Short((string)((dynamic)code).Text, 300),
                        result = WordContext.Short((string)((dynamic)result).Text, 300) });
                }
                finally { OfficeCom.Release(code); OfficeCom.Release(result); OfficeCom.Release(item); }
            }
            return Json(new { total, fields = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Read a capped list of Word comments (may contain private reviewer names).")]
    public static string WordListComments(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 15) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Comments.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid comment index.");
            int end = Math.Min(total, startIndex + Limit(pageSize, 30) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? item = null, span = null;
                try
                {
                    item = d.Comments.Item(i);
                    dynamic comment = item;
                    span = comment.Range;
                    list.Add(new { index = i, author = WordContext.Short((string)comment.Author, 100),
                        text = WordContext.CleanText((string)((dynamic)span).Text, 500) });
                }
                finally { OfficeCom.Release(span); OfficeCom.Release(item); }
            }
            return Json(new { total, comments = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Inspect tracked revisions, their type and bounded text. Reveals edit metadata to the connected MCP client.")]
    public static string WordListRevisions(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 15) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.Revisions.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid revision index.");
            int end = Math.Min(total, startIndex + Limit(pageSize, 30) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? item = null, span = null;
                try
                {
                    item = d.Revisions.Item(i);
                    dynamic rev = item;
                    span = rev.Range;
                    list.Add(new { index = i, type = (int)rev.Type,
                        author = WordContext.Short((string)rev.Author, 100),
                        text = WordContext.CleanText((string)((dynamic)span).Text, 300) });
                }
                finally { OfficeCom.Release(span); OfficeCom.Release(item); }
            }
            return Json(new { total, revisions = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Inspect existing Word content controls, including type, title and tag.")]
    public static string WordListContentControls(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.ContentControls.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid content control index.");
            int end = Math.Min(total, startIndex + Limit(pageSize) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? control = null;
                try
                {
                    control = d.ContentControls.Item(i);
                    dynamic c = control;
                    list.Add(new { index = i, id = WordContext.Short((string)c.ID, 100),
                        title = WordContext.Short((string)c.Title, 150),
                        tag = WordContext.Short((string)c.Tag, 150), type = (int)c.Type });
                }
                finally { OfficeCom.Release(control); }
            }
            return Json(new { total, controls = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Inspect Word footnote and endnote text, limited to 20 entries.")]
    public static string WordListNotes(int documentIndex, string expectedDocumentName,
        string kind = "footnote", int startIndex = 1, int pageSize = 10) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (kind != "footnote" && kind != "endnote")
                return WordContext.Error("invalid_kind", "kind must be footnote or endnote.");
            dynamic collection = kind == "footnote" ? d.Footnotes : d.Endnotes;
            int total = (int)collection.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid note index.");
            int end = Math.Min(total, startIndex + Limit(pageSize, 20) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? item = null, range = null;
                try
                {
                    item = collection.Item(i);
                    dynamic note = item;
                    range = note.Range;
                    list.Add(new { index = i, text = WordContext.CleanText((string)((dynamic)range).Text, 500) });
                }
                finally { OfficeCom.Release(range); OfficeCom.Release(item); }
            }
            OfficeCom.Release(collection);
            return Json(new { kind, total, notes = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Inspect Word table-of-contents entries (up to 20 TOC objects, including bounded rendered text).")]
    public static string WordListToc(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int count = (int)d.TablesOfContents.Count;
            var list = new List<object>();
            for (int i = 1; i <= Math.Min(count, 20); i++)
            {
                object? toc = null, range = null;
                try
                {
                    toc = d.TablesOfContents.Item(i);
                    dynamic t = toc;
                    range = t.Range;
                    list.Add(new { index = i,
                        text = WordContext.CleanText((string)((dynamic)range).Text, 500) });
                }
                finally { OfficeCom.Release(range); OfficeCom.Release(toc); }
            }
            return Json(new { count, entries = list, truncated = count > 20 });
        });

    [McpServerTool, Description("Inspect Word inline images/shapes and dimensions, capped at 30.")]
    public static string WordListInlineShapes(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 15) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int total = (int)d.InlineShapes.Count;
            if (startIndex < 1 || startIndex > total + 1)
                return WordContext.Error("invalid_index", "Invalid inline shape index.");
            int end = Math.Min(total, startIndex + Limit(pageSize, 30) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= end; i++)
            {
                object? shape = null;
                try
                {
                    shape = d.InlineShapes.Item(i);
                    dynamic s = shape;
                    list.Add(new { index = i, type = (int)s.Type,
                        widthPt = (double)s.Width, heightPt = (double)s.Height });
                }
                finally { OfficeCom.Release(shape); }
            }
            return Json(new { total, inlineShapes = list, nextIndex = end < total ? end + 1 : (int?)null });
        });

    [McpServerTool, Description("Find plain literal text using Word's native Find object. Returns actual Word Range offsets rather than string indices. Searches at most 400,000 Word positions.")]
    public static string WordFindText(int documentIndex, string expectedDocumentName,
        string needle, bool matchCase = false, int maxMatches = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            // Word interprets ^p, ^t and similar as metacharacters even without
            // MatchWildcards. Refuse these instead of claiming literal matching.
            if (string.IsNullOrEmpty(needle) || needle.Length > 1000 ||
                needle.Contains('^') || needle.Contains('\r') || needle.Contains('\a'))
                return WordContext.Error("invalid_query", "Search text must be a plain 1–1000-character literal without Word ^ escapes or control marks.");
            object? content = null;
            try
            {
                content = d.Content;
                int docEnd = (int)((dynamic)content).End;
                int scanEnd = Math.Min(docEnd, 400000);
                int cursor = 0;
                int limit = Limit(maxMatches, 100);
                var matches = new List<object>();
                while (cursor < scanEnd && matches.Count < limit)
                {
                    object? range = null, find = null;
                    try
                    {
                        range = d.Range(cursor, scanEnd);
                        dynamic r = range;
                        find = r.Find;
                        dynamic f = find;
                        f.ClearFormatting();
                        f.Text = needle;
                        f.MatchCase = matchCase;
                        f.MatchWildcards = false;
                        f.MatchWholeWord = false;
                        f.Forward = true;
                        f.Wrap = 0; // wdFindStop, do not wrap to the document start
                        f.Format = false;
                        if (!(bool)f.Execute()) break;
                        int start = (int)r.Start;
                        int end = (int)r.End;
                        if (start < cursor || end > scanEnd || end <= start)
                            return WordContext.Error("invalid_find_range", "Word Find returned an invalid or non-progressing range.");
                        matches.Add(new { start, end, text = WordContext.Short((string)r.Text, 1000) });
                        cursor = end;
                    }
                    finally { OfficeCom.Release(find); OfficeCom.Release(range); }
                }
                return Json(new { matches, scannedWordPositionEnd = scanEnd,
                    scanTruncated = docEnd > scanEnd, resultLimited = matches.Count >= limit,
                    coordinateSystem = "Word Range.Start / Range.End" });
            }
            finally { OfficeCom.Release(content); }
        });
}
