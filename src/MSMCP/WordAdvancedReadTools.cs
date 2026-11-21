using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

[McpServerToolType]
public static class WordAdvancedReadTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    [McpServerTool, Description("Read selected built-in Word document properties (title, subject, author, keywords, dates, revision and document statistics). Some properties may be unset or unavailable.")]
    public static string WordReadDocumentProperties(int documentIndex,
        string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? properties = null;
            var result = new Dictionary<string, object?>();
            var selected = new (int index, string name)[] {
                (1, "title"), (2, "subject"), (3, "author"), (4, "keywords"),
                (5, "comments"), (6, "template"), (7, "lastAuthor"),
                (8, "revisionNumber"), (9, "applicationName"), (10, "lastPrintDate"),
                (11, "creationDate"), (12, "lastSaveTime"), (13, "totalEditingMinutes"),
                (14, "pages"), (15, "words"), (16, "characters"),
                (17, "security"), (18, "category"), (19, "format"),
                (20, "manager"), (21, "company"), (22, "bytes"),
                (23, "lines"), (24, "paragraphs"), (29, "hyperlinkBase"),
                (30, "charactersWithSpaces")
            };
            try
            {
                properties = d.BuiltInDocumentProperties;
                dynamic collection = properties;
                foreach (var item in selected)
                {
                    object? property = null;
                    try
                    {
                        property = collection.Item(item.index);
                        object? value = ((dynamic)property).Value;
                        result[item.name] = value switch
                        {
                            null => null,
                            DateTime date => date.ToString("O", CultureInfo.InvariantCulture),
                            string text => WordContext.Short(text, 1000),
                            bool or byte or short or int or long or float or double or decimal => value,
                            _ => WordContext.Short(Convert.ToString(value, CultureInfo.InvariantCulture), 1000)
                        };
                    }
                    catch { result[item.name] = null; }
                    finally { OfficeCom.Release(property); }
                }
                return Json(new { documentName = (string)d.Name, properties = result,
                    note = "Unset or unsupported built-in properties are returned as null." });
            }
            finally { OfficeCom.Release(properties); }
        });

    [McpServerTool, Description("Read Word document protection and write-state metadata without changing protection or accessing passwords.")]
    public static string WordReadDocumentProtection(int documentIndex,
        string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int protection = (int)d.ProtectionType;
            string protectionName = protection switch {
                -1 => "none", 0 => "allow_only_revisions", 1 => "allow_only_comments",
                2 => "allow_only_form_fields", 3 => "allow_only_reading",
                _ => "unknown"
            };
            return Json(new {
                protectionType = protection, protectionName,
                readOnly = (bool)d.ReadOnly,
                readOnlyRecommended = (bool)d.ReadOnlyRecommended,
                writeReserved = (bool)d.WriteReserved,
                hasOpenPassword = (bool)d.HasPassword,
                saved = (bool)d.Saved,
                note = "Password values are never read or returned."
            });
        });

    [McpServerTool, Description("Inspect Word header/footer text in one section (primary/first/even); does not modify document.")]
    public static string WordReadHeaderFooter(int documentIndex, string expectedDocumentName,
        int sectionIndex, string kind = "header", string variant = "primary") =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                (kind != "header" && kind != "footer"))
                return WordContext.Error("invalid_section", "Invalid section or header/footer kind.");
            int type = variant switch { "primary" => 1, "first" => 2, "even" => 3, _ => 0 };
            if (type == 0) return WordContext.Error("invalid_variant", "Use primary, first or even.");
            object? section = null, hf = null, range = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                dynamic s = section;
                hf = kind == "header" ? s.Headers.Item(type) : s.Footers.Item(type);
                dynamic h = hf;
                bool exists = (bool)h.Exists;
                if (!exists) return Json(new { sectionIndex, kind, variant, exists = false });
                range = h.Range;
                return Json(new { sectionIndex, kind, variant, exists = true,
                    text = WordContext.CleanText((string)((dynamic)range).Text, 3000),
                    linkToPrevious = (bool)h.LinkToPrevious });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(hf); OfficeCom.Release(section); }
        });

    [McpServerTool, Description("List tab stops for one paragraph, including position in points, alignment and leader. Use exact range and text for subsequent edits.")]
    public static string WordListParagraphTabStops(int documentIndex,
        string expectedDocumentName, int paragraphIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count)
                return WordContext.Error("invalid_index", "Invalid paragraph index.");
            object? paragraph = null, range = null, format = null, tabs = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                range = p.Range;
                dynamic r = range;
                format = r.ParagraphFormat;
                dynamic pf = format;
                tabs = pf.TabStops;
                dynamic collection = tabs;
                int count = (int)collection.Count;
                if (count > 100) return WordContext.Error("too_many_tab_stops", "Refusing to enumerate more than 100 tab stops.");
                var result = new List<object>();
                for (int i = 1; i <= count; i++)
                {
                    object? item = null;
                    try
                    {
                        item = collection.Item(i);
                        dynamic tab = item;
                        result.Add(new {
                            index = i, positionPt = (double)tab.Position,
                            alignment = (int)tab.Alignment, leader = (int)tab.Leader
                        });
                    }
                    finally { OfficeCom.Release(item); }
                }
                return Json(new {
                    paragraphIndex, start = (int)r.Start, end = (int)r.End,
                    text = WordContext.CleanText((string)r.Text, 3000),
                    tabStops = result, count
                });
            }
            finally
            {
                OfficeCom.Release(tabs); OfficeCom.Release(format);
                OfficeCom.Release(range); OfficeCom.Release(paragraph);
            }
        });

    [McpServerTool, Description("Inspect paragraph font, style, list and paragraph layout to supply exact expected values for subsequent edits.")]
    public static string WordInspectParagraph(int documentIndex, string expectedDocumentName,
        int paragraphIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count)
                return WordContext.Error("invalid_index", "Invalid paragraph index.");
            object? para = null, span = null, font = null, fmt = null, list = null, style = null, shading = null, borders = null;
            try
            {
                para = d.Paragraphs.Item(paragraphIndex);
                dynamic p = para;
                span = p.Range;
                dynamic r = span;
                font = r.Font;
                fmt = r.ParagraphFormat;
                list = r.ListFormat;
                style = r.Style;
                dynamic f = font, pf = fmt, lf = list, st = style;
                shading = pf.Shading;
                dynamic sh = shading;
                borders = pf.Borders;
                dynamic borderCollection = borders;
                var borderStates = new List<object>();
                foreach (int edge in new[] { -1, -2, -3, -4 })
                {
                    object? border = null;
                    try
                    {
                        border = borderCollection.Item(edge);
                        dynamic bd = border;
                        int width, color, visible;
                        try { width = (int)bd.LineWidth; } catch { width = int.MinValue; }
                        try { color = (int)bd.Color; } catch { color = int.MinValue; }
                        try { visible = (int)bd.Visible; } catch { visible = int.MinValue; }
                        borderStates.Add(new { edge, lineStyle = (int)bd.LineStyle,
                            lineWidth = width, color, visible });
                    }
                    catch { borderStates.Add(new { edge, unavailable = true }); }
                    finally { OfficeCom.Release(border); }
                }
                return Json(new {
                    paragraphIndex, text = WordContext.CleanText((string)r.Text, 3000),
                    start = (int)r.Start, end = (int)r.End,
                    style = (string)st.NameLocal,
                    font = new { name = (string)f.Name, size = (double)f.Size,
                        bold = (int)f.Bold, italic = (int)f.Italic,
                        underline = (int)f.Underline, color = (int)f.Color },
                    paragraph = new { alignment = (int)pf.Alignment,
                        leftIndentPt = (double)pf.LeftIndent, rightIndentPt = (double)pf.RightIndent,
                        beforePt = (double)pf.SpaceBefore, afterPt = (double)pf.SpaceAfter,
                        lineSpacingPt = (double)pf.LineSpacing,
                        firstLineIndentPt = (double)pf.FirstLineIndent,
                        keepWithNext = (int)pf.KeepWithNext,
                        keepTogether = (int)pf.KeepTogether,
                        pageBreakBefore = (int)pf.PageBreakBefore,
                        widowControl = (int)pf.WidowControl,
                        outlineLevel = (int)pf.OutlineLevel,
                        shadingColor = (int)sh.BackgroundPatternColor,
                        borders = borderStates },
                    list = new { type = (int)lf.ListType, level = (int)lf.ListLevelNumber }
                });
            }
            finally {
                OfficeCom.Release(borders); OfficeCom.Release(shading); OfficeCom.Release(style);
                OfficeCom.Release(list); OfficeCom.Release(fmt);
                OfficeCom.Release(font); OfficeCom.Release(span); OfficeCom.Release(para);
            }
        });

    [McpServerTool, Description("Inspect one Word style's type, name, based-on style and font metadata.")]
    public static string WordInspectStyle(int documentIndex, string expectedDocumentName,
        string styleName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (string.IsNullOrWhiteSpace(styleName) || styleName.Length > 150)
                return WordContext.Error("invalid_style", "Style name must be 1–150 characters.");
            object? style = null, font = null;
            try
            {
                style = d.Styles.Item(styleName);
                dynamic s = style;
                font = s.Font;
                dynamic f = font;
                return Json(new { name = (string)s.NameLocal, type = (int)s.Type,
                    builtIn = (bool)s.BuiltIn,
                    basedOn = Convert.ToString(s.BaseStyle),
                    font = new { name = (string)f.Name, size = (double)f.Size,
                        bold = (int)f.Bold, italic = (int)f.Italic } });
            }
            finally { OfficeCom.Release(font); OfficeCom.Release(style); }
        });

    [McpServerTool, Description("List Word math OMath objects and their source text in bounded batches.")]
    public static string WordListEquations(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 10) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int count = (int)d.OMaths.Count;
            if (startIndex < 1 || startIndex > count + 1)
                return WordContext.Error("invalid_index", "Invalid equation index.");
            int last = Math.Min(count, startIndex + Math.Clamp(pageSize, 1, 20) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= last; i++)
            {
                object? item = null, range = null;
                try
                {
                    item = d.OMaths.Item(i);
                    dynamic eq = item;
                    range = eq.Range;
                    dynamic r = range;
                    list.Add(new { index = i, text = WordContext.CleanText((string)r.Text, 600) });
                }
                finally { OfficeCom.Release(range); OfficeCom.Release(item); }
            }
            return Json(new { total = count, equations = list, nextIndex = last < count ? last + 1 : (int?)null });
        });

    [McpServerTool, Description("Inspect Word floating shapes and alternative text in bounded batches.")]
    public static string WordListFloatingShapes(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 10) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int count = (int)d.Shapes.Count;
            if (startIndex < 1 || startIndex > count + 1)
                return WordContext.Error("invalid_index", "Invalid floating shape index.");
            int last = Math.Min(count, startIndex + Math.Clamp(pageSize, 1, 20) - 1);
            var list = new List<object>();
            for (int i = startIndex; i <= last; i++)
            {
                object? item = null;
                try
                {
                    item = d.Shapes.Item(i);
                    dynamic shape = item;
                    list.Add(new { index = i, name = WordContext.Short((string)shape.Name, 120),
                        type = (int)shape.Type,
                        altText = WordContext.Short((string)shape.AlternativeText, 250),
                        widthPt = (double)shape.Width, heightPt = (double)shape.Height });
                }
                finally { OfficeCom.Release(item); }
            }
            return Json(new { total = count, shapes = list, nextIndex = last < count ? last + 1 : (int?)null });
        });

    [McpServerTool, Description("Inspect a Word content control's editable properties and bounded plain text.")]
    public static string WordInspectContentControl(int documentIndex, string expectedDocumentName,
        int controlIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (controlIndex < 1 || controlIndex > (int)d.ContentControls.Count)
                return WordContext.Error("invalid_index", "Invalid content control index.");
            object? obj = null, span = null;
            try
            {
                obj = d.ContentControls.Item(controlIndex);
                dynamic c = obj;
                span = c.Range;
                dynamic r = span;
                return Json(new { controlIndex, id = (string)c.ID,
                    title = WordContext.Short((string)c.Title, 150),
                    tag = WordContext.Short((string)c.Tag, 150),
                    type = (int)c.Type, lockContentControl = (bool)c.LockContentControl,
                    lockContents = (bool)c.LockContents,
                    text = WordContext.CleanText((string)r.Text, 2000) });
            }
            finally { OfficeCom.Release(span); OfficeCom.Release(obj); }
        });

    [McpServerTool, Description("Inspect Word proofing counts and language of the first paragraph, without triggering correction.")]
    public static string WordProofingOverview(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? para = null, range = null;
            try
            {
                int language = 0;
                if ((int)d.Paragraphs.Count > 0)
                {
                    para = d.Paragraphs.Item(1);
                    dynamic p = para;
                    range = p.Range;
                    language = (int)((dynamic)range).LanguageID;
                }
                return Json(new { spellingErrors = (int)d.SpellingErrors.Count,
                    grammaticalErrors = (int)d.GrammaticalErrors.Count,
                    firstParagraphLanguageId = language,
                    note = "Word proofing may run asynchronously; counts can change." });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(para); }
        });

    [McpServerTool, Description("Inspect Word's current view type and zoom percentage (read-only UI information).")]
    public static string WordReadView(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? window = null, view = null, zoom = null;
            try
            {
                window = d.ActiveWindow;
                dynamic w = window;
                view = w.View;
                dynamic v = view;
                zoom = v.Zoom;
                return Json(new { viewType = (int)v.Type,
                    zoomPercent = (int)((dynamic)zoom).Percentage });
            }
            finally { OfficeCom.Release(zoom); OfficeCom.Release(view); OfficeCom.Release(window); }
        });
}
