using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Selected, individually reviewed Word editing operations. All operations
/// require: explicit path scope, opt-in write env var, matching old value,
/// native Windows Yes/No confirmation, and post-mutation verification.
/// No tool saves the original Word document.
/// </summary>
[McpServerToolType]
public static class WordWriteTools
{
    private static string Json(object obj) => JsonSerializer.Serialize(obj);
    private static string Numeric(double value) => value.ToString("0.##", CultureInfo.InvariantCulture);
    private static string F(double value) => Numeric(value);

    [McpServerTool, Description("Replace an exact Word character range by start/length and expected original content, with local approval. Formatting may change.")]
    public static string WordReplaceTextSpan(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string replacementText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || expectedText is null || replacementText is null ||
                expectedText.Length > 5000 || replacementText.Length > 5000 ||
                expectedText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                replacementText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_range", "Offset must be nonnegative and text size <=5000.");
            object? content = null, range = null;
            try
            {
                content = d.Content;
                int end = (int)((dynamic)content).End;
                if (start + expectedText.Length >= end) // avoid the final paragraph terminator
                    return WordContext.Error("invalid_range", "Refusing to modify the final paragraph mark.");
                range = d.Range(start, start + expectedText.Length);
                dynamic r = range;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Replace selected Word text", $"char {start}", expectedText,
                    replacementText, () => (string)r.Text, () => r.Text = replacementText);
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(content); }
        });

    [McpServerTool, Description("Set a paragraph's Word Font property: bold, italic, underline, size, name or color. Requires expected paragraph text and old property value.")]
    public static string WordSetFont(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, string property,
        string expectedValue, string newValue) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count)
                return WordContext.Error("invalid_index", "Paragraph index is unavailable.");
            if (!ValidFont(property, newValue))
                return WordContext.Error("invalid_format", "Unsupported font property or value.");
            object? para = null, span = null, font = null;
            try
            {
                para = d.Paragraphs.Item(paragraphIndex);
                dynamic p = para;
                span = p.Range;
                dynamic r = span;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                font = r.Font;
                dynamic f = font;
                string Read() => WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText
                    ? FontValue(f, property) : "[paragraph changed]";
                void Write() => SetFontValue(f, property, newValue);
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Set Word font " + property,
                    $"paragraph {paragraphIndex}", expectedValue, newValue, Read, Write);
            }
            finally { OfficeCom.Release(font); OfficeCom.Release(span); OfficeCom.Release(para); }
        });

    [McpServerTool, Description("Change a paragraph formatting property: alignment, left/right indent, spacing before/after, line spacing or keepWithNext. Uses points for measurements.")]
    public static string WordSetParagraphFormat(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, string property,
        string expectedValue, string newValue) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                !ValidParagraph(property, newValue))
                return WordContext.Error("invalid_format", "Invalid paragraph or formatting setting.");
            object? para = null, span = null, fmt = null;
            try
            {
                para = d.Paragraphs.Item(paragraphIndex);
                dynamic p = para;
                span = p.Range;
                dynamic r = span;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                fmt = r.ParagraphFormat;
                dynamic v = fmt;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Set Word paragraph " + property,
                    $"paragraph {paragraphIndex}", expectedValue, newValue,
                    () => WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText
                        ? ParagraphValue(v, property) : "[paragraph changed]",
                    () => SetParagraphValue(v, property, newValue));
            }
            finally { OfficeCom.Release(fmt); OfficeCom.Release(span); OfficeCom.Release(para); }
        });

    [McpServerTool, Description(
        "Set one paragraph's shading background color using Word WdColor integer values. " +
        "Checks exact paragraph text and old color; local approval required.")]
    public static string WordSetParagraphShadingColor(int documentIndex,
        string expectedDocumentName, int paragraphIndex, string expectedParagraphText,
        int expectedColor, int newColor) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                expectedParagraphText is null || expectedParagraphText.Length > 20000 ||
                !ValidWordColor(expectedColor) || !ValidWordColor(newColor))
                return WordContext.Error("invalid_shading", "Invalid paragraph or WdColor value.");
            object? paragraph = null, range = null, format = null, shading = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                range = p.Range;
                dynamic r = range;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                format = r.ParagraphFormat;
                shading = ((dynamic)format).Shading;
                dynamic sh = shading;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word paragraph shading color", $"paragraph {paragraphIndex}",
                    expectedColor.ToString(CultureInfo.InvariantCulture),
                    newColor.ToString(CultureInfo.InvariantCulture),
                    () => WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText
                        ? Convert.ToString((int)sh.BackgroundPatternColor, CultureInfo.InvariantCulture) ?? ""
                        : "[paragraph changed]",
                    () => sh.BackgroundPatternColor = newColor);
            }
            finally
            {
                OfficeCom.Release(shading); OfficeCom.Release(format);
                OfficeCom.Release(range); OfficeCom.Release(paragraph);
            }
        });

    [McpServerTool, Description(
        "Add one Word paragraph tab stop by position in points, alignment (0–4) and leader (0–5). " +
        "Checks exact paragraph range, text and existing tab-stop count; local approval required.")]
    public static string WordAddParagraphTabStop(int documentIndex,
        string expectedDocumentName, int paragraphIndex,
        int expectedParagraphStart, int expectedParagraphEnd, string expectedParagraphText,
        int expectedTabStopCount, double positionPt, int alignment, int leader) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                expectedParagraphStart < 0 || expectedParagraphEnd < expectedParagraphStart ||
                expectedParagraphText is null || expectedParagraphText.Length > 20000 ||
                expectedTabStopCount is < 0 or > 100 ||
                !double.IsFinite(positionPt) || positionPt is < 1 or > 2000 ||
                alignment is < 0 or > 4 || leader is < 0 or > 5)
                return WordContext.Error("invalid_tab_stop", "Invalid paragraph, position, alignment, leader or count.");
            object? paragraph = null, range = null, format = null, tabs = null, added = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                range = p.Range;
                dynamic r = range;
                format = r.ParagraphFormat;
                tabs = ((dynamic)format).TabStops;
                dynamic collection = tabs;
                bool HasPosition()
                {
                    int count = (int)collection.Count;
                    for (int i = 1; i <= count; i++)
                    {
                        object? item = null;
                        try
                        {
                            item = collection.Item(i);
                            if (Math.Abs((double)((dynamic)item).Position - positionPt) <= 0.05)
                                return true;
                        }
                        finally { OfficeCom.Release(item); }
                    }
                    return false;
                }
                bool Matches() => (int)r.Start == expectedParagraphStart &&
                    (int)r.End == expectedParagraphEnd &&
                    WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText &&
                    (int)collection.Count == expectedTabStopCount;
                if (!Matches()) return WordContext.Error("edit_conflict", "Paragraph range, text or tab-stop count changed.");
                if (HasPosition())
                    return WordContext.Error("tab_stop_exists", "A tab stop already exists at this position.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Add Word paragraph tab stop",
                    $"paragraph {paragraphIndex} at {F(positionPt)} pt",
                    $"{expectedTabStopCount} existing tab stops",
                    $"position {F(positionPt)} pt, alignment {alignment}, leader {leader}"))
                    return WordContext.Error("cancelled", "User declined tab stop insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if (!Matches() || HasPosition())
                    return WordContext.Error("edit_conflict", "Paragraph or tab stops changed during confirmation.");
                added = collection.Add(positionPt, alignment, leader);
                bool verified = (int)collection.Count == expectedTabStopCount + 1 && HasPosition();
                return Json(new { status = verified ? "applied" : "verification_failed",
                    count = (int)collection.Count, positionPt, alignment, leader,
                    savedByMsmcp = false, automaticRollback = false });
            }
            finally
            {
                OfficeCom.Release(added); OfficeCom.Release(tabs);
                OfficeCom.Release(format); OfficeCom.Release(range);
                OfficeCom.Release(paragraph);
            }
        });

    [McpServerTool, Description(
        "Set one paragraph's top/left/bottom/right border line style. Keeps existing width and color; " +
        "requires exact paragraph text and old line style, followed by local Windows confirmation.")]
    public static string WordSetParagraphBorderLineStyle(int documentIndex,
        string expectedDocumentName, int paragraphIndex, string expectedParagraphText,
        int edge, int expectedLineStyle, int newLineStyle) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                expectedParagraphText is null || expectedParagraphText.Length > 20000 ||
                edge is not (-1 or -2 or -3 or -4) ||
                !ValidBorderLineStyle(expectedLineStyle) || !ValidBorderLineStyle(newLineStyle))
                return WordContext.Error("invalid_paragraph_border", "Invalid paragraph, edge or line style.");
            object? paragraph = null, range = null, format = null, borders = null, border = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                range = p.Range;
                dynamic r = range;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                format = r.ParagraphFormat;
                borders = ((dynamic)format).Borders;
                border = ((dynamic)borders).Item(edge);
                dynamic bd = border;
                string Read() => WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText
                    ? Convert.ToString((int)bd.LineStyle, CultureInfo.InvariantCulture) ?? ""
                    : "[paragraph changed]";
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word paragraph border line style", $"paragraph {paragraphIndex}, edge {edge}",
                    expectedLineStyle.ToString(CultureInfo.InvariantCulture),
                    newLineStyle.ToString(CultureInfo.InvariantCulture), Read,
                    () => bd.LineStyle = newLineStyle);
            }
            catch
            {
                return WordContext.Error("paragraph_border_unavailable", "Word could not access or update this paragraph border.");
            }
            finally
            {
                OfficeCom.Release(border); OfficeCom.Release(borders);
                OfficeCom.Release(format); OfficeCom.Release(range);
                OfficeCom.Release(paragraph);
            }
        });

    private static bool ValidBorderLineStyle(int value) =>
        value is 0 or 1 or 2 or 3 or 4 or 5 or 6 or 7 or 8 or 12 or 13;

    [McpServerTool, Description("Change a paragraph's Word style by name after checking expected existing style and paragraph text.")]
    public static string WordSetParagraphStyle(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText,
        string expectedStyleName, string newStyleName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrWhiteSpace(newStyleName) || newStyleName.Length > 150)
                return WordContext.Error("invalid_style", "Invalid paragraph or style name.");
            object? para = null, span = null, newStyle = null;
            try
            {
                para = d.Paragraphs.Item(paragraphIndex);
                dynamic p = para;
                span = p.Range;
                dynamic r = span;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                newStyle = d.Styles.Item(newStyleName);
                dynamic target = newStyle;
                string finalName = (string)target.NameLocal;
                string Read()
                {
                    object? original = null;
                    try
                    {
                        original = r.Style;
                        dynamic current = original;
                        return (string)current.NameLocal;
                    }
                    finally { OfficeCom.Release(original); }
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Set Word paragraph style",
                    $"paragraph {paragraphIndex}", expectedStyleName, finalName,
                    () => WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText
                        ? Read() : "[paragraph changed]",
                    () => r.Style = target);
            }
            finally { OfficeCom.Release(newStyle); OfficeCom.Release(span); OfficeCom.Release(para); }
        });

    [McpServerTool, Description("Replace the text in one Word table cell, checking old text; merged-cell layouts may be unsupported.")]
    public static string WordSetTableCellText(int documentIndex, string expectedDocumentName,
        int tableIndex, int rowIndex, int columnIndex, string expectedText, string newText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                rowIndex < 1 || columnIndex < 1 || rowIndex > 10000 || columnIndex > 1000 ||
                expectedText is null || newText is null ||
                newText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_cell", "Invalid table coordinates or text.");
            object? table = null, cell = null, span = null, duplicate = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                cell = t.Cell(rowIndex, columnIndex);
                dynamic c = cell;
                span = c.Range;
                dynamic full = span;
                duplicate = full.Duplicate;
                dynamic r = duplicate;
                r.End = (int)r.End - 2; // exclude Word cell end marks CR + BEL
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Replace Word table cell",
                    $"table {tableIndex}, cell ({rowIndex},{columnIndex})",
                    expectedText, newText, () => (string)r.Text, () => r.Text = newText);
            }
            finally
            {
                OfficeCom.Release(duplicate); OfficeCom.Release(span);
                OfficeCom.Release(cell); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description("Change a Word section's top/bottom/left/right margin or page width/height in points, after matching the expected old value.")]
    public static string WordSetPageDimension(int documentIndex, string expectedDocumentName,
        int sectionIndex, string property, double expectedPoints, double newPoints) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                newPoints < 0 || newPoints > 2000 ||
                !double.IsFinite(expectedPoints) || !double.IsFinite(newPoints) ||
                !PageProperties.Contains(property))
                return WordContext.Error("invalid_page_dimension", "Invalid section or point measurement.");
            object? section = null, setup = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                dynamic s = section;
                setup = s.PageSetup;
                dynamic p = setup;
                string before = Numeric(PageValue(p, property));
                string expected = Numeric(expectedPoints);
                string next = Numeric(newPoints);
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Change Word page setup " + property,
                    $"section {sectionIndex}", expected, next,
                    () => Numeric(PageValue(p, property)),
                    () => SetPageValue(p, property, newPoints));
            }
            finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
        });

    [McpServerTool, Description("Set vertical page alignment for one section: 0=top, 1=center, 2=justify, 3=bottom. Checks old value and requires local approval.")]
    public static string WordSetSectionVerticalAlignment(int documentIndex,
        string expectedDocumentName, int sectionIndex, int expectedAlignment, int newAlignment) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                expectedAlignment is < 0 or > 3 || newAlignment is < 0 or > 3)
                return WordContext.Error("invalid_vertical_alignment", "Vertical alignment must be 0=top, 1=center, 2=justify or 3=bottom.");
            object? section = null, setup = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                dynamic p = setup;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word section vertical alignment", $"section {sectionIndex}",
                    expectedAlignment.ToString(CultureInfo.InvariantCulture),
                    newAlignment.ToString(CultureInfo.InvariantCulture),
                    () => Convert.ToString((int)p.VerticalAlignment, CultureInfo.InvariantCulture) ?? "",
                    () => p.VerticalAlignment = newAlignment);
            }
            finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
        });

    [McpServerTool, Description("Set the section break mode before a section: 0=continuous, 1=new column, 2=next page, 3=even page, 4=odd page. Section 1 has no preceding break and is refused.")]
    public static string WordSetSectionStartMode(int documentIndex,
        string expectedDocumentName, int sectionIndex, int expectedMode, int newMode) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 2 || sectionIndex > (int)d.Sections.Count ||
                expectedMode is < 0 or > 4 || newMode is < 0 or > 4)
                return WordContext.Error("invalid_section_start", "Use section 2+ and modes 0–4; section 1 has no preceding section break.");
            object? section = null, setup = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                dynamic p = setup;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Change Word section start mode", $"section {sectionIndex}",
                    expectedMode.ToString(CultureInfo.InvariantCulture),
                    newMode.ToString(CultureInfo.InvariantCulture),
                    () => Convert.ToString((int)p.SectionStart, CultureInfo.InvariantCulture) ?? "",
                    () => p.SectionStart = newMode);
            }
            finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
        });

    [McpServerTool, Description("Set equal-width text columns for one section, 1–12 columns. Checks old column count and requires local approval; layout and pagination may reflow.")]
    public static string WordSetSectionColumnCount(int documentIndex,
        string expectedDocumentName, int sectionIndex, int expectedColumnCount, int newColumnCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                expectedColumnCount is < 1 or > 12 || newColumnCount is < 1 or > 12)
                return WordContext.Error("invalid_column_count", "Section column count must be between 1 and 12.");
            object? section = null, setup = null, columns = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                columns = ((dynamic)setup).TextColumns;
                dynamic tc = columns;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word section text columns", $"section {sectionIndex}",
                    expectedColumnCount.ToString(CultureInfo.InvariantCulture),
                    newColumnCount.ToString(CultureInfo.InvariantCulture),
                    () => Convert.ToString((int)tc.Count, CultureInfo.InvariantCulture) ?? "",
                    () => tc.SetCount(newColumnCount));
            }
            finally
            {
                OfficeCom.Release(columns); OfficeCom.Release(setup); OfficeCom.Release(section);
            }
        });

    [McpServerTool, Description("Set Word section page orientation: portrait (0) or landscape (1) with old-value check and native confirmation.")]
    public static string WordSetPageOrientation(int documentIndex, string expectedDocumentName,
        int sectionIndex, int expectedOrientation, int newOrientation) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                expectedOrientation is < 0 or > 1 || newOrientation is < 0 or > 1)
                return WordContext.Error("invalid_orientation", "Orientation is 0=portrait or 1=landscape.");
            object? section = null, setup = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                dynamic s = section;
                setup = s.PageSetup;
                dynamic p = setup;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Set Word page orientation",
                    $"section {sectionIndex}",
                    expectedOrientation.ToString(), newOrientation.ToString(),
                    () => Convert.ToString((int)p.Orientation) ?? "",
                    () => p.Orientation = newOrientation);
            }
            finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
        });

    [McpServerTool, Description("Set the Word Track Changes flag after checking its current state; does not accept or reject revisions.")]
    public static string WordSetTrackChanges(int documentIndex, string expectedDocumentName,
        bool expectedEnabled, bool newEnabled) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            string expected = expectedEnabled ? "true" : "false";
            string next = newEnabled ? "true" : "false";
            return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Toggle Word Track Changes",
                "document-level setting", expected, next,
                () => ((bool)d.TrackRevisions) ? "true" : "false",
                () => d.TrackRevisions = newEnabled);
        });

    [McpServerTool, Description("Add a named bookmark around an existing exact Word text range; refuses a duplicate bookmark or changed source text.")]
    public static string WordAddBookmark(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string bookmarkName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || expectedText is null || expectedText.Length > 5000 ||
                bookmarkName is null || !Regex.IsMatch(bookmarkName, @"^[A-Za-z][A-Za-z0-9_]{0,39}$",
                    RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(250)))
                return WordContext.Error("invalid_bookmark", "Bookmark name must start with a letter and contain at most 40 letters/digits/underscores.");
            if ((bool)d.Bookmarks.Exists(bookmarkName))
                return WordContext.Error("already_exists", "Bookmark already exists.");
            object? span = null, content = null, bookmark = null;
            try
            {
                content = d.Content;
                if (start + expectedText.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Range exceeds document content.");
                span = d.Range(start, start + expectedText.Length);
                dynamic r = span;
                if ((string)r.Text != expectedText)
                    return WordContext.Error("edit_conflict", "Text at selected range does not match.");
                string originalFullPath = (string)d.FullName;
                if (!WordContext.Approve("Insert bookmark " + bookmarkName, $"offset {start}",
                    "No bookmark", bookmarkName))
                    return WordContext.Error("cancelled", "User declined Word bookmark insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalFullPath))
                    return WordContext.Error("scope_changed", "Word document identity, permission or write opt-in changed during local confirmation.");
                if ((bool)d.Bookmarks.Exists(bookmarkName) || (string)r.Text != expectedText)
                    return WordContext.Error("edit_conflict", "Document changed during confirmation.");
                bookmark = d.Bookmarks.Add(bookmarkName, span);
                if (!(bool)d.Bookmarks.Exists(bookmarkName))
                    return WordContext.Error("verification_failed", "Bookmark was not found after insertion.");
                return Json(new { status = "applied", saved = false, bookmarkName });
            }
            finally { OfficeCom.Release(bookmark); OfficeCom.Release(span); OfficeCom.Release(content); }
        });

    [McpServerTool, Description("Add a review comment to a selected exact text range after a native Windows confirmation; comment author is Word's current identity.")]
    public static string WordAddComment(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string commentText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || expectedText is null || expectedText.Length > 5000 ||
                string.IsNullOrWhiteSpace(commentText) || commentText.Length > 2000)
                return WordContext.Error("invalid_comment", "Comment must contain 1–2000 characters.");
            object? range = null, content = null, comment = null;
            try
            {
                content = d.Content;
                if (start + expectedText.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Invalid comment anchor.");
                range = d.Range(start, start + expectedText.Length);
                dynamic r = range;
                if ((string)r.Text != expectedText)
                    return WordContext.Error("edit_conflict", "Anchor text changed.");
                int originalCount = (int)d.Comments.Count;
                string originalFullPath = (string)d.FullName;
                if (!WordContext.Approve("Add Word review comment", $"offset {start}",
                    "(none)", commentText))
                    return WordContext.Error("cancelled", "User declined adding comment.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalFullPath))
                    return WordContext.Error("scope_changed", "Word document identity, permission or write opt-in changed during local confirmation.");
                if ((string)r.Text != expectedText || originalCount != (int)d.Comments.Count)
                    return WordContext.Error("edit_conflict", "Comment anchor or comment collection changed.");
                comment = d.Comments.Add(range, commentText);
                if ((int)d.Comments.Count <= originalCount)
                    return WordContext.Error("verification_failed", "Comment count did not increase.");
                return Json(new { status = "applied", saved = false, commentCount = (int)d.Comments.Count });
            }
            finally { OfficeCom.Release(comment); OfficeCom.Release(range); OfficeCom.Release(content); }
        });

    [McpServerTool, Description("Update an existing Word table of contents after manual Windows approval. Field results may change and are not automatically reversible.")]
    public static string WordUpdateToc(int documentIndex, string expectedDocumentName,
        int tocIndex, string expectedCurrentText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tocIndex < 1 || tocIndex > (int)d.TablesOfContents.Count ||
                expectedCurrentText is null || expectedCurrentText.Length > 8000)
                return WordContext.Error("invalid_toc", "Invalid table-of-contents index or old text.");
            object? toc = null, range = null;
            try
            {
                toc = d.TablesOfContents.Item(tocIndex);
                dynamic t = toc;
                range = t.Range;
                dynamic r = range;
                if ((string)r.Text != expectedCurrentText)
                    return WordContext.Error("edit_conflict", "TOC content changed.");
                string originalFullPath = (string)d.FullName;
                if (!WordContext.Approve("Update Word table of contents",
                    $"TOC {tocIndex}", WordContext.Short(expectedCurrentText, 300),
                    "Rebuild table of contents and page numbers"))
                    return WordContext.Error("cancelled", "User declined TOC update.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalFullPath))
                    return WordContext.Error("scope_changed", "Word document identity, permission or write opt-in changed during local confirmation.");
                if ((string)r.Text != expectedCurrentText)
                    return WordContext.Error("edit_conflict", "TOC changed while waiting for confirmation.");
                t.Update();
                return Json(new { status = "applied", saved = false, automaticRollback = false,
                    note = "Inspect TOC field results and save/discard manually." });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(toc); }
        });

    private static readonly HashSet<string> PageProperties = new(StringComparer.Ordinal)
    { "TopMargin", "BottomMargin", "LeftMargin", "RightMargin", "PageWidth", "PageHeight",
      "Gutter", "HeaderDistance", "FooterDistance" };

    private static double PageValue(dynamic p, string property) => property switch
    {
        "TopMargin" => (double)p.TopMargin,
        "BottomMargin" => (double)p.BottomMargin,
        "LeftMargin" => (double)p.LeftMargin,
        "RightMargin" => (double)p.RightMargin,
        "PageWidth" => (double)p.PageWidth,
        "PageHeight" => (double)p.PageHeight,
        "Gutter" => (double)p.Gutter,
        "HeaderDistance" => (double)p.HeaderDistance,
        "FooterDistance" => (double)p.FooterDistance,
        _ => throw new ArgumentException("Unsupported page property.")
    };
    private static void SetPageValue(dynamic p, string property, double value)
    {
        switch (property)
        {
            case "TopMargin": p.TopMargin = value; break;
            case "BottomMargin": p.BottomMargin = value; break;
            case "LeftMargin": p.LeftMargin = value; break;
            case "RightMargin": p.RightMargin = value; break;
            case "PageWidth": p.PageWidth = value; break;
            case "PageHeight": p.PageHeight = value; break;
            case "Gutter": p.Gutter = value; break;
            case "HeaderDistance": p.HeaderDistance = value; break;
            case "FooterDistance": p.FooterDistance = value; break;
            default: throw new ArgumentException("Unsupported page property.");
        }
    }

    private static bool ValidWordColor(int value) =>
        value == -16777216 || value is >= 0 and <= 16777215;

    private static bool ValidFont(string property, string value) => property switch
    {
        "Bold" or "Italic" => value is "-1" or "0",
        "Underline" => int.TryParse(value, out int underline) && underline is >= 0 and <= 20,
        "Size" => double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture,
            out double size) && double.IsFinite(size) && size is >= 1 and <= 200,
        "Name" => !string.IsNullOrWhiteSpace(value) && value.Length <= 100,
        "Color" => int.TryParse(value, out _),
        _ => false
    };

    private static string FontValue(dynamic f, string property) => property switch
    {
        "Bold" => Convert.ToString((int)f.Bold) ?? "",
        "Italic" => Convert.ToString((int)f.Italic) ?? "",
        "Underline" => Convert.ToString((int)f.Underline) ?? "",
        "Size" => Numeric((double)f.Size),
        "Name" => (string)f.Name,
        "Color" => Convert.ToString((int)f.Color) ?? "",
        _ => throw new ArgumentException("Unsupported font property.")
    };
    private static void SetFontValue(dynamic f, string property, string value)
    {
        switch (property)
        {
            case "Bold": f.Bold = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "Italic": f.Italic = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "Underline": f.Underline = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "Size": f.Size = double.Parse(value, CultureInfo.InvariantCulture); break;
            case "Name": f.Name = value; break;
            case "Color": f.Color = int.Parse(value, CultureInfo.InvariantCulture); break;
            default: throw new ArgumentException("Unsupported font property.");
        }
    }

    private static bool ValidParagraph(string property, string value) => property switch
    {
        "Alignment" => int.TryParse(value, out int alignment) && alignment is >= 0 and <= 3,
        "LeftIndent" or "RightIndent" or "SpaceBefore" or "SpaceAfter" or "LineSpacing" =>
            double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture,
                out double points) && double.IsFinite(points) && points is >= 0 and <= 2000,
        "KeepWithNext" or "KeepTogether" or "PageBreakBefore" or "WidowControl" =>
            value is "-1" or "0",
        "FirstLineIndent" => double.TryParse(value, NumberStyles.Float,
            CultureInfo.InvariantCulture, out double firstLine) &&
            double.IsFinite(firstLine) && firstLine is >= -1000 and <= 1000,
        "OutlineLevel" => int.TryParse(value, out int outline) && outline is >= 1 and <= 10,
        _ => false
    };

    private static string ParagraphValue(dynamic p, string property) => property switch
    {
        "Alignment" => Convert.ToString((int)p.Alignment) ?? "",
        "LeftIndent" => Numeric((double)p.LeftIndent),
        "RightIndent" => Numeric((double)p.RightIndent),
        "SpaceBefore" => Numeric((double)p.SpaceBefore),
        "SpaceAfter" => Numeric((double)p.SpaceAfter),
        "LineSpacing" => Numeric((double)p.LineSpacing),
        "KeepWithNext" => Convert.ToString((int)p.KeepWithNext) ?? "",
        "FirstLineIndent" => Numeric((double)p.FirstLineIndent),
        "KeepTogether" => Convert.ToString((int)p.KeepTogether) ?? "",
        "PageBreakBefore" => Convert.ToString((int)p.PageBreakBefore) ?? "",
        "WidowControl" => Convert.ToString((int)p.WidowControl) ?? "",
        "OutlineLevel" => Convert.ToString((int)p.OutlineLevel) ?? "",
        _ => throw new ArgumentException("Unsupported paragraph property.")
    };

    private static void SetParagraphValue(dynamic p, string property, string value)
    {
        switch (property)
        {
            case "Alignment": p.Alignment = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "LeftIndent": p.LeftIndent = double.Parse(value, CultureInfo.InvariantCulture); break;
            case "RightIndent": p.RightIndent = double.Parse(value, CultureInfo.InvariantCulture); break;
            case "SpaceBefore": p.SpaceBefore = double.Parse(value, CultureInfo.InvariantCulture); break;
            case "SpaceAfter": p.SpaceAfter = double.Parse(value, CultureInfo.InvariantCulture); break;
            case "LineSpacing": p.LineSpacing = double.Parse(value, CultureInfo.InvariantCulture); break;
            case "KeepWithNext": p.KeepWithNext = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "FirstLineIndent": p.FirstLineIndent = double.Parse(value, CultureInfo.InvariantCulture); break;
            case "KeepTogether": p.KeepTogether = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "PageBreakBefore": p.PageBreakBefore = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "WidowControl": p.WidowControl = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "OutlineLevel": p.OutlineLevel = int.Parse(value, CultureInfo.InvariantCulture); break;
            default: throw new ArgumentException("Unsupported paragraph property.");
        }
    }
}
