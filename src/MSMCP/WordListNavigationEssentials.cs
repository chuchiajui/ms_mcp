using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Native Word numbered list indentation and paragraph navigation.
/// No file saving or interaction with the system clipboard.
/// </summary>
[McpServerToolType]
public static class WordListNavigationEssentials
{
    private static string F(double x) => x.ToString("0.###", CultureInfo.InvariantCulture);

    [McpServerTool, Description(
        "Inspect a Word paragraph's actual list type, level and level-template " +
        "number/text indentation in points. Read-only prerequisite for " +
        "WordSetListLevelIndents; results can change after document edits.")]
    public static string WordInspectListLevelIndents(
        int documentIndex, string expectedDocumentName, int paragraphIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (paragraphIndex is < 1 or > 10000 ||
                paragraphIndex > (int)d.Paragraphs.Count)
                return WordContext.Error("invalid_paragraph", "Select an existing paragraph.");
            object? paragraph = null, range = null, format = null;
            object? template = null, levels = null, level = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                dynamic r = range;
                format = r.ListFormat;
                dynamic list = format;
                int listType = (int)list.ListType;
                if (listType is < 2 or > 5)
                    return WordContext.Error("not_numbered_list",
                        "The paragraph does not have a supported bullet/number list template.");
                template = list.ListTemplate;
                levels = ((dynamic)template).ListLevels;
                int listLevel = (int)list.ListLevelNumber;
                if (listLevel is < 1 or > 9)
                    return WordContext.Error("invalid_list_level", "Word reported an unsupported list level.");
                level = ((dynamic)levels).Item(listLevel);
                dynamic lvl = level;
                return JsonSerializer.Serialize(new {
                    paragraphIndex, listType, listLevel,
                    text = WordContext.CleanText((string)r.Text, 5000),
                    numberPositionPt = (double)lvl.NumberPosition,
                    textPositionPt = (double)lvl.TextPosition,
                    note = "These positions are defined on the shared Word list template, not solely on this paragraph."
                });
            }
            finally
            {
                OfficeCom.Release(level); OfficeCom.Release(levels);
                OfficeCom.Release(template); OfficeCom.Release(format);
                OfficeCom.Release(range); OfficeCom.Release(paragraph);
            }
        });

    [McpServerTool, Description(
        "Change one existing numbered/bulleted Word list level's left indent " +
        "and text position (points). Requires exact old values, list type and " +
        "paragraph identity. A shared list template can affect other list items.")]
    public static string WordSetListLevelIndents(
        int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText,
        int expectedListType, int listLevel,
        double expectedNumberPositionPt, double expectedTextPositionPt,
        double newNumberPositionPt, double newTextPositionPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex is < 1 or > 10000 ||
                paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrWhiteSpace(expectedParagraphText) ||
                expectedParagraphText.Length > 5000 ||
                expectedListType is < 2 or > 5 || listLevel is < 1 or > 9 ||
                new[] { expectedNumberPositionPt, expectedTextPositionPt,
                        newNumberPositionPt, newTextPositionPt }
                    .Any(x => !double.IsFinite(x) || x < 0 || x > 700))
                return WordContext.Error("invalid_list_indent",
                    "Use a numbered/bulleted list level 1-9 with finite indent points 0-700.");
            object? paragraph = null, range = null, format = null;
            object? template = null, levels = null, level = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                dynamic r = range;
                format = r.ListFormat;
                dynamic list = format;
                template = list.ListTemplate;
                levels = ((dynamic)template).ListLevels;
                level = ((dynamic)levels).Item(listLevel);
                dynamic lvl = level;
                int start = (int)r.Start, end = (int)r.End;
                string Identity() => (int)r.Start == start && (int)r.End == end &&
                    WordContext.CleanText((string)r.Text, 5000) == expectedParagraphText &&
                    (int)list.ListType == expectedListType &&
                    (int)list.ListLevelNumber == listLevel
                    ? F((double)lvl.NumberPosition) + "|" + F((double)lvl.TextPosition)
                    : "[list identity changed]";
                string oldValue = F(expectedNumberPositionPt) + "|" +
                    F(expectedTextPositionPt);
                string newValue = F(newNumberPositionPt) + "|" +
                    F(newTextPositionPt);
                void Write()
                {
                    lvl.NumberPosition = (float)newNumberPositionPt;
                    lvl.TextPosition = (float)newTextPositionPt;
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Change Word list template level indentation",
                    "paragraph " + paragraphIndex + ", level " + listLevel +
                    " (shared template may affect other paragraphs)",
                    oldValue, newValue, Identity, Write);
            }
            finally
            {
                OfficeCom.Release(level); OfficeCom.Release(levels);
                OfficeCom.Release(template); OfficeCom.Release(format);
                OfficeCom.Release(range); OfficeCom.Release(paragraph);
            }
        });

    [McpServerTool, Description(
        "Show or hide Word's Navigation pane in the active Word window. " +
        "Requires exact current state and local Windows confirmation. " +
        "This modifies only the UI, not document content.")]
    public static string WordSetNavigationPane(
        int documentIndex, string expectedDocumentName,
        bool expectedVisible, bool newVisible) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            object? window = null, pane = null;
            try
            {
                window = d.ActiveWindow;
                pane = ((dynamic)window).NavigationPane;
                dynamic nav = pane;
                string Read() => (bool)nav.Visible ? "true" : "false";
                void Write() => nav.Visible = newVisible;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Change Word Navigation pane visibility",
                    "document " + expectedDocumentName,
                    expectedVisible ? "true" : "false",
                    newVisible ? "true" : "false", Read, Write);
            }
            finally { OfficeCom.Release(pane); OfficeCom.Release(window); }
        });
}
