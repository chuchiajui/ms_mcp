using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Native, document-owned Word list templates only. Never changes list galleries.</summary>
[McpServerToolType]
public static class WordAdvancedListTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);
    private static bool SafeName(string? s) =>
        !string.IsNullOrWhiteSpace(s) && s.Length <= 80 &&
        s.IndexOfAny(new[] { '\r', '\n', '\a', '\0' }) < 0;

    [McpServerTool, Description(
        "List Word document-owned list templates by index, name and outline mode. " +
        "Read-only; does not enumerate or alter built-in gallery list templates.")]
    public static string WordInspectDocumentListTemplates(int documentIndex,
        string expectedDocumentName, int startIndex = 1, int maxItems = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 5000 || maxItems is < 1 or > 30)
                return WordContext.Error("invalid_page", "Use startIndex 1–5000 and maxItems 1–30.");
            object? templates = null;
            try
            {
                templates = d.ListTemplates;
                dynamic list = templates;
                int count = (int)list.Count;
                var items = new List<object>();
                for (int i = startIndex; i <= Math.Min(count, startIndex + maxItems - 1); i++)
                {
                    object? template = null;
                    try
                    {
                        template = list.Item(i);
                        dynamic t = template;
                        items.Add(new {
                            index = i, name = WordContext.Short((string)t.Name, 80),
                            outlineNumbered = (bool)t.OutlineNumbered
                        });
                    }
                    finally { OfficeCom.Release(template); }
                }
                return Json(new { count, items,
                    note = "Document-owned templates can be shared by multiple paragraphs and styles." });
            }
            finally { OfficeCom.Release(templates); }
        });

    [McpServerTool, Description(
        "Inspect one native Word list-template level, including numbering format, " +
        "number style, alignment, start, tab position and trailing character.")]
    public static string WordInspectDocumentListLevel(int documentIndex,
        string expectedDocumentName, int templateIndex, int levelIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (templateIndex is < 1 or > 5000 ||
                templateIndex > (int)d.ListTemplates.Count || levelIndex is < 1 or > 9)
                return WordContext.Error("invalid_list_level", "Use an existing template and list level 1–9.");
            object? t = null, levels = null, lvl = null;
            try
            {
                t = d.ListTemplates.Item(templateIndex);
                dynamic list = t;
                levels = list.ListLevels;
                lvl = ((dynamic)levels).Item(levelIndex);
                dynamic l = lvl;
                return Json(new { templateIndex, levelIndex,
                    templateName = (string)list.Name, outline = (bool)list.OutlineNumbered,
                    numberFormat = (string)l.NumberFormat,
                    numberStyle = (int)l.NumberStyle,
                    startAt = (int)l.StartAt,
                    alignment = (int)l.Alignment,
                    trailingCharacter = (int)l.TrailingCharacter,
                    numberPositionPt = (double)l.NumberPosition,
                    tabPositionPt = (double)l.TabPosition,
                    textPositionPt = (double)l.TextPosition,
                    linkedStyle = Convert.ToString(l.LinkedStyle),
                    note = "A list template is shared; altering a level can reformat many paragraphs." });
            }
            finally { OfficeCom.Release(lvl); OfficeCom.Release(levels); OfficeCom.Release(t); }
        });

    [McpServerTool, Description(
        "Add a named NEW document-owned 9-level outline list template. Exact " +
        "previous count, unique name, user confirmation and post-consent recheck " +
        "are required; the template is not automatically applied or saved.")]
    public static string WordCreateOutlineListTemplate(int documentIndex,
        string expectedDocumentName, string templateName, int expectedTemplateCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (!SafeName(templateName) || expectedTemplateCount is < 0 or > 5000)
                return WordContext.Error("invalid_list_template", "Use a name of 1–80 characters and exact template count.");
            object? templates = null, added = null;
            try
            {
                templates = d.ListTemplates;
                dynamic collection = templates;
                bool Matches()
                {
                    try
                    {
                        if ((int)collection.Count != expectedTemplateCount) return false;
                        for (int i = 1; i <= expectedTemplateCount; i++)
                        {
                            object? item = null;
                            try
                            {
                                item = collection.Item(i);
                                if (string.Equals((string)((dynamic)item).Name,
                                    templateName, StringComparison.OrdinalIgnoreCase))
                                    return false;
                            }
                            finally { OfficeCom.Release(item); }
                        }
                        return true;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict", "List template count or name changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Create Word outline list template",
                    templateName, expectedTemplateCount + " existing document templates",
                    "Add a named 9-level native list template; no existing list changes"))
                    return WordContext.Error("cancelled", "User declined template creation.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document/templates changed.");
                try
                {
                    added = collection.Add(OutlineNumbered: true, Name: templateName);
                    return Json(new { status = (int)collection.Count == expectedTemplateCount + 1
                        ? "applied" : "verification_failed",
                        name = templateName, templateIndex = (int)collection.Count,
                        saved = false, note = "Inspect level 1–9 properties before applying the template." });
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Word may have created a list template before the error. Reinspect first.");
                }
            }
            finally { OfficeCom.Release(added); OfficeCom.Release(templates); }
        });

    [McpServerTool, Description(
        "Apply one existing named document list template to a single exact " +
        "paragraph at level 1–9. Refuses stale paragraph text/list type or " +
        "template name; may change neighboring numbering. Does not auto-save.")]
    public static string WordApplyDocumentListTemplate(
        int documentIndex, string expectedDocumentName, int paragraphIndex,
        string expectedParagraphText, int expectedListType,
        int templateIndex, string expectedTemplateName, int applyLevel) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex is < 1 or > 10000 ||
                paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrWhiteSpace(expectedParagraphText) ||
                expectedParagraphText.Length > 3000 ||
                expectedListType is < 0 or > 9 ||
                templateIndex is < 1 or > 5000 ||
                templateIndex > (int)d.ListTemplates.Count ||
                !SafeName(expectedTemplateName) || applyLevel is < 1 or > 9)
                return WordContext.Error("invalid_list_apply", "Select a paragraph and existing named document template.");
            object? paragraph = null, range = null, listFormat = null, template = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                listFormat = ((dynamic)range).ListFormat;
                template = d.ListTemplates.Item(templateIndex);
                dynamic r = range, f = listFormat, t = template;
                int start = (int)r.Start, end = (int)r.End;
                bool Matches() => (int)r.Start == start && (int)r.End == end &&
                    WordContext.CleanText((string)r.Text, 3000) == expectedParagraphText &&
                    (int)f.ListType == expectedListType &&
                    (string)t.Name == expectedTemplateName &&
                    (int)d.ListTemplates.Count >= templateIndex;
                if (!Matches()) return WordContext.Error("edit_conflict", "List target or template changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Apply Word list template",
                    "paragraph " + paragraphIndex + " / level " + applyLevel,
                    expectedParagraphText,
                    "Template " + expectedTemplateName + "; may reformat adjacent numbering"))
                    return WordContext.Error("cancelled", "User declined list application.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document, list or template changed.");
                try
                {
                    f.ApplyListTemplateWithLevel(ListTemplate: template,
                        ContinuePreviousList: false, ApplyLevel: applyLevel);
                    return Json(new { status = (int)f.ListLevelNumber == applyLevel
                        ? "applied" : "invoked_unverified",
                        listType = (int)f.ListType, listLevel = (int)f.ListLevelNumber,
                        saved = false, note = "Verify heading/list numbering and adjacent list items in Word." });
                }
                catch { return WordContext.Error("partial_failure", "List may have been changed. Inspect Word."); }
            }
            finally
            {
                OfficeCom.Release(template); OfficeCom.Release(listFormat);
                OfficeCom.Release(range); OfficeCom.Release(paragraph);
            }
        });

    [McpServerTool, Description("Set a document-owned list level's number format such as %1. or a single bullet. Requires exact old value and local approval.")]
    public static string WordSetListLevelNumberFormat(int documentIndex, string expectedDocumentName,
        int templateIndex, string expectedTemplateName, int levelIndex,
        string expectedFormat, string newFormat) =>
        Change(documentIndex, expectedDocumentName, templateIndex, expectedTemplateName,
            levelIndex, "NumberFormat", expectedFormat, newFormat);

    [McpServerTool, Description("Set a Word document-owned list level's WdListNumberStyle integer (0–255). Exact old style and approval required.")]
    public static string WordSetListLevelNumberStyle(int documentIndex, string expectedDocumentName,
        int templateIndex, string expectedTemplateName, int levelIndex,
        int expectedStyle, int newStyle) =>
        Change(documentIndex, expectedDocumentName, templateIndex, expectedTemplateName,
            levelIndex, "NumberStyle", expectedStyle.ToString(CultureInfo.InvariantCulture),
            newStyle.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description("Set a document-owned list level's trailing character: 0=tab, 1=space, 2=nothing. Exact old state and approval required.")]
    public static string WordSetListLevelTrailingCharacter(int documentIndex, string expectedDocumentName,
        int templateIndex, string expectedTemplateName, int levelIndex,
        int expectedValue, int newValue) =>
        Change(documentIndex, expectedDocumentName, templateIndex, expectedTemplateName,
            levelIndex, "TrailingCharacter", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description("Set a document-owned list level's starting number (1–9999). Exact previous number and approval required.")]
    public static string WordSetListLevelStartAt(int documentIndex, string expectedDocumentName,
        int templateIndex, string expectedTemplateName, int levelIndex,
        int expectedValue, int newValue) =>
        Change(documentIndex, expectedDocumentName, templateIndex, expectedTemplateName,
            levelIndex, "StartAt", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description("Set one document-owned list level tab stop in points (0–1000). Requires exact old position and local consent.")]
    public static string WordSetListLevelTabPosition(int documentIndex, string expectedDocumentName,
        int templateIndex, string expectedTemplateName, int levelIndex,
        double expectedPt, double newPt) =>
        Change(documentIndex, expectedDocumentName, templateIndex, expectedTemplateName,
            levelIndex, "TabPosition", F(expectedPt), F(newPt));

    [McpServerTool, Description("Set a document-owned list level's number alignment (0=left, 1=center, 2=right). Exact old mode and consent required.")]
    public static string WordSetListLevelNumberAlignment(int documentIndex, string expectedDocumentName,
        int templateIndex, string expectedTemplateName, int levelIndex,
        int expectedValue, int newValue) =>
        Change(documentIndex, expectedDocumentName, templateIndex, expectedTemplateName,
            levelIndex, "Alignment", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    private static string F(double d) => d.ToString("0.###", CultureInfo.InvariantCulture);

    private static string Change(int index, string name,
        int templateIndex, string expectedTemplateName, int levelIndex,
        string property, string expected, string next) =>
        WordContext.Write(index, name, (ct, d) =>
        {
            if (templateIndex is < 1 or > 5000 ||
                templateIndex > (int)d.ListTemplates.Count ||
                levelIndex is < 1 or > 9 ||
                !SafeName(expectedTemplateName) ||
                expected is null || next is null ||
                !Valid(property, next) || !Valid(property, expected))
                return WordContext.Error("invalid_list_level", "Inspect current list template and supply bounded old/new property.");
            object? template = null, levels = null, level = null;
            try
            {
                template = d.ListTemplates.Item(templateIndex);
                dynamic t = template;
                levels = t.ListLevels;
                level = ((dynamic)levels).Item(levelIndex);
                dynamic l = level;
                string Read()
                {
                    if ((string)t.Name != expectedTemplateName ||
                        (int)d.ListTemplates.Count < templateIndex)
                        return "[template identity changed]";
                    return property switch
                    {
                        "NumberFormat" => (string)l.NumberFormat,
                        "NumberStyle" => ((int)l.NumberStyle).ToString(CultureInfo.InvariantCulture),
                        "TrailingCharacter" => ((int)l.TrailingCharacter).ToString(CultureInfo.InvariantCulture),
                        "StartAt" => ((int)l.StartAt).ToString(CultureInfo.InvariantCulture),
                        "TabPosition" => F((double)l.TabPosition),
                        "Alignment" => ((int)l.Alignment).ToString(CultureInfo.InvariantCulture),
                        _ => "[unsupported property]"
                    };
                }
                void Write()
                {
                    switch (property)
                    {
                        case "NumberFormat": l.NumberFormat = next; break;
                        case "NumberStyle": l.NumberStyle = int.Parse(next, CultureInfo.InvariantCulture); break;
                        case "TrailingCharacter": l.TrailingCharacter = int.Parse(next, CultureInfo.InvariantCulture); break;
                        case "StartAt": l.StartAt = int.Parse(next, CultureInfo.InvariantCulture); break;
                        case "TabPosition": l.TabPosition = float.Parse(next, CultureInfo.InvariantCulture); break;
                        case "Alignment": l.Alignment = int.Parse(next, CultureInfo.InvariantCulture); break;
                    }
                }
                if (property == "NumberFormat" && (int)l.NumberStyle == 23 && next.Length != 1)
                    return WordContext.Error("bullet_character_required",
                        "A bullet list number format must contain precisely one character.");
                return WordContext.Apply(ct, (object)d, name, (string)d.FullName,
                    "Set Word list template " + property,
                    "template " + expectedTemplateName + " level " + levelIndex +
                    " (shared by all paragraphs using this template)",
                    expected, next, Read, Write);
            }
            finally
            {
                OfficeCom.Release(level); OfficeCom.Release(levels);
                OfficeCom.Release(template);
            }
        });

    private static bool Valid(string property, string value)
    {
        if (property == "NumberFormat")
            return value.Length is >= 1 and <= 60 &&
                value.IndexOfAny(new[] { '\r', '\n', '\a', '\0' }) < 0;
        if (property == "TabPosition")
            return double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture,
                out double v) && double.IsFinite(v) && v is >= 0 and <= 1000;
        if (!int.TryParse(value, NumberStyles.None, CultureInfo.InvariantCulture, out int n))
            return false;
        return property switch
        {
            "NumberStyle" => n is >= 0 and <= 255,
            "TrailingCharacter" => n is >= 0 and <= 2,
            "StartAt" => n is >= 1 and <= 9999,
            "Alignment" => n is >= 0 and <= 2,
            _ => false
        };
    }
}
