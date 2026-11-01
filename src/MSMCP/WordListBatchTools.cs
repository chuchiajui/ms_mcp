using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Two list operations with exact paragraph, range and numbering-state checks.
/// Lists can affect adjacent paragraphs; result requires Word visual inspection.
/// </summary>
[McpServerToolType]
public static class WordListBatchTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    [McpServerTool, Description("Indent or outdent one Word numbered/bulleted paragraph by exactly one list level, with exact previous text, level and list type. Neighboring numbering can be affected.")]
    public static string WordAdjustListLevel(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, int expectedListType,
        int expectedLevel, string direction) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (direction is not ("indent" or "outdent") ||
                paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrWhiteSpace(expectedParagraphText) || expectedParagraphText.Length > 5000 ||
                expectedListType is < 1 or > 5 || expectedLevel is < 1 or > 9 ||
                (direction == "indent" && expectedLevel == 9) ||
                (direction == "outdent" && expectedLevel == 1))
                return WordContext.Error("invalid_list_level", "Use indent or outdent, an existing list paragraph, level 1–9 and an available neighboring level.");

            object? paragraph = null, range = null, fmt = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                dynamic r = range;
                fmt = r.ListFormat;
                dynamic list = fmt;
                int start = (int)r.Start, end = (int)r.End;
                int count = (int)d.Paragraphs.Count;
                bool Matches() => (int)r.Start == start && (int)r.End == end &&
                    WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText &&
                    (int)list.ListType == expectedListType && (int)list.ListLevelNumber == expectedLevel;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Paragraph text, range, list type or level differs.");

                int nextLevel = expectedLevel + (direction == "indent" ? 1 : -1);
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Change Word list nesting level",
                    $"paragraph {paragraphIndex}", $"level {expectedLevel}, type {expectedListType}: {expectedParagraphText}",
                    $"level {nextLevel}; other list numbering may reflow"))
                    return WordContext.Error("cancelled", "User declined changing list level.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if ((int)d.Paragraphs.Count != count || !Matches())
                    return WordContext.Error("edit_conflict", "Paragraph or list state changed during approval.");

                if (direction == "indent") list.ListIndent();
                else list.ListOutdent();

                bool verified = (int)list.ListLevelNumber == nextLevel &&
                    WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText;
                return Json(new { status = verified ? "applied" : "verification_failed",
                    paragraphIndex, previousLevel = expectedLevel,
                    observedLevel = (int)list.ListLevelNumber, savedByMsmcp = false,
                    automaticRollback = false, inspectAdjacentListItems = true });
            }
            finally { OfficeCom.Release(fmt); OfficeCom.Release(range); OfficeCom.Release(paragraph); }
        });

    [McpServerTool, Description("Restart Word numbered-list sequence for one exact paragraph using its existing ListTemplate. Requires the caller to confirm that previous-list continuation is available. Reflow can affect other paragraphs.")]
    public static string WordRestartNumbering(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, int expectedListValue,
        int expectedListLevel, int expectedContinueState) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                string.IsNullOrWhiteSpace(expectedParagraphText) || expectedParagraphText.Length > 5000 ||
                expectedListValue < 1 || expectedListLevel is < 1 or > 9 ||
                expectedContinueState is < 0 or > 2)
                return WordContext.Error("invalid_numbering", "Invalid numbered-list paragraph or old numbering state.");

            object? paragraph = null, range = null, listObject = null, template = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                dynamic r = range;
                listObject = r.ListFormat;
                dynamic lf = listObject;
                if ((int)lf.ListType is not (2 or 3 or 4))
                    return WordContext.Error("not_numbered_list", "This operation only supports Word numbered or outline-numbered paragraphs.");
                template = lf.ListTemplate;
                dynamic tpl = template;
                int start = (int)r.Start, end = (int)r.End;
                int paraCount = (int)d.Paragraphs.Count;
                bool Matches()
                {
                    try
                    {
                        return (int)r.Start == start && (int)r.End == end &&
                            WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText &&
                            (int)lf.ListValue == expectedListValue &&
                            (int)lf.ListLevelNumber == expectedListLevel &&
                            (int)lf.CanContinuePreviousList(template) == expectedContinueState;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict", "List value, template continuity, level or paragraph identity differs.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Restart Word list numbering",
                    $"paragraph {paragraphIndex}", $"number {expectedListValue}, level {expectedListLevel}, continuity {expectedContinueState}",
                    "Restart from the existing list template; inspect later list items"))
                    return WordContext.Error("cancelled", "User declined restarting list numbering.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if ((int)d.Paragraphs.Count != paraCount || !Matches())
                    return WordContext.Error("edit_conflict", "Numbered list changed during approval.");

                // WdListApplyTo: wdListApplyToSelection=2, WdDefaultListBehavior: wdWord9ListBehavior=1.
                lf.ApplyListTemplateWithLevel(template, false, 2, 1, expectedListLevel);
                bool verified = (int)lf.ListLevelNumber == expectedListLevel &&
                    WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText;
                return Json(new { status = verified ? "applied" : "verification_failed",
                    paragraphIndex, numberingAfter = (int)lf.ListValue, savedByMsmcp = false,
                    automaticRollback = false,
                    inspectOtherListParagraphs = true });
            }
            finally { OfficeCom.Release(template); OfficeCom.Release(listObject);
                OfficeCom.Release(range); OfficeCom.Release(paragraph); }
        });
}
