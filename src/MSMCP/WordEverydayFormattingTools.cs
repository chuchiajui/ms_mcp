using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Everyday Word formatting with exact text, named-style and list-state
/// preconditions. The user decides whether to keep the unsaved document edits.
/// </summary>
[McpServerToolType]
public static class WordEverydayFormattingTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "Remove direct character-level font formatting from an exact Word body range, " +
        "allowing inherited character/paragraph style formatting to show through. " +
        "Requires exact source text, native confirmation, scope recheck.")]
    public static string WordClearDirectCharacterFormatting(
        int documentIndex, string expectedDocumentName, int start, string expectedText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (start < 0 || string.IsNullOrEmpty(expectedText) ||
                expectedText.Length > 5000 ||
                expectedText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_range",
                    "Provide a 1–5000 character plain range that does not include paragraph or cell marks.");
            object? range = null, content = null, font = null;
            try
            {
                content = doc.Content;
                if (start + expectedText.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Range includes Word document's terminal paragraph mark.");
                range = doc.Range(start, start + expectedText.Length);
                dynamic r = range;
                font = r.Font;
                dynamic f = font;
                int originalStart = (int)r.Start, originalEnd = (int)r.End;
                bool Matches() =>
                    (int)r.Start == originalStart &&
                    (int)r.End == originalEnd &&
                    (string)r.Text == expectedText;
                if (!Matches()) return WordContext.Error("edit_conflict", "Selected text changed.");
                string path = (string)doc.FullName;
                if (!WordContext.Approve("Clear Word direct character formatting",
                    "characters " + originalStart + "–" + originalEnd,
                    expectedText,
                    "Reset direct font formatting; character/paragraph styles may change appearance"))
                    return WordContext.Error("cancelled", "User declined clearing direct formatting.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(doc, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Selection or document changed during confirmation.");
                f.Reset();
                return Json(new { status = Matches() ? "applied" : "verification_failed",
                    saved = false, automaticRollback = false,
                    note = "Verify text appearance in Word. Text preservation is checked; full font inheritance requires UI review." });
            }
            finally { OfficeCom.Release(font); OfficeCom.Release(range); OfficeCom.Release(content); }
        });

    [McpServerTool, Description(
        "Apply a named EXISTING character style (Word style type 2) to an exact " +
        "non-paragraph Word text range; requires old style and native confirmation.")]
    public static string WordApplyCharacterStyle(int documentIndex,
        string expectedDocumentName, int start, string expectedText,
        string expectedStyleName, string newStyleName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (start < 0 || string.IsNullOrWhiteSpace(expectedText) ||
                expectedText.Length > 5000 || string.IsNullOrWhiteSpace(expectedStyleName) ||
                string.IsNullOrWhiteSpace(newStyleName) ||
                newStyleName.Length > 100 ||
                expectedText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_style_request", "Use an exact text range and named styles.");
            object? targetStyle = null, range = null, content = null;
            try
            {
                targetStyle = doc.Styles.Item(newStyleName);
                if ((int)((dynamic)targetStyle).Type != 2)
                    return WordContext.Error("not_character_style", "The target style must be a character style.");
                content = doc.Content;
                if (start + expectedText.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Text range exceeds document body.");
                range = doc.Range(start, start + expectedText.Length);
                dynamic r = range;
                int end = start + expectedText.Length;
                string StyleName()
                {
                    object? current = null;
                    try
                    {
                        current = r.Style;
                        if (current is string name) return name;
                        return Convert.ToString(((dynamic)current).NameLocal) ?? "";
                    }
                    catch { return "[mixed or unavailable style]"; }
                    finally { OfficeCom.Release(current); }
                }
                string Read() => (int)r.Start == start && (int)r.End == end &&
                    (string)r.Text == expectedText
                        ? StyleName() : "[range identity changed]";
                void Write() => r.Style = newStyleName;
                return WordContext.Apply(ct, (object)doc, expectedDocumentName,
                    (string)doc.FullName, "Apply Word character style",
                    "characters " + start + "–" + end,
                    expectedStyleName, newStyleName, Read, Write);
            }
            finally { OfficeCom.Release(content); OfficeCom.Release(range); OfficeCom.Release(targetStyle); }
        });

    [McpServerTool, Description(
        "Apply or remove a standard Word numbered/bulleted list on one paragraph " +
        "using Word ListFormat. Uses exact paragraph text and old list type, " +
        "native approval and revalidation. May renumber adjacent paragraphs.")]
    public static string WordSetParagraphBulletOrNumbering(
        int documentIndex, string expectedDocumentName, int paragraphIndex,
        string expectedParagraphText, int expectedListType, string mode) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (paragraphIndex is < 1 or > 10000 ||
                paragraphIndex > (int)doc.Paragraphs.Count ||
                string.IsNullOrWhiteSpace(expectedParagraphText) ||
                expectedParagraphText.Length > 5000 ||
                mode is not ("bullet" or "numbered" or "none") ||
                expectedListType is < 0 or > 9)
                return WordContext.Error("invalid_list_request", "Use bullet, numbered or none and inspect current list type.");
            object? paragraph = null, range = null, format = null;
            try
            {
                paragraph = doc.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)paragraph).Range;
                dynamic r = range;
                format = r.ListFormat;
                dynamic f = format;
                int rangeStart = (int)r.Start, rangeEnd = (int)r.End;
                bool Matches() => (int)r.Start == rangeStart &&
                    (int)r.End == rangeEnd &&
                    WordContext.CleanText((string)r.Text, 5000) == expectedParagraphText &&
                    (int)f.ListType == expectedListType;
                if (!Matches()) return WordContext.Error("edit_conflict", "Paragraph list state changed.");
                string path = (string)doc.FullName;
                if (!WordContext.Approve("Set Word paragraph list type",
                    "paragraph " + paragraphIndex,
                    "Word ListType " + expectedListType,
                    mode + "; may affect adjacent numbering and indentation"))
                    return WordContext.Error("cancelled", "User declined list change.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(doc, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document or list state changed.");
                switch (mode)
                {
                    case "bullet": f.ApplyBulletDefault(); break;
                    case "numbered": f.ApplyNumberDefault(); break;
                    default: f.RemoveNumbers(); break;
                }
                return Json(new { status = "applied",
                    listType = (int)f.ListType,
                    saved = false, automaticRollback = false,
                    note = "Inspect numbering, indent and adjacent paragraphs before saving." });
            }
            finally { OfficeCom.Release(format); OfficeCom.Release(range); OfficeCom.Release(paragraph); }
        });

    [McpServerTool, Description(
        "Convert one existing Word equation between linear and professional layout. " +
        "Uses exact equation range/text and native consent, without auto-saving.")]
    public static string WordConvertEquationDisplay(
        int documentIndex, string expectedDocumentName, int equationIndex,
        int expectedRangeStart, string expectedEquationText, string displayMode) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (equationIndex is < 1 or > 500 ||
                equationIndex > (int)doc.OMaths.Count ||
                expectedRangeStart < 0 ||
                string.IsNullOrWhiteSpace(expectedEquationText) ||
                expectedEquationText.Length > 3000 ||
                displayMode is not ("linear" or "professional"))
                return WordContext.Error("invalid_equation",
                    "Use an existing Word equation, exact start/text and linear or professional mode.");
            object? math = null, range = null;
            try
            {
                math = doc.OMaths.Item(equationIndex);
                dynamic m = math;
                range = m.Range;
                dynamic r = range;
                bool Matches() =>
                    (int)r.Start == expectedRangeStart &&
                    (string)r.Text == expectedEquationText;
                if (!Matches()) return WordContext.Error("edit_conflict", "Equation range or text changed.");
                string path = (string)doc.FullName;
                if (!WordContext.Approve("Format Word equation as " + displayMode,
                    "equation " + equationIndex + ", start " + expectedRangeStart,
                    expectedEquationText,
                    "Convert native Word math representation to " + displayMode))
                    return WordContext.Error("cancelled", "User declined equation conversion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(doc, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Equation or document changed.");
                if (displayMode == "linear") m.Linearize();
                else m.BuildUp();
                return Json(new { status = "applied", equationIndex, displayMode,
                    observedText = WordContext.Short((string)r.Text, 3000), saved = false,
                    automaticRollback = false,
                    note = "Inspect final equation representation in Word; some markup may be normalized." });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(math); }
        });
}
