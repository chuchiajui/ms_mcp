using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using System.Text;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Ten explicit Word view, layout, typography and hyperlink operations.
/// No arbitrary COM dispatch, document Save, macro execution or shell access.
/// View edits are window-specific and all edits require .docx permission,
/// affirmative local consent and post-consent read-back.
/// </summary>
[McpServerToolType]
public static class WordViewLayoutTools
{
    private static string Json(object obj) => JsonSerializer.Serialize(obj);
    private static string Number(double x) => x.ToString("0.##", CultureInfo.InvariantCulture);

    [McpServerTool, Description("Switch the targeted Word document window to print layout (WdViewType=3), after checking the old view and obtaining local approval.")]
    public static string WordSetViewPrintLayout(int documentIndex, string expectedDocumentName, int expectedViewType) =>
        ChangeViewType(documentIndex, expectedDocumentName, expectedViewType, 3, "print layout");

    [McpServerTool, Description("Switch the targeted Word document window to outline mode (WdViewType=2), after checking the old view and obtaining local approval. Word may report master view (5) while displaying an outline.")]
    public static string WordSetViewOutline(int documentIndex, string expectedDocumentName, int expectedViewType) =>
        ChangeViewType(documentIndex, expectedDocumentName, expectedViewType, 2, "outline");

    [McpServerTool, Description("Switch the targeted Word document window to draft/normal mode (WdViewType=1), after checking the old view and obtaining local approval.")]
    public static string WordSetViewDraft(int documentIndex, string expectedDocumentName, int expectedViewType) =>
        ChangeViewType(documentIndex, expectedDocumentName, expectedViewType, 1, "draft");

    [McpServerTool, Description("Show or hide all nonprinting formatting marks in the current Word document window. Requires expected previous state and local approval.")]
    public static string WordSetShowFormattingMarks(int documentIndex, string expectedDocumentName, bool expectedShown, bool newShown) =>
        ChangeViewFlag(documentIndex, expectedDocumentName, expectedShown, newShown, "ShowAll");

    [McpServerTool, Description("Show or hide field codes instead of field results in the current Word document window. Requires expected previous state and local approval.")]
    public static string WordSetShowFieldCodes(int documentIndex, string expectedDocumentName, bool expectedShown, bool newShown) =>
        ChangeViewFlag(documentIndex, expectedDocumentName, expectedShown, newShown, "ShowFieldCodes");

    [McpServerTool, Description("Set left-to-right (1) or right-to-left (0) reading order for an exact paragraph, without changing alignment. Requires old direction, exact paragraph text and local approval.")]
    public static string WordSetParagraphReadingDirection(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, int expectedReadingOrder, int newReadingOrder) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                expectedParagraphText is null || expectedParagraphText.Length > 20000 ||
                expectedReadingOrder is not (0 or 1) || newReadingOrder is not (0 or 1))
                return WordContext.Error("invalid_reading_direction", "Use paragraph index, its exact text, and 0=right-to-left or 1=left-to-right.");
            object? para = null, range = null, fmt = null;
            try
            {
                para = d.Paragraphs.Item(paragraphIndex);
                range = ((dynamic)para).Range;
                dynamic r = range;
                fmt = r.ParagraphFormat;
                dynamic f = fmt;
                string Read() =>
                    WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText
                        ? Convert.ToString((int)f.ReadingOrder, CultureInfo.InvariantCulture) ?? ""
                        : "[paragraph changed]";
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set paragraph reading direction", $"paragraph {paragraphIndex}",
                    expectedReadingOrder.ToString(CultureInfo.InvariantCulture),
                    newReadingOrder.ToString(CultureInfo.InvariantCulture), Read,
                    () => f.ReadingOrder = newReadingOrder);
            }
            finally { OfficeCom.Release(fmt); OfficeCom.Release(range); OfficeCom.Release(para); }
        });

    [McpServerTool, Description("Set exact Word range proofing language. Supported IDs: 1028 Traditional Chinese, 2052 Simplified Chinese, 1033 English (US), 1041 Japanese, 1042 Korean, 1036 French, 1031 German, 3082 Spanish. Requires exact old language and range text.")]
    public static string WordSetRangeProofingLanguage(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedLanguageId, int newLanguageId) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            int[] languages = { 1028, 2052, 1033, 1041, 1042, 1036, 1031, 3082 };
            if (start < 0 || end <= start || end - start > 5000 ||
                expectedText is null || expectedText.Length != end - start ||
                expectedText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                !languages.Contains(newLanguageId) ||
                (expectedLanguageId != 9999999 && !languages.Contains(expectedLanguageId)))
                return WordContext.Error("invalid_proofing_language", "Invalid range, text or unsupported proofing language. Mixed old language uses 9999999.");
            object? content = null, range = null;
            try
            {
                content = d.Content;
                if (end >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Range would touch the protected document-end paragraph mark.");
                range = d.Range(start, end);
                dynamic r = range;
                string Read() => (int)r.Start == start && (int)r.End == end &&
                    (string)r.Text == expectedText
                    ? Convert.ToString((int)r.LanguageID, CultureInfo.InvariantCulture) ?? ""
                    : "[range changed]";
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set range proofing language", $"characters {start}–{end}",
                    expectedLanguageId.ToString(CultureInfo.InvariantCulture),
                    newLanguageId.ToString(CultureInfo.InvariantCulture), Read,
                    () => r.LanguageID = newLanguageId);
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(content); }
        });

    [McpServerTool, Description("Set the page binding gutter for a specific section in points (0–144). Requires expected old gutter, native approval and read-back; may affect pagination.")]
    public static string WordSetPageGutter(int documentIndex, string expectedDocumentName,
        int sectionIndex, double expectedGutterPt, double newGutterPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                !double.IsFinite(expectedGutterPt) || !double.IsFinite(newGutterPt) ||
                expectedGutterPt is < 0 or > 144 || newGutterPt is < 0 or > 144)
                return WordContext.Error("invalid_gutter", "Gutter points must be finite values from 0 to 144.");
            object? section = null, setup = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                dynamic p = setup;
                string Read() => Number(Convert.ToDouble(p.Gutter, CultureInfo.InvariantCulture));
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word binding gutter", $"section {sectionIndex}",
                    Number(expectedGutterPt), Number(newGutterPt), Read,
                    () => p.Gutter = (float)newGutterPt);
            }
            finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
        });

    [McpServerTool, Description("Insert one safe, visible Unicode scalar at an exact Word body offset between expected left/right text contexts. Rejects invisible, control, private-use, surrogate and paragraph characters; local approval is required.")]
    public static string WordInsertUnicodeSymbol(int documentIndex, string expectedDocumentName,
        int position, int codePoint, string expectedLeftContext, string expectedRightContext) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (!Rune.IsValid(codePoint) ||
                Rune.GetUnicodeCategory(new Rune(codePoint)) is
                    UnicodeCategory.Control or UnicodeCategory.Format or
                    UnicodeCategory.Surrogate or UnicodeCategory.PrivateUse or
                    UnicodeCategory.OtherNotAssigned or UnicodeCategory.LineSeparator or
                    UnicodeCategory.ParagraphSeparator or UnicodeCategory.SpaceSeparator or
                    UnicodeCategory.NonSpacingMark or UnicodeCategory.EnclosingMark ||
                expectedLeftContext is null || expectedRightContext is null ||
                expectedLeftContext.Length > 80 || expectedRightContext.Length > 80 ||
                expectedLeftContext.Length + expectedRightContext.Length == 0 ||
                expectedLeftContext.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                expectedRightContext.IndexOfAny(new[] { '\r', '\a' }) >= 0)
                return WordContext.Error("invalid_symbol", "Use one visible, assigned Unicode scalar, and exact 0–80 character context on each side.");
            string symbol = char.ConvertFromUtf32(codePoint);
            object? content = null, point = null, inserted = null, probe = null;
            try
            {
                content = d.Content;
                int docEnd = (int)((dynamic)content).End;
                int leftStart = position - expectedLeftContext.Length;
                int rightEnd = position + expectedRightContext.Length;
                if (position < 0 || leftStart < 0 || rightEnd >= docEnd ||
                    ReadRange(d, leftStart, position) != expectedLeftContext ||
                    ReadRange(d, position, rightEnd) != expectedRightContext)
                    return WordContext.Error("edit_conflict", "The insertion position or surrounding text has changed.");
                probe = d.Range(position, Math.Min(position + 1, docEnd));
                if ((bool)((dynamic)probe).Information(12))
                    return WordContext.Error("table_position_unsupported", "Unicode insertion into a table cell is not supported.");
                string originalPath = (string)d.FullName;
                string before = expectedLeftContext + "|" + expectedRightContext;
                if (!WordContext.Approve("Insert Unicode symbol", $"U+{codePoint:X4} at {position}",
                    before, expectedLeftContext + symbol + "|" + expectedRightContext))
                    return WordContext.Error("cancelled", "User declined Unicode symbol insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or write opt-in changed.");
                if ((int)((dynamic)content).End != docEnd ||
                    ReadRange(d, leftStart, position) != expectedLeftContext ||
                    ReadRange(d, position, rightEnd) != expectedRightContext)
                    return WordContext.Error("edit_conflict", "Text context changed during confirmation.");
                point = d.Range(position, position);
                ((dynamic)point).Text = symbol;
                inserted = d.Range(position, position + symbol.Length);
                bool verified = (string)((dynamic)inserted).Text == symbol &&
                    (int)((dynamic)content).End == docEnd + symbol.Length &&
                    ReadRange(d, leftStart, position) == expectedLeftContext &&
                    ReadRange(d, position + symbol.Length,
                        position + symbol.Length + expectedRightContext.Length) == expectedRightContext;
                return Json(new
                {
                    status = verified ? "applied" : "verification_failed",
                    codePoint, insertedText = symbol, start = position,
                    verified, savedByMsmcp = false, automaticRollback = false
                });
            }
            finally
            {
                OfficeCom.Release(probe); OfficeCom.Release(inserted);
                OfficeCom.Release(point); OfficeCom.Release(content);
            }
        });

    [McpServerTool, Description("Remove one existing Word hyperlink, preserving its display text when possible. Checks index, displayed text, address and full target range before/after confirmation; verifies hyperlink count and display text.")]
    public static string WordRemoveHyperlink(int documentIndex, string expectedDocumentName,
        int hyperlinkIndex, int expectedRangeStart, int expectedRangeEnd,
        string expectedDisplayText, string expectedAddress, int expectedHyperlinkCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (hyperlinkIndex < 1 || expectedHyperlinkCount is < 1 or > 10000 ||
                hyperlinkIndex > (int)d.Hyperlinks.Count ||
                expectedRangeStart < 0 || expectedRangeEnd <= expectedRangeStart ||
                string.IsNullOrEmpty(expectedDisplayText) || expectedDisplayText.Length > 3000 ||
                expectedRangeEnd - expectedRangeStart != expectedDisplayText.Length ||
                expectedDisplayText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                expectedAddress is null || expectedAddress.Length > 2048 ||
                expectedHyperlinkCount != (int)d.Hyperlinks.Count)
                return WordContext.Error("invalid_hyperlink", "Invalid hyperlink selection, count or expected state.");
            object? hyperlink = null, range = null;
            try
            {
                hyperlink = d.Hyperlinks.Item(hyperlinkIndex);
                dynamic h = hyperlink;
                range = h.Range;
                dynamic r = range;
                bool Matches() => (int)r.Start == expectedRangeStart &&
                    (int)r.End == expectedRangeEnd &&
                    (string)r.Text == expectedDisplayText &&
                    (Convert.ToString(h.Address) ?? "") == expectedAddress &&
                    (int)d.Hyperlinks.Count == expectedHyperlinkCount;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Hyperlink identity, text, address or count changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Remove Word hyperlink", $"hyperlink #{hyperlinkIndex}",
                    expectedDisplayText + " → " + expectedAddress,
                    "Remove the clickable link; keep display text if Word supports it"))
                    return WordContext.Error("cancelled", "User declined hyperlink removal.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path))
                    return WordContext.Error("scope_changed", "Document identity or write opt-in changed.");
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Hyperlink changed while confirming.");
                h.Delete();
                bool textKept = ReadRange(d, expectedRangeStart, expectedRangeStart + expectedDisplayText.Length)
                    == expectedDisplayText;
                bool countReduced = (int)d.Hyperlinks.Count == expectedHyperlinkCount - 1;
                return Json(new
                {
                    status = textKept && countReduced ? "applied" : "verification_failed",
                    hyperlinkIndex, textKept, countReduced,
                    savedByMsmcp = false, automaticRollback = false,
                    note = "Hyperlink deletion may change character formatting; inspect Word and Undo manually if needed."
                });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(hyperlink); }
        });

    private static string ChangeViewType(int documentIndex, string name,
        int expectedType, int nextType, string displayName) =>
        WordContext.Write(documentIndex, name, (ct, d) =>
        {
            if (expectedType is not (1 or 2 or 3 or 5 or 6 or 7))
                return WordContext.Error("invalid_view", "Use a valid current Word WdViewType (excluding print preview).");
            object? window = null, view = null;
            try
            {
                window = d.ActiveWindow;
                dynamic w = window;
                view = w.View;
                dynamic v = view;
                int initialHandle = (int)w.Hwnd;
                string Read()
                {
                    if (ReadActiveWindowHandle(d) != initialHandle)
                        return "[window changed]";
                    int current = (int)v.Type;
                    // Word can normalize a non-master outline to wdMasterView.
                    if (current == 5 && (int)d.Subdocuments.Count == 0)
                        return "2";
                    return current.ToString(CultureInfo.InvariantCulture);
                }
                int normalizedExpected = expectedType == 5 &&
                    (int)d.Subdocuments.Count == 0 ? 2 : expectedType;
                return WordContext.Apply(ct, (object)d, name, (string)d.FullName,
                    "Change Word window view", $"document window {initialHandle}: {displayName}",
                    normalizedExpected.ToString(CultureInfo.InvariantCulture),
                    nextType.ToString(CultureInfo.InvariantCulture), Read,
                    () => v.Type = nextType);
            }
            finally { OfficeCom.Release(view); OfficeCom.Release(window); }
        });

    private static string ChangeViewFlag(int documentIndex, string name,
        bool expected, bool next, string property) =>
        WordContext.Write(documentIndex, name, (ct, d) =>
        {
            object? window = null, view = null;
            try
            {
                window = d.ActiveWindow;
                dynamic w = window;
                view = w.View;
                dynamic v = view;
                int initialHandle = (int)w.Hwnd;
                string Read()
                {
                    if (ReadActiveWindowHandle(d) != initialHandle)
                        return "[window changed]";
                    bool current = property == "ShowAll" ? (bool)v.ShowAll : (bool)v.ShowFieldCodes;
                    return current ? "True" : "False";
                }
                return WordContext.Apply(ct, (object)d, name, (string)d.FullName,
                    "Change Word window display option", $"document window {initialHandle}: {property}",
                    expected ? "True" : "False", next ? "True" : "False", Read,
                    () =>
                    {
                        if (property == "ShowAll") v.ShowAll = next;
                        else v.ShowFieldCodes = next;
                    });
            }
            finally { OfficeCom.Release(view); OfficeCom.Release(window); }
        });

    private static int ReadActiveWindowHandle(dynamic document)
    {
        object? current = null;
        try
        {
            current = document.ActiveWindow;
            return (int)((dynamic)current).Hwnd;
        }
        finally { OfficeCom.Release(current); }
    }

    private static string ReadRange(dynamic document, int start, int end)
    {
        object? range = null;
        try
        {
            range = document.Range(start, end);
            return (string)((dynamic)range).Text;
        }
        finally { OfficeCom.Release(range); }
    }
}
