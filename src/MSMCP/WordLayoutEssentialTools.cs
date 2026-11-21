using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Common document-creation and graphic-layout actions with bounded parameters,
/// exact preconditions, native Windows consent and post-consent scope checks.
/// </summary>
[McpServerToolType]
public static class WordLayoutEssentialTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    [McpServerTool, Description(
        "Insert a blank table at a collapsed Word body character offset, not just at the " +
        "end of the document. Requires exact text immediately before/after the insertion, " +
        "expected number of tables, local consent and document scope verification.")]
    public static string WordInsertTableAtPosition(
        int documentIndex, string expectedDocumentName, int position,
        string expectedLeftText, string expectedRightText, int expectedTableCount,
        int rows, int columns) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (position < 0 || rows is < 1 or > 40 || columns is < 1 or > 20 ||
                rows * columns > 400 ||
                expectedLeftText is null || expectedRightText is null ||
                expectedLeftText.Length > 100 || expectedRightText.Length > 100 ||
                expectedLeftText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                expectedRightText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                expectedTableCount < 0 || expectedTableCount > 1000)
                return WordContext.Error("invalid_table_insertion",
                    "Use a body offset and 1–400 cells with up to 100 characters of adjacent text.");

            object? content = null, insertion = null, added = null;
            try
            {
                content = d.Content;
                int end = (int)((dynamic)content).End;
                if (position < expectedLeftText.Length ||
                    position + expectedRightText.Length >= end)
                    return WordContext.Error("invalid_position", "Insertion is outside the document body.");
                insertion = d.Range(position, position);
                dynamic anchor = insertion;
                bool Matches()
                {
                    object? left = null, right = null;
                    try
                    {
                        left = d.Range(position - expectedLeftText.Length, position);
                        right = d.Range(position, position + expectedRightText.Length);
                        return (int)anchor.Start == position && (int)anchor.End == position &&
                            (int)anchor.Tables.Count == 0 &&
                            (int)d.Tables.Count == expectedTableCount &&
                            (string)((dynamic)left).Text == expectedLeftText &&
                            (string)((dynamic)right).Text == expectedRightText;
                    }
                    catch { return false; }
                    finally { OfficeCom.Release(right); OfficeCom.Release(left); }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict", "The Word insertion anchor or table count changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Insert Word table",
                    "character offset " + position, "No table at this exact anchor",
                    rows + " rows × " + columns + " columns; may reflow document layout"))
                    return WordContext.Error("cancelled", "Local user declined table insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document or insertion anchor changed.");
                added = d.Tables.Add(insertion, rows, columns);
                int count = (int)d.Tables.Count;
                return Json(new { status = count == expectedTableCount + 1 ? "applied" : "verification_failed",
                    tables = count, rows, columns, saved = false, automaticRollback = false,
                    note = "Inspect inserted table location and layout in Word." });
            }
            finally { OfficeCom.Release(added); OfficeCom.Release(insertion); OfficeCom.Release(content); }
        });

    [McpServerTool, Description(
        "Set a Word section's paper size to Letter=2, A3=6, A4=7, A5=9 or B5=11. " +
        "Requires the previous WdPaperSize integer, local approval and read-back. " +
        "This can change margins, page count and pagination.")]
    public static string WordSetPaperSizePreset(int documentIndex, string expectedDocumentName,
        int sectionIndex, int expectedPaperSize, int newPaperSize) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex is < 1 or > 100 ||
                sectionIndex > (int)d.Sections.Count ||
                newPaperSize is not (2 or 6 or 7 or 9 or 11))
                return WordContext.Error("invalid_paper_size", "Use Letter=2, A3=6, A4=7, A5=9 or B5=11.");
            object? section = null, setup = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                dynamic p = setup;
                string Read() => ((int)p.PaperSize).ToString(CultureInfo.InvariantCulture);
                void Write() => p.PaperSize = newPaperSize;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set Word section paper size",
                    "section " + sectionIndex,
                    expectedPaperSize.ToString(CultureInfo.InvariantCulture),
                    newPaperSize.ToString(CultureInfo.InvariantCulture), Read, Write);
            }
            finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
        });

    [McpServerTool, Description(
        "Insert one horizontal floating text box in a Word document at point coordinates. " +
        "Checks old floating shape count, bounds and consent; inspect exact placement in Word.")]
    public static string WordInsertTextBox(int documentIndex, string expectedDocumentName,
        int expectedShapeCount, double leftPt, double topPt,
        double widthPt, double heightPt, string text) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (expectedShapeCount < 0 || expectedShapeCount > 1000 ||
                !double.IsFinite(leftPt) || !double.IsFinite(topPt) ||
                !double.IsFinite(widthPt) || !double.IsFinite(heightPt) ||
                leftPt is < 0 or > 1000 || topPt is < 0 or > 1000 ||
                widthPt is < 20 or > 600 || heightPt is < 20 or > 600 ||
                text is null || text.Length > 2000 ||
                text.IndexOfAny(new[] { '\0', '\a' }) >= 0)
                return WordContext.Error("invalid_textbox",
                    "Use bounded positions and a plain text box of up to 2,000 characters.");
            object? shapes = null, shape = null, frame = null, range = null;
            try
            {
                shapes = d.Shapes;
                dynamic collection = shapes;
                bool Matches() => (int)collection.Count == expectedShapeCount;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Floating shape count differs from expected.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Insert Word text box",
                    "floating shape " + (expectedShapeCount + 1),
                    "No new box", "Position (" + leftPt + "," + topPt +
                    ") pt, size " + widthPt + " x " + heightPt +
                    " pt, text: " + WordContext.Short(text, 300)))
                    return WordContext.Error("cancelled", "Local user declined text box insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document or shapes changed.");
                shape = collection.AddTextbox(1, (float)leftPt, (float)topPt,
                    (float)widthPt, (float)heightPt);
                dynamic tb = shape;
                frame = tb.TextFrame;
                range = ((dynamic)frame).TextRange;
                ((dynamic)range).Text = text;
                int observed = (int)collection.Count;
                string contents = WordContext.CleanText((string)((dynamic)range).Text, 2100);
                return Json(new {
                    status = observed == expectedShapeCount + 1 && contents == text
                        ? "applied" : "verification_failed",
                    shapeName = (string)tb.Name, shapeCount = observed,
                    saved = false, automaticRollback = false,
                    note = "Verify the box's anchor, placement and text in Word." });
            }
            finally
            {
                OfficeCom.Release(range); OfficeCom.Release(frame);
                OfficeCom.Release(shape); OfficeCom.Release(shapes);
            }
        });

    [McpServerTool, Description(
        "Replace the plain text inside a named floating Word text box by index. " +
        "Requires exact old text and native consent; does not change other shapes.")]
    public static string WordSetTextBoxText(int documentIndex, string expectedDocumentName,
        int shapeIndex, string expectedShapeName, string expectedText, string newText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex is < 1 or > 1000 ||
                shapeIndex > (int)d.Shapes.Count ||
                string.IsNullOrWhiteSpace(expectedShapeName) ||
                expectedText is null || newText is null ||
                expectedText.Length > 2000 || newText.Length > 2000 ||
                expectedText.IndexOfAny(new[] { '\0', '\a' }) >= 0 ||
                newText.IndexOfAny(new[] { '\0', '\a' }) >= 0)
                return WordContext.Error("invalid_textbox", "Specify an existing text box with bounded text.");
            object? shape = null, frame = null, range = null;
            try
            {
                shape = d.Shapes.Item(shapeIndex);
                dynamic s = shape;
                if ((int)s.Type != 17 || (string)s.Name != expectedShapeName)
                    return WordContext.Error("not_textbox", "Shape identity or type differs.");
                frame = s.TextFrame;
                range = ((dynamic)frame).TextRange;
                dynamic r = range;
                string Read() => (string)s.Name == expectedShapeName && (int)s.Type == 17
                    ? WordContext.CleanText((string)r.Text, 2000)
                    : "[text box identity changed]";
                void Write() => r.Text = newText;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set Word text box content",
                    "shape " + shapeIndex + ": " + expectedShapeName,
                    expectedText, newText, Read, Write);
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(frame); OfficeCom.Release(shape); }
        });

    [McpServerTool, Description(
        "Change one named floating Word shape's text wrapping. WdWrapType: " +
        "0=square, 1=tight, 2=through, 3=none, 4=top/bottom, 5=behind, 6=front. " +
        "Requires exact shape anchor/name and expected old mode; native consent.")]
    public static string WordSetFloatingShapeWrap(int documentIndex, string expectedDocumentName,
        int shapeIndex, string expectedShapeName, int expectedAnchorStart,
        int expectedWrapMode, int newWrapMode) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex is < 1 or > 1000 || shapeIndex > (int)d.Shapes.Count ||
                string.IsNullOrWhiteSpace(expectedShapeName) ||
                expectedAnchorStart < 0 || newWrapMode is < 0 or > 6)
                return WordContext.Error("invalid_shape", "Specify a named floating shape and wrap mode 0–6.");
            object? shape = null, anchor = null, wrap = null;
            try
            {
                shape = d.Shapes.Item(shapeIndex);
                dynamic s = shape;
                anchor = s.Anchor;
                wrap = s.WrapFormat;
                dynamic w = wrap;
                string Read() =>
                    (string)s.Name == expectedShapeName &&
                    (int)((dynamic)anchor).Start == expectedAnchorStart
                        ? ((int)w.Type).ToString(CultureInfo.InvariantCulture)
                        : "[shape identity changed]";
                void Write() => w.Type = newWrapMode;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set Word shape text wrapping",
                    "floating shape " + shapeIndex + ": " + expectedShapeName,
                    expectedWrapMode.ToString(CultureInfo.InvariantCulture),
                    newWrapMode.ToString(CultureInfo.InvariantCulture), Read, Write);
            }
            finally { OfficeCom.Release(wrap); OfficeCom.Release(anchor); OfficeCom.Release(shape); }
        });
}
