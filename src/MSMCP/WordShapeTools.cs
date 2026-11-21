using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Word shape operations scoped to existing objects. No arbitrary image files are opened.</summary>
[McpServerToolType]
public static class WordShapeTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);
    private static string F(double value) => value.ToString("0.###", CultureInfo.InvariantCulture);

    [McpServerTool, Description("Inspect one inline Word shape's width/height, aspect-ratio lock and alternative text.")]
    public static string WordInspectInlineShape(int documentIndex, string expectedDocumentName,
        int shapeIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.InlineShapes.Count)
                return WordContext.Error("invalid_shape", "Invalid inline shape index.");
            object? obj = null, range = null;
            try
            {
                obj = d.InlineShapes.Item(shapeIndex);
                dynamic s = obj;
                range = s.Range;
                dynamic r = range;
                return Json(new
                {
                    shapeIndex, rangeStart = (int)r.Start, rangeEnd = (int)r.End,
                    type = (int)s.Type,
                    widthPt = (double)s.Width, heightPt = (double)s.Height,
                    lockAspectRatio = (int)s.LockAspectRatio,
                    altText = WordContext.Short(Convert.ToString(s.AlternativeText), 1000)
                });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(obj); }
        });

    [McpServerTool, Description("Inspect one floating Word shape's stable name, alternative text, size and layout coordinates.")]
    public static string WordInspectFloatingShape(int documentIndex, string expectedDocumentName,
        int shapeIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.Shapes.Count)
                return WordContext.Error("invalid_shape", "Invalid floating shape index.");
            object? obj = null, anchor = null;
            try
            {
                obj = d.Shapes.Item(shapeIndex);
                dynamic s = obj;
                anchor = s.Anchor;
                dynamic a = anchor;
                return Json(new
                {
                    shapeIndex, name = WordContext.Short((string)s.Name, 200),
                    anchorStart = (int)a.Start, anchorEnd = (int)a.End,
                    type = (int)s.Type, widthPt = (double)s.Width, heightPt = (double)s.Height,
                    leftPt = (double)s.Left, topPt = (double)s.Top,
                    lockAspectRatio = (int)s.LockAspectRatio,
                    altText = WordContext.Short(Convert.ToString(s.AlternativeText), 1000)
                });
            }
            finally { OfficeCom.Release(anchor); OfficeCom.Release(obj); }
        });

    [McpServerTool, Description("Set one floating Word shape's alt text with exact old value, expected shape name and local Windows confirmation.")]
    public static string WordSetFloatingShapeAltText(int documentIndex,
        string expectedDocumentName, int shapeIndex, string expectedShapeName,
        int expectedAnchorStart, int expectedAnchorEnd,
        string expectedAlternativeText, string newAlternativeText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.Shapes.Count ||
                string.IsNullOrWhiteSpace(expectedShapeName) ||
                expectedAlternativeText is null || newAlternativeText is null ||
                expectedAlternativeText.Length > 1000 || newAlternativeText.Length > 1000 ||
                expectedAnchorStart < 0 || expectedAnchorEnd < expectedAnchorStart)
                return WordContext.Error("invalid_shape", "Invalid shape, anchor or alt text arguments.");
            object? obj = null, anchor = null;
            try
            {
                obj = d.Shapes.Item(shapeIndex);
                dynamic s = obj;
                anchor = s.Anchor;
                dynamic a = anchor;
                bool Matches() => (string)s.Name == expectedShapeName &&
                    (int)a.Start == expectedAnchorStart && (int)a.End == expectedAnchorEnd;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Shape name or anchor changed.");
                string Read() => Matches()
                    ? (Convert.ToString(s.AlternativeText) ?? "") : "[shape identity changed]";
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set floating shape alternative text", $"shape {shapeIndex}: {expectedShapeName}",
                    expectedAlternativeText, newAlternativeText, Read,
                    () => s.AlternativeText = newAlternativeText);
            }
            finally { OfficeCom.Release(anchor); OfficeCom.Release(obj); }
        });

    [McpServerTool, Description(
        "Resize one already-present inline Word shape by width (points), preserving its existing aspect ratio. " +
        "Requires exact current width and height, locked ratio, local confirmation and read-back checks. " +
        "The image may cause document reflow; no file is saved.")]
    public static string WordResizeInlineShapeWidth(int documentIndex, string expectedDocumentName,
        int shapeIndex, int expectedRangeStart, int expectedRangeEnd,
        double expectedWidthPt, double expectedHeightPt, double newWidthPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.InlineShapes.Count ||
                !double.IsFinite(expectedWidthPt) || !double.IsFinite(expectedHeightPt) ||
                !double.IsFinite(newWidthPt) || expectedRangeStart < 0 ||
                expectedRangeEnd < expectedRangeStart || expectedWidthPt is < 1 or > 1000 ||
                expectedHeightPt is < 1 or > 1000 || newWidthPt is < 1 or > 1000)
                return WordContext.Error("invalid_size", "Widths and heights must be finite points within 1–1000.");

            object? obj = null, range = null;
            try
            {
                obj = d.InlineShapes.Item(shapeIndex);
                dynamic s = obj;
                range = s.Range;
                dynamic r = range;
                bool Matches() => (int)r.Start == expectedRangeStart &&
                    (int)r.End == expectedRangeEnd &&
                    Math.Abs((double)s.Width - expectedWidthPt) <= 0.05 &&
                    Math.Abs((double)s.Height - expectedHeightPt) <= 0.05 &&
                    (int)s.LockAspectRatio == -1; // msoTrue

                if (!Matches())
                    return WordContext.Error("edit_conflict", "Shape geometry changed or aspect ratio isn't locked.");
                if (Math.Abs(expectedWidthPt - newWidthPt) <= 0.05)
                    return Json(new { status = "unchanged", savedByMsmcp = false });

                string initialPath = (string)d.FullName;
                if (!WordContext.Approve("Resize Word inline image",
                    $"inline shape {shapeIndex}",
                    $"width {F(expectedWidthPt)} pt, height {F(expectedHeightPt)} pt",
                    $"new width {F(newWidthPt)} pt, preserve aspect ratio"))
                    return WordContext.Error("cancelled", "User declined image resize.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, initialPath))
                    return WordContext.Error("scope_changed", "Document permission or identity changed.");
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Shape dimensions changed during confirmation.");

                s.Width = newWidthPt;
                double observedWidth = (double)s.Width;
                double observedHeight = (double)s.Height;
                double predictedHeight = expectedHeightPt * newWidthPt / expectedWidthPt;
                bool verified = Math.Abs(observedWidth - newWidthPt) <= 0.1 &&
                    Math.Abs(observedHeight - predictedHeight) <= 0.5;
                return Json(new
                {
                    status = verified ? "applied" : "verification_failed",
                    widthPt = observedWidth, heightPt = observedHeight,
                    savedByMsmcp = false, automaticRollback = false,
                    note = "Inspect image size/layout in Word and use Undo if needed."
                });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(obj); }
        });
}
