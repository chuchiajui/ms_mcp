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
            object? obj = null;
            try
            {
                obj = d.InlineShapes.Item(shapeIndex);
                dynamic s = obj;
                return Json(new
                {
                    shapeIndex, type = (int)s.Type,
                    widthPt = (double)s.Width, heightPt = (double)s.Height,
                    lockAspectRatio = (int)s.LockAspectRatio,
                    altText = WordContext.Short(Convert.ToString(s.AlternativeText), 1000)
                });
            }
            finally { OfficeCom.Release(obj); }
        });

    [McpServerTool, Description("Inspect one floating Word shape's stable name, alternative text, size and layout coordinates.")]
    public static string WordInspectFloatingShape(int documentIndex, string expectedDocumentName,
        int shapeIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.Shapes.Count)
                return WordContext.Error("invalid_shape", "Invalid floating shape index.");
            object? obj = null;
            try
            {
                obj = d.Shapes.Item(shapeIndex);
                dynamic s = obj;
                return Json(new
                {
                    shapeIndex, name = WordContext.Short((string)s.Name, 200),
                    type = (int)s.Type, widthPt = (double)s.Width, heightPt = (double)s.Height,
                    leftPt = (double)s.Left, topPt = (double)s.Top,
                    lockAspectRatio = (int)s.LockAspectRatio,
                    altText = WordContext.Short(Convert.ToString(s.AlternativeText), 1000)
                });
            }
            finally { OfficeCom.Release(obj); }
        });

    [McpServerTool, Description("Set one floating Word shape's alt text with exact old value, expected shape name and local Windows confirmation.")]
    public static string WordSetFloatingShapeAltText(int documentIndex,
        string expectedDocumentName, int shapeIndex, string expectedShapeName,
        string expectedAlternativeText, string newAlternativeText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.Shapes.Count ||
                string.IsNullOrWhiteSpace(expectedShapeName) ||
                expectedAlternativeText is null || newAlternativeText is null ||
                expectedAlternativeText.Length > 1000 || newAlternativeText.Length > 1000)
                return WordContext.Error("invalid_shape", "Invalid shape or alt text arguments.");
            object? obj = null;
            try
            {
                obj = d.Shapes.Item(shapeIndex);
                dynamic s = obj;
                if ((string)s.Name != expectedShapeName)
                    return WordContext.Error("edit_conflict", "Shape name changed.");
                string Read() => (string)s.Name == expectedShapeName
                    ? (Convert.ToString(s.AlternativeText) ?? "") : "[shape identity changed]";
                return WordContext.Apply(ct, d, expectedDocumentName, (string)d.FullName,
                    "Set floating shape alternative text", $"shape {shapeIndex}: {expectedShapeName}",
                    expectedAlternativeText, newAlternativeText, Read,
                    () => s.AlternativeText = newAlternativeText);
            }
            finally { OfficeCom.Release(obj); }
        });

    [McpServerTool, Description(
        "Resize one already-present inline Word shape by width (points), preserving its existing aspect ratio. " +
        "Requires exact current width and height, locked ratio, local confirmation and read-back checks. " +
        "The image may cause document reflow; no file is saved.")]
    public static string WordResizeInlineShapeWidth(int documentIndex, string expectedDocumentName,
        int shapeIndex, double expectedWidthPt, double expectedHeightPt, double newWidthPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.InlineShapes.Count ||
                !double.IsFinite(expectedWidthPt) || !double.IsFinite(expectedHeightPt) ||
                !double.IsFinite(newWidthPt) || expectedWidthPt is < 1 or > 1000 ||
                expectedHeightPt is < 1 or > 1000 || newWidthPt is < 1 or > 1000)
                return WordContext.Error("invalid_size", "Widths and heights must be finite points within 1–1000.");

            object? obj = null;
            try
            {
                obj = d.InlineShapes.Item(shapeIndex);
                dynamic s = obj;
                bool Matches() => Math.Abs((double)s.Width - expectedWidthPt) <= 0.05 &&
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
            finally { OfficeCom.Release(obj); }
        });
}
