using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Frequently used picture and drawing controls. Mutations never save.</summary>
[McpServerToolType]
public static class WordGraphicsEssentialTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);
    private static string F(double value) => value.ToString("0.###", CultureInfo.InvariantCulture);

    [McpServerTool, Description(
        "Set one inline Word picture crop edge in points. Requires existing image " +
        "range/type, old crop value, native approval and exact document scope.")]
    public static string WordSetInlinePictureCrop(int documentIndex,
        string expectedDocumentName, int imageIndex, int expectedRangeStart,
        string edge, double expectedCropPt, double newCropPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (imageIndex is < 1 or > 1000 ||
                imageIndex > (int)d.InlineShapes.Count ||
                expectedRangeStart < 0 || edge is not ("left" or "right" or "top" or "bottom") ||
                !double.IsFinite(expectedCropPt) || !double.IsFinite(newCropPt) ||
                expectedCropPt is < -1000 or > 1000 || newCropPt is < -1000 or > 1000)
                return WordContext.Error("invalid_crop", "Use an existing image and crop values between -1000 and 1000 points.");
            object? image = null, range = null, format = null;
            try
            {
                image = d.InlineShapes.Item(imageIndex);
                dynamic pic = image;
                int type = (int)pic.Type;
                if (type is not (3 or 4))
                    return WordContext.Error("not_picture", "InlineShape is not a picture.");
                range = pic.Range;
                dynamic r = range;
                format = pic.PictureFormat;
                dynamic pf = format;
                double Value() => edge switch
                {
                    "left" => (double)pf.CropLeft,
                    "right" => (double)pf.CropRight,
                    "top" => (double)pf.CropTop,
                    "bottom" => (double)pf.CropBottom,
                    _ => throw new InvalidOperationException()
                };
                string Read() => (int)r.Start == expectedRangeStart &&
                    (int)pic.Type == type
                    ? F(Value()) : "[image identity changed]";
                void Write()
                {
                    switch (edge)
                    {
                        case "left": pf.CropLeft = (float)newCropPt; break;
                        case "right": pf.CropRight = (float)newCropPt; break;
                        case "top": pf.CropTop = (float)newCropPt; break;
                        case "bottom": pf.CropBottom = (float)newCropPt; break;
                    }
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Crop Word inline picture " + edge,
                    "inline picture " + imageIndex + " at offset " + expectedRangeStart,
                    F(expectedCropPt), F(newCropPt), Read, Write);
            }
            finally { OfficeCom.Release(format); OfficeCom.Release(range); OfficeCom.Release(image); }
        });

    [McpServerTool, Description(
        "Position one existing named floating Word drawing at new left/top coordinates " +
        "in points; verifies original anchor and coordinates and requires local consent.")]
    public static string WordMoveFloatingShape(int documentIndex,
        string expectedDocumentName, int shapeIndex, string expectedShapeName,
        int expectedAnchorStart, double expectedLeftPt, double expectedTopPt,
        double newLeftPt, double newTopPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex is < 1 or > 1000 || shapeIndex > (int)d.Shapes.Count ||
                string.IsNullOrWhiteSpace(expectedShapeName) || expectedAnchorStart < 0 ||
                new[] { expectedLeftPt, expectedTopPt, newLeftPt, newTopPt }
                    .Any(v => !double.IsFinite(v) || v < -1000 || v > 2000))
                return WordContext.Error("invalid_shape", "Coordinates must be finite and between -1000 and 2000 pt.");
            object? shape = null, anchor = null;
            try
            {
                shape = d.Shapes.Item(shapeIndex);
                dynamic sh = shape;
                anchor = sh.Anchor;
                string Read() =>
                    (string)sh.Name == expectedShapeName &&
                    (int)((dynamic)anchor).Start == expectedAnchorStart
                        ? F((double)sh.Left) + "|" + F((double)sh.Top)
                        : "[shape identity changed]";
                void Write() { sh.Left = (float)newLeftPt; sh.Top = (float)newTopPt; }
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Move Word floating drawing",
                    "shape " + shapeIndex + ": " + expectedShapeName,
                    F(expectedLeftPt) + "|" + F(expectedTopPt),
                    F(newLeftPt) + "|" + F(newTopPt), Read, Write);
            }
            finally { OfficeCom.Release(anchor); OfficeCom.Release(shape); }
        });

    [McpServerTool, Description(
        "Insert a basic rectangle or ellipse into the Word drawing layer anchored to " +
        "an exact body offset. Checks existing shape count, native consent and scope.")]
    public static string WordInsertBasicShape(int documentIndex,
        string expectedDocumentName, int anchorStart, int expectedShapeCount,
        string shapeKind, double leftPt, double topPt, double widthPt, double heightPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (anchorStart < 0 || expectedShapeCount is < 0 or > 1000 ||
                shapeKind is not ("rectangle" or "ellipse") ||
                new[] { leftPt, topPt, widthPt, heightPt }.Any(v => !double.IsFinite(v)) ||
                leftPt is < -1000 or > 2000 || topPt is < -1000 or > 2000 ||
                widthPt is < 10 or > 1000 || heightPt is < 10 or > 1000)
                return WordContext.Error("invalid_shape", "Use rectangle/ellipse and bounded dimensions.");
            object? range = null, created = null, content = null;
            try
            {
                content = d.Content;
                if (anchorStart >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_anchor", "Shape anchor exceeds Word document content.");
                range = d.Range(anchorStart, anchorStart);
                dynamic anchor = range;
                bool Matches() => (int)d.Shapes.Count == expectedShapeCount &&
                    (int)anchor.Start == anchorStart && (int)anchor.End == anchorStart;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Shape count or anchor changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Insert Word " + shapeKind,
                    "anchor position " + anchorStart,
                    expectedShapeCount + " existing floating shapes",
                    shapeKind + " (" + F(widthPt) + " x " + F(heightPt) + " pt)"))
                    return WordContext.Error("cancelled", "User declined shape creation.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Shape anchor or document changed.");
                int type = shapeKind == "rectangle" ? 1 : 9;
                created = d.Shapes.AddShape(type, (float)leftPt, (float)topPt,
                    (float)widthPt, (float)heightPt, range);
                dynamic sh = created;
                int after = (int)d.Shapes.Count;
                return Json(new { status = after == expectedShapeCount + 1
                    ? "applied" : "verification_failed",
                    shapeName = (string)sh.Name, shapeCount = after,
                    saved = false, automaticRollback = false,
                    note = "Inspect exact position and wrap in Word before saving." });
            }
            finally
            {
                OfficeCom.Release(created); OfficeCom.Release(range);
                OfficeCom.Release(content);
            }
        });

    [McpServerTool, Description(
        "Set the RGB fill or line color of a named floating Word shape. " +
        "Checks shape name, anchor, old color and exact document scope.")]
    public static string WordSetShapeRgbColor(int documentIndex,
        string expectedDocumentName, int shapeIndex, string expectedShapeName,
        int expectedAnchorStart, string property,
        int expectedRgb, int newRgb) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex is < 1 or > 1000 || shapeIndex > (int)d.Shapes.Count ||
                string.IsNullOrWhiteSpace(expectedShapeName) || expectedAnchorStart < 0 ||
                property is not ("fill" or "line") ||
                expectedRgb is < 0 or > 16777215 || newRgb is < 0 or > 16777215)
                return WordContext.Error("invalid_color", "Specify fill/line and an RGB integer 0-16777215.");
            object? shape = null, anchor = null, format = null, fore = null;
            try
            {
                shape = d.Shapes.Item(shapeIndex);
                dynamic sh = shape;
                anchor = sh.Anchor;
                format = property == "fill" ? (object)sh.Fill : (object)sh.Line;
                fore = ((dynamic)format).ForeColor;
                dynamic color = fore;
                string Read() => (string)sh.Name == expectedShapeName &&
                    (int)((dynamic)anchor).Start == expectedAnchorStart
                        ? ((int)color.RGB).ToString(CultureInfo.InvariantCulture)
                        : "[shape identity changed]";
                void Write() => color.RGB = newRgb;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set Word floating shape " + property + " RGB",
                    "shape " + shapeIndex + ": " + expectedShapeName,
                    expectedRgb.ToString(CultureInfo.InvariantCulture),
                    newRgb.ToString(CultureInfo.InvariantCulture), Read, Write);
            }
            finally
            {
                OfficeCom.Release(fore); OfficeCom.Release(format);
                OfficeCom.Release(anchor); OfficeCom.Release(shape);
            }
        });
}
