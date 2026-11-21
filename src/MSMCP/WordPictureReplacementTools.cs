using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Replace one embedded Word picture in place using a previously inspected
/// InlineShape snapshot and an independently approved local image file.
/// </summary>
[McpServerToolType]
public static class WordPictureReplacementTools
{
    private static string F(double value) =>
        value.ToString("0.###", CultureInfo.InvariantCulture);

    [McpServerTool, Description(
        "Replace an existing EMBEDDED inline Word picture with a separately " +
        "allowlisted local PNG/JPG, preserving the previous width and setting " +
        "explicit new alternative text. Uses exact range/dimensions/alt-text " +
        "preconditions and a native confirmation; does not save the DOCX. " +
        "A failed replacement may partially alter the document.")]
    public static string WordReplaceInlinePicture(
        int documentIndex, string expectedDocumentName,
        int imageIndex, int expectedRangeStart, int expectedRangeEnd,
        double expectedWidthPt, double expectedHeightPt,
        string expectedAltText, string newAltText, string newImagePath) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (imageIndex is < 1 or > 1000 || imageIndex > (int)d.InlineShapes.Count ||
                expectedRangeStart < 0 || expectedRangeEnd <= expectedRangeStart ||
                !double.IsFinite(expectedWidthPt) || !double.IsFinite(expectedHeightPt) ||
                expectedWidthPt is < 1 or > 1000 || expectedHeightPt is < 1 or > 1000 ||
                expectedAltText is null || expectedAltText.Length > 1000 ||
                newAltText is null || newAltText.Length > 1000 ||
                !WordCoreTools.ApprovedImagePath(newImagePath, out string imagePath))
                return WordContext.Error("invalid_picture",
                    "Inspect a real inline picture and use a separately allowlisted local image.");

            object? oldImage = null, oldRange = null, created = null;
            try
            {
                oldImage = d.InlineShapes.Item(imageIndex);
                dynamic pic = oldImage;
                oldRange = pic.Range;
                dynamic anchor = oldRange;
                int oldCount = (int)d.InlineShapes.Count;
                string? originalImageHash = WordCoreTools.ImageHash(imagePath);
                if (originalImageHash is null)
                    return WordContext.Error("image_unavailable", "Approved source image cannot be read.");

                bool Matches()
                {
                    try
                    {
                        // Type 3 is wdInlineShapePicture. Linked pictures, OLE
                        // and controls are intentionally not replaceable.
                        return (int)d.InlineShapes.Count == oldCount &&
                            (int)pic.Type == 3 &&
                            (int)anchor.Start == expectedRangeStart &&
                            (int)anchor.End == expectedRangeEnd &&
                            Math.Abs((double)pic.Width - expectedWidthPt) < 0.02 &&
                            Math.Abs((double)pic.Height - expectedHeightPt) < 0.02 &&
                            (Convert.ToString(pic.AlternativeText) ?? "") == expectedAltText &&
                            WordCoreTools.ApprovedImagePath(imagePath, out _) &&
                            WordCoreTools.ImageHash(imagePath) == originalImageHash;
                    }
                    catch { return false; }
                }

                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Picture is linked, identity changed, dimensions/alt text changed or image bytes differ.");
                string documentPath = (string)d.FullName;
                if (!WordContext.Approve("REPLACE Word embedded picture",
                    "inline image " + imageIndex + " at " + expectedRangeStart,
                    "Current picture: " + F(expectedWidthPt) + "×" +
                        F(expectedHeightPt) + " pt; alt=" + WordContext.Short(expectedAltText, 200),
                    "Embed image file: " + imagePath +
                        "; preserve width and apply new alt text; formatting/crop may change"))
                    return WordContext.Error("cancelled", "User declined image replacement.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, documentPath) ||
                    !Matches())
                    return WordContext.Error("scope_changed",
                        "Document, picture or source file changed during approval.");

                try
                {
                    // A noncollapsed InlineShape.Range is replaced by the new
                    // picture per Word's documented InlineShapes.AddPicture.
                    created = d.InlineShapes.AddPicture(imagePath, false, true, oldRange);
                    dynamic added = created;
                    added.LockAspectRatio = -1;
                    added.Width = (float)expectedWidthPt;
                    added.AlternativeText = newAltText;
                    object? newRange = null;
                    bool verified;
                    try
                    {
                        newRange = added.Range;
                        verified = (int)d.InlineShapes.Count == oldCount &&
                            (int)added.Type == 3 &&
                            (int)((dynamic)newRange).Start == expectedRangeStart &&
                            (Convert.ToString(added.AlternativeText) ?? "") == newAltText;
                    }
                    finally { OfficeCom.Release(newRange); }
                    return JsonSerializer.Serialize(new {
                        status = verified ? "applied" : "verification_failed",
                        saved = false, automaticRollback = false,
                        note = "Check image contents, aspect ratio, crop, paragraph wrapping and position in Word."
                    });
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Picture replacement may have partly applied; inspect the document before retrying.");
                }
            }
            finally
            {
                OfficeCom.Release(created); OfficeCom.Release(oldRange);
                OfficeCom.Release(oldImage);
            }
        });
}
