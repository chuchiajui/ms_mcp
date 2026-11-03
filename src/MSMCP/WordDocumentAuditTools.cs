using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Read-only document diagnostics and exact image alternative-text edits.
/// All mutations are performed only on the already-open Word document.
/// </summary>
[McpServerToolType]
public static class WordDocumentAuditTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "Inspect inline Word images that have missing/empty alternative text. " +
        "Returns only image type, Word range and current alt text (max 30). " +
        "This is a limited audit, not a complete Word accessibility checker.")]
    public static string WordAuditInlinePictureAltText(
        int documentIndex, string expectedDocumentName, int startIndex = 1,
        int maxItems = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 10000 || maxItems is < 1 or > 30)
                return WordContext.Error("invalid_page", "Use 1-based startIndex and 1–30 results.");
            int count = (int)d.InlineShapes.Count;
            var results = new List<object>();
            for (int i = startIndex; i <= Math.Min(count, startIndex + maxItems - 1); i++)
            {
                object? shape = null, range = null;
                try
                {
                    shape = d.InlineShapes.Item(i);
                    dynamic sh = shape;
                    if ((int)sh.Type is not (3 or 4)) continue;
                    string alt = Convert.ToString(sh.AlternativeText) ?? "";
                    if (!string.IsNullOrWhiteSpace(alt)) continue;
                    range = sh.Range;
                    results.Add(new { index = i, type = (int)sh.Type,
                        start = (int)((dynamic)range).Start,
                        end = (int)((dynamic)range).End,
                        altText = alt });
                }
                finally { OfficeCom.Release(range); OfficeCom.Release(shape); }
            }
            return Json(new { totalInlineShapes = count, uncheckedBeyondPage = count > startIndex + maxItems - 1,
                missingAltText = results,
                note = "Does not inspect floating shapes, decorative exceptions, headings, tables, or full Microsoft accessibility checks." });
        });

    [McpServerTool, Description(
        "Set alt text of an existing inline Word picture after matching exact " +
        "index, range, type and previous text. Requires native confirmation; " +
        "does not auto-save.")]
    public static string WordSetInlinePictureAltText(
        int documentIndex, string expectedDocumentName, int imageIndex,
        int expectedStart, int expectedEnd, int expectedType,
        string expectedAltText, string newAltText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (imageIndex is < 1 or > 10000 || imageIndex > (int)d.InlineShapes.Count ||
                expectedStart < 0 || expectedEnd <= expectedStart ||
                expectedType is not (3 or 4) ||
                expectedAltText is null || newAltText is null ||
                expectedAltText.Length > 500 || newAltText.Length > 500 ||
                newAltText.IndexOfAny(new[] { '\r', '\n', '\a', '\0' }) >= 0)
                return WordContext.Error("invalid_image_alt", "Inspect image and provide exact type, range and old text.");
            object? shape = null, range = null;
            try
            {
                shape = d.InlineShapes.Item(imageIndex);
                dynamic sh = shape;
                range = sh.Range;
                dynamic r = range;
                string Read() =>
                    (int)sh.Type == expectedType &&
                    (int)r.Start == expectedStart &&
                    (int)r.End == expectedEnd
                        ? Convert.ToString(sh.AlternativeText) ?? ""
                        : "[image identity changed]";
                void Write() => sh.AlternativeText = newAltText;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Change inline picture alternative text",
                    "inline image " + imageIndex + " at " + expectedStart,
                    expectedAltText, newAltText, Read, Write);
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(shape); }
        });

    [McpServerTool, Description(
        "Inspect floating Word shapes with missing alternative text. Read-only; " +
        "not a complete accessibility report.")]
    public static string WordAuditFloatingShapeAltText(
        int documentIndex, string expectedDocumentName, int startIndex = 1,
        int maxItems = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 10000 || maxItems is < 1 or > 30)
                return WordContext.Error("invalid_page", "Use 1-based startIndex and 1–30 results.");
            int count = (int)d.Shapes.Count;
            var result = new List<object>();
            for (int i = startIndex; i <= Math.Min(count, startIndex + maxItems - 1); i++)
            {
                object? shape = null, anchor = null;
                try
                {
                    shape = d.Shapes.Item(i);
                    dynamic sh = shape;
                    string alt;
                    try { alt = Convert.ToString(sh.AlternativeText) ?? ""; }
                    catch { continue; }
                    if (!string.IsNullOrWhiteSpace(alt)) continue;
                    anchor = sh.Anchor;
                    result.Add(new { index = i,
                        shapeName = WordContext.Short(Convert.ToString(sh.Name), 140),
                        anchorStart = (int)((dynamic)anchor).Start, altText = alt });
                }
                finally { OfficeCom.Release(anchor); OfficeCom.Release(shape); }
            }
            return Json(new { totalShapes = count, missingAltText = result,
                note = "Decorative shapes may legitimately have no alt text; inspect manually." });
        });

    [McpServerTool, Description(
        "Set floating shape alt text using its exact name, anchor START and old text; " +
        "lighter locator than WordSetFloatingShapeAltText, with native consent.")]
    public static string WordSetFloatingShapeAltTextByAnchorStart(
        int documentIndex, string expectedDocumentName, int shapeIndex,
        string expectedShapeName, int expectedAnchorStart,
        string expectedAltText, string newAltText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex is < 1 or > 10000 || shapeIndex > (int)d.Shapes.Count ||
                string.IsNullOrWhiteSpace(expectedShapeName) || expectedShapeName.Length > 140 ||
                expectedAnchorStart < 0 || expectedAltText is null || newAltText is null ||
                expectedAltText.Length > 500 || newAltText.Length > 500 ||
                newAltText.IndexOfAny(new[] { '\r', '\n', '\a', '\0' }) >= 0)
                return WordContext.Error("invalid_shape_alt", "Supply exact shape name/anchor and bounded alt text.");
            object? shape = null, anchor = null;
            try
            {
                shape = d.Shapes.Item(shapeIndex);
                dynamic sh = shape;
                anchor = sh.Anchor;
                string Read() =>
                    (string)sh.Name == expectedShapeName &&
                    (int)((dynamic)anchor).Start == expectedAnchorStart
                        ? Convert.ToString(sh.AlternativeText) ?? ""
                        : "[shape identity changed]";
                void Write() => sh.AlternativeText = newAltText;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set floating Word shape alternative text",
                    expectedShapeName + " at " + expectedAnchorStart,
                    expectedAltText, newAltText, Read, Write);
            }
            finally { OfficeCom.Release(anchor); OfficeCom.Release(shape); }
        });

    [McpServerTool, Description(
        "Inspect Word's current Normal style identity, type, font name and size. " +
        "Read-only; Normal style may be localized.")]
    public static string WordInspectDocumentNormalStyle(
        int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? normal = null, font = null;
            try
            {
                normal = d.Styles.Item(-1);
                dynamic st = normal;
                font = st.Font;
                dynamic f = font;
                return Json(new { name = Convert.ToString(st.NameLocal),
                    type = (int)st.Type, builtIn = (bool)st.BuiltIn,
                    fontName = Convert.ToString(f.Name),
                    fontSizePt = Convert.ToString(f.Size, CultureInfo.InvariantCulture),
                    note = "Changing Normal style can reformat all paragraphs inheriting it." });
            }
            finally { OfficeCom.Release(font); OfficeCom.Release(normal); }
        });

    [McpServerTool, Description(
        "Inspect the active Word document's mail-merge state, including " +
        "main document type and data-source name if available. Read-only; " +
        "does not connect to or execute data sources.")]
    public static string WordInspectMailMergeConfiguration(
        int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? merge = null, source = null;
            try
            {
                merge = d.MailMerge;
                dynamic m = merge;
                int state = (int)m.State, mainType = (int)m.MainDocumentType;
                string? sourceName = null;
                try
                {
                    source = m.DataSource;
                    sourceName = WordContext.Short(Convert.ToString(((dynamic)source).Name), 250);
                }
                catch { /* No connected source. Do not initiate connection. */ }
                return Json(new { state, mainDocumentType = mainType,
                    dataSourceName = sourceName,
                    note = "No data source was opened, refreshed, or merged by MSMCP." });
            }
            finally { OfficeCom.Release(source); OfficeCom.Release(merge); }
        });

    [McpServerTool, Description(
        "Inspect a bounded page of native content-control lock, mapping and " +
        "range status. This is diagnostics only; it does not validate all XML schemas.")]
    public static string WordInspectContentControlValidity(
        int documentIndex, string expectedDocumentName,
        int startIndex = 1, int maxItems = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 5000 || maxItems is < 1 or > 30)
                return WordContext.Error("invalid_page", "Use 1-based startIndex and 1–30 entries.");
            int count = (int)d.ContentControls.Count;
            var result = new List<object>();
            for (int i = startIndex; i <= Math.Min(count, startIndex + maxItems - 1); i++)
            {
                object? control = null, mapping = null, range = null;
                try
                {
                    control = d.ContentControls.Item(i);
                    dynamic c = control;
                    mapping = c.XMLMapping; range = c.Range;
                    result.Add(new { index = i,
                        id = WordContext.Short(Convert.ToString(c.ID), 100),
                        type = (int)c.Type, start = (int)((dynamic)range).Start,
                        locked = (bool)c.LockContents || (bool)c.LockContentControl,
                        mapped = (bool)((dynamic)mapping).IsMapped,
                        temporary = (bool)c.Temporary });
                }
                finally
                {
                    OfficeCom.Release(range); OfficeCom.Release(mapping);
                    OfficeCom.Release(control);
                }
            }
            return Json(new { total = count, controls = result,
                note = "Reports structural settings only. Does not certify data validation or Custom XML schema compliance." });
        });
}
