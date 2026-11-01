using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Guarded essential Word styles and page-layout operations. All changes stay
/// unsaved and require native consent plus post-consent revalidation.
/// </summary>
[McpServerToolType]
public static class WordStylePageEssentials
{
    private static string Json(object value) => JsonSerializer.Serialize(value);
    private static string Number(double value) =>
        value.ToString("0.###", CultureInfo.InvariantCulture);

    [McpServerTool, Description(
        "Delete one named CUSTOM Word style by exact style type, name and expected " +
        "total style count. Can reformat any paragraph/text using it. Native " +
        "Windows approval required, built-in styles refused, no automatic save.")]
    public static string WordDeleteCustomStyle(int documentIndex,
        string expectedDocumentName, string styleName, int expectedStyleType,
        int expectedStyleCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (string.IsNullOrWhiteSpace(styleName) ||
                styleName.Length > 100 ||
                expectedStyleType is not (1 or 2) ||
                expectedStyleCount is < 1 or > 5000)
                return WordContext.Error("invalid_style",
                    "Use a named custom paragraph (1) or character (2) style and current style count.");
            object? style = null;
            try
            {
                style = d.Styles.Item(styleName);
                dynamic st = style;
                bool Matches()
                {
                    try
                    {
                        return (int)d.Styles.Count == expectedStyleCount &&
                            (string)st.NameLocal == styleName &&
                            !(bool)st.BuiltIn &&
                            (int)st.Type == expectedStyleType;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Style changed, is built in, or count differs.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("DELETE custom Word style",
                    "style " + styleName,
                    "Custom " + (expectedStyleType == 1 ? "paragraph" : "character") +
                    " style exists",
                    "Delete style. Every existing use may be reformatted; no automatic undo or save"))
                    return WordContext.Error("cancelled", "Local user declined deleting the style.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) ||
                    !Matches())
                    return WordContext.Error("scope_changed",
                        "Style or document changed during confirmation.");
                try
                {
                    st.Delete();
                    int count = (int)d.Styles.Count;
                    return Json(new {
                        status = count == expectedStyleCount - 1
                            ? "applied" : "verification_failed",
                        styleName, styleCount = count,
                        saved = false, automaticRollback = false,
                        note = "Inspect affected text and style references in Word immediately."
                    });
                }
                catch
                {
                    return WordContext.Error("style_delete_failed",
                        "The style may already have been deleted. Inspect Word before retrying.");
                }
            }
            finally { OfficeCom.Release(style); }
        });

    [McpServerTool, Description(
        "Set one section's EVENLY SPACED column layout (at least two columns): " +
        "column spacing in points and vertical line-between setting. Requires " +
        "the exact previous count, spacing, even-spacing and line-between state. " +
        "Existing column count is retained. Native approval; no auto-save.")]
    public static string WordSetSectionColumnLayout(int documentIndex,
        string expectedDocumentName, int sectionIndex,
        int expectedColumnCount, double expectedSpacingPt,
        bool expectedEvenlySpaced, bool expectedLineBetween,
        double newSpacingPt, bool newLineBetween) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex is < 1 or > 100 ||
                sectionIndex > (int)d.Sections.Count ||
                expectedColumnCount is < 2 or > 10 ||
                !double.IsFinite(expectedSpacingPt) ||
                !double.IsFinite(newSpacingPt) ||
                expectedSpacingPt is < 0 or > 300 ||
                newSpacingPt is < 0 or > 300 ||
                !expectedEvenlySpaced)
                return WordContext.Error("invalid_columns",
                    "Select a section with 2–10 evenly spaced columns, spacing 0–300 points.");
            object? section = null, setup = null, columns = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                columns = ((dynamic)setup).TextColumns;
                dynamic c = columns;
                string Format(int count, double spacing, bool even, bool lines) =>
                    count.ToString(CultureInfo.InvariantCulture) + "|" +
                    Number(spacing) + "|" + (even ? "1" : "0") +
                    "|" + (lines ? "1" : "0");
                string Read() => Format((int)c.Count, (double)c.Spacing,
                    (bool)c.EvenlySpaced, (bool)c.LineBetween);
                void Write()
                {
                    c.Spacing = (float)newSpacingPt;
                    c.LineBetween = newLineBetween;
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set Word section column layout",
                    "section " + sectionIndex,
                    Format(expectedColumnCount, expectedSpacingPt,
                        expectedEvenlySpaced, expectedLineBetween),
                    Format(expectedColumnCount, newSpacingPt, true, newLineBetween),
                    Read, Write);
            }
            finally
            {
                OfficeCom.Release(columns); OfficeCom.Release(setup);
                OfficeCom.Release(section);
            }
        });

    [McpServerTool, Description(
        "Change ONE Word page-border side's line style (none=0 or single=1) " +
        "on the selected section. Does not modify other border sides. Exact " +
        "previous border style and native confirmation required; no auto-save.")]
    public static string WordSetSectionPageBorder(int documentIndex,
        string expectedDocumentName, int sectionIndex,
        string side, int expectedLineStyle, int newLineStyle) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex is < 1 or > 100 ||
                sectionIndex > (int)d.Sections.Count ||
                side is not ("top" or "bottom" or "left" or "right") ||
                newLineStyle is not (0 or 1))
                return WordContext.Error("invalid_page_border",
                    "Use top, bottom, left or right and none=0/single=1 line style.");
            object? section = null, borders = null, border = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                borders = ((dynamic)section).Borders;
                int index = side switch
                {
                    "top" => -1,
                    "left" => -2,
                    "bottom" => -3,
                    "right" => -4,
                    _ => throw new InvalidOperationException()
                };
                border = ((dynamic)borders).Item(index);
                dynamic b = border;
                string Read() => ((int)b.LineStyle).ToString(CultureInfo.InvariantCulture);
                void Write() => b.LineStyle = newLineStyle;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Change Word section page border",
                    "section " + sectionIndex + ", " + side,
                    expectedLineStyle.ToString(CultureInfo.InvariantCulture),
                    newLineStyle.ToString(CultureInfo.InvariantCulture), Read, Write);
            }
            finally
            {
                OfficeCom.Release(border); OfficeCom.Release(borders);
                OfficeCom.Release(section);
            }
        });
}
