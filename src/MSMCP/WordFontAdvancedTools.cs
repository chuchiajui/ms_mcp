using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Ten bounded character-formatting capabilities. Targets are exact Word
/// character ranges; writes use the shared default-deny scope, explicit
/// local consent, post-consent identity revalidation and read-after-write.
/// No action, macro, command, save or external process API is used.
/// </summary>
[McpServerToolType]
public static class WordFontAdvancedTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    [McpServerTool, Description(
        "Set/remove text highlight on an exact Word range. WdColorIndex values 0–16; " +
        "0 removes highlighting. Requires expected text, old color and local approval.")]
    public static string WordSetRangeHighlightColor(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedColorIndex, int newColorIndex) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "HighlightColorIndex", expectedColorIndex.ToString(CultureInfo.InvariantCulture),
            newColorIndex.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Enable/disable single strikethrough on an exact Word range. Boolean values: -1=true, 0=false. " +
        "Enabling it also clears double strikethrough in Word.")]
    public static string WordSetFontStrikeThrough(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedValue, int newValue) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "StrikeThrough", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Enable/disable double strikethrough on an exact Word range. Boolean values: -1=true, 0=false. " +
        "Enabling it also clears single strikethrough in Word.")]
    public static string WordSetFontDoubleStrikeThrough(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedValue, int newValue) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "DoubleStrikeThrough", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Enable/disable superscript on an exact Word range. Boolean values: -1=true, 0=false. " +
        "Enabling it also clears subscript in Word.")]
    public static string WordSetFontSuperscript(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedValue, int newValue) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "Superscript", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Enable/disable subscript on an exact Word range. Boolean values: -1=true, 0=false. " +
        "Enabling it also clears superscript in Word.")]
    public static string WordSetFontSubscript(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedValue, int newValue) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "Subscript", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Set character spacing on an exact Word range, in points. Accepts -100 through 100 points. " +
        "This can change line wrapping and pagination.")]
    public static string WordSetFontCharacterSpacing(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, string expectedPoints, string newPoints) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "Spacing", expectedPoints, newPoints);

    [McpServerTool, Description(
        "Set horizontal font scaling on an exact Word range, as a percentage from 1 through 600. " +
        "100 is unchanged; this can change line wrapping and pagination.")]
    public static string WordSetFontScaling(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedPercent, int newPercent) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "Scaling", expectedPercent.ToString(CultureInfo.InvariantCulture),
            newPercent.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Enable/disable small caps on an exact Word range. Boolean values: -1=true, 0=false. " +
        "Enabling it also clears all-caps in Word.")]
    public static string WordSetFontSmallCaps(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedValue, int newValue) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "SmallCaps", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Enable/disable all-caps formatting on an exact Word range. Boolean values: -1=true, 0=false. " +
        "Enabling it also clears small-caps in Word.")]
    public static string WordSetFontAllCaps(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, int expectedValue, int newValue) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "AllCaps", expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description(
        "Set the East Asian font family (Font.NameFarEast) on an exact Word range. " +
        "Requires expected existing font name and local approval; it does not install fonts.")]
    public static string WordSetEastAsianFont(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, string expectedFontName, string newFontName) =>
        Set(documentIndex, expectedDocumentName, start, end, expectedText,
            "NameFarEast", expectedFontName, newFontName);

    private static string Set(int documentIndex, string expectedDocumentName,
        int start, int end, string expectedText, string property,
        string expectedValue, string newValue) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, document) =>
        {
            if (start < 0 || end <= start || expectedText is null ||
                expectedText.Length is < 1 or > 5000 ||
                expectedText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                expectedValue is null || newValue is null ||
                !TryNormalize(property, expectedValue, allowMixed: true, out string oldValue) ||
                !TryNormalize(property, newValue, allowMixed: false, out string nextValue))
                return WordContext.Error("invalid_font_range",
                    "Use a nonempty exact text range (maximum 5000 characters) and valid property values.");

            object? content = null, range = null, font = null;
            try
            {
                content = document.Content;
                int contentEnd = (int)((dynamic)content).End;
                if (end >= contentEnd)
                    return WordContext.Error("invalid_range",
                        "The final document paragraph mark is protected from character formatting.");

                range = document.Range(start, end);
                dynamic r = range;
                bool TextMatches()
                {
                    try
                    {
                        return (int)r.Start == start && (int)r.End == end &&
                            string.Equals((string)r.Text, expectedText, StringComparison.Ordinal);
                    }
                    catch { return false; }
                }
                if (!TextMatches())
                    return WordContext.Error("edit_conflict",
                        "The Word range offsets or exact text do not match the supplied precondition.");

                if (property != "HighlightColorIndex")
                    font = r.Font;
                dynamic f = font!;
                string Read()
                {
                    if (!TextMatches()) return "[range identity or text changed]";
                    return ReadValue(r, f, property);
                }
                void Write() => WriteValue(r, f, property, nextValue);

                string target = $"characters {start}–{end}";
                if (nextValue == "-1")
                {
                    string? counterpart = property switch
                    {
                        "StrikeThrough" => "also clears DoubleStrikeThrough",
                        "DoubleStrikeThrough" => "also clears StrikeThrough",
                        "Superscript" => "also clears Subscript",
                        "Subscript" => "also clears Superscript",
                        "SmallCaps" => "also clears AllCaps",
                        "AllCaps" => "also clears SmallCaps",
                        _ => null
                    };
                    if (counterpart is not null) target += "; Word " + counterpart;
                }

                string originalPath = (string)document.FullName;
                return WordContext.Apply(ct, (object)document, expectedDocumentName, originalPath,
                    "Set Word character formatting: " + property, target,
                    oldValue, nextValue, Read, Write);
            }
            finally
            {
                OfficeCom.Release(font);
                OfficeCom.Release(range);
                OfficeCom.Release(content);
            }
        });

    private static bool TryNormalize(string property, string value,
        bool allowMixed, out string normalized)
    {
        normalized = "";
        if (value is null || value.Length > 120) return false;
        if (allowMixed && value == "9999999")
        {
            normalized = value;
            return true;
        }

        switch (property)
        {
            case "HighlightColorIndex":
                if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture,
                    out int highlight) || highlight is < 0 or > 16) return false;
                normalized = highlight.ToString(CultureInfo.InvariantCulture);
                return true;

            case "StrikeThrough":
            case "DoubleStrikeThrough":
            case "Superscript":
            case "Subscript":
            case "SmallCaps":
            case "AllCaps":
                if (value is not ("-1" or "0")) return false;
                normalized = value;
                return true;

            case "Spacing":
                if (!double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture,
                    out double spacing) || !double.IsFinite(spacing) ||
                    spacing is < -100 or > 100) return false;
                normalized = spacing.ToString("0.##", CultureInfo.InvariantCulture);
                return true;

            case "Scaling":
                if (!int.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture,
                    out int scaling) || scaling is < 1 or > 600) return false;
                normalized = scaling.ToString(CultureInfo.InvariantCulture);
                return true;

            case "NameFarEast":
                if (value.Length > 100 ||
                    value.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                    (!allowMixed && string.IsNullOrWhiteSpace(value))) return false;
                normalized = value.Trim();
                return true;

            default:
                return false;
        }
    }

    private static string ReadValue(dynamic range, dynamic font, string property) => property switch
    {
        "HighlightColorIndex" => Convert.ToString((int)range.HighlightColorIndex, CultureInfo.InvariantCulture) ?? "",
        "StrikeThrough" => Convert.ToString((int)font.StrikeThrough, CultureInfo.InvariantCulture) ?? "",
        "DoubleStrikeThrough" => Convert.ToString((int)font.DoubleStrikeThrough, CultureInfo.InvariantCulture) ?? "",
        "Superscript" => Convert.ToString((int)font.Superscript, CultureInfo.InvariantCulture) ?? "",
        "Subscript" => Convert.ToString((int)font.Subscript, CultureInfo.InvariantCulture) ?? "",
        "Spacing" => Convert.ToDouble(font.Spacing, CultureInfo.InvariantCulture).ToString("0.##", CultureInfo.InvariantCulture),
        "Scaling" => Convert.ToString((int)font.Scaling, CultureInfo.InvariantCulture) ?? "",
        "SmallCaps" => Convert.ToString((int)font.SmallCaps, CultureInfo.InvariantCulture) ?? "",
        "AllCaps" => Convert.ToString((int)font.AllCaps, CultureInfo.InvariantCulture) ?? "",
        "NameFarEast" => Convert.ToString(font.NameFarEast, CultureInfo.InvariantCulture) ?? "",
        _ => throw new ArgumentException("Unsupported Word font property.")
    };

    private static void WriteValue(dynamic range, dynamic font, string property, string value)
    {
        switch (property)
        {
            case "HighlightColorIndex": range.HighlightColorIndex = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "StrikeThrough": font.StrikeThrough = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "DoubleStrikeThrough": font.DoubleStrikeThrough = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "Superscript": font.Superscript = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "Subscript": font.Subscript = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "Spacing": font.Spacing = (float)double.Parse(value, CultureInfo.InvariantCulture); break;
            case "Scaling": font.Scaling = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "SmallCaps": font.SmallCaps = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "AllCaps": font.AllCaps = int.Parse(value, CultureInfo.InvariantCulture); break;
            case "NameFarEast": font.NameFarEast = value; break;
            default: throw new ArgumentException("Unsupported Word font property.");
        }
    }
}
