using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Explicit Word style management. Never modifies built-in style definitions.
/// All write operations require per-server opt-in, .docx allowlist and a
/// native Windows confirmation that defaults to No.
/// </summary>
[McpServerToolType]
public static class WordStyleTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "Create a new custom paragraph style with its default formatting. Requires the exact expected style count " +
        "and confirmation in Windows; does not modify built-in styles or save the document.")]
    public static string WordCreateParagraphStyle(int documentIndex, string expectedDocumentName,
        string styleName, int expectedStyleCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (string.IsNullOrWhiteSpace(styleName) ||
                styleName.Length > 100 || styleName.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                expectedStyleCount is < 1 or > 5000)
                return WordContext.Error("invalid_style", "New style name must be 1–100 plain characters.");
            if ((int)doc.Styles.Count != expectedStyleCount)
                return WordContext.Error("edit_conflict", "Word styles count differs from expected.");
            if (Exists(doc, styleName))
                return WordContext.Error("already_exists", "A style with this name already exists.");

            string initialPath = (string)doc.FullName;
            if (!WordContext.Approve("Create a Word paragraph style", styleName,
                $"{expectedStyleCount} styles, name unused",
                "Add a new custom paragraph style, initially with default formatting"))
                return WordContext.Error("cancelled", "User declined custom style creation.");

            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(doc, expectedDocumentName, initialPath))
                return WordContext.Error("scope_changed", "Document identity or permission changed.");
            if ((int)doc.Styles.Count != expectedStyleCount || Exists(doc, styleName))
                return WordContext.Error("edit_conflict", "Styles changed during confirmation.");

            object? added = null;
            try
            {
                // Word wdStyleTypeParagraph = 1.
                added = doc.Styles.Add(styleName, 1);
                dynamic style = added;
                bool verified = (int)style.Type == 1 &&
                    !(bool)style.BuiltIn &&
                    string.Equals((string)style.NameLocal, styleName,
                        StringComparison.OrdinalIgnoreCase) &&
                    (int)doc.Styles.Count == expectedStyleCount + 1;
                return Json(new
                {
                    status = verified ? "applied" : "verification_failed",
                    styleName = (string)style.NameLocal, savedByMsmcp = false,
                    automaticRollback = false,
                    note = "Review the new style in Word before assigning it to text."
                });
            }
            finally { OfficeCom.Release(added); }
        });

    [McpServerTool, Description(
        "Rename one existing custom paragraph style. Built-in styles are refused. " +
        "The new name must be unique; all paragraphs using this style continue to use the renamed style.")]
    public static string WordRenameCustomParagraphStyle(int documentIndex,
        string expectedDocumentName, string styleName, string newStyleName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (string.IsNullOrWhiteSpace(styleName) || styleName.Length > 100 ||
                string.IsNullOrWhiteSpace(newStyleName) || newStyleName.Length > 100 ||
                newStyleName.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                string.Equals(styleName, newStyleName, StringComparison.OrdinalIgnoreCase))
                return WordContext.Error("invalid_style", "Style names must be distinct plain names of 1–100 characters.");
            object? selected = null;
            try
            {
                selected = doc.Styles.Item(styleName);
                dynamic st = selected;
                if ((bool)st.BuiltIn || (int)st.Type != 1 ||
                    !string.Equals((string)st.NameLocal, styleName, StringComparison.OrdinalIgnoreCase))
                    return WordContext.Error("not_custom_style", "Only a user-defined paragraph style can be renamed.");
                if (Exists(doc, newStyleName))
                    return WordContext.Error("already_exists", "A style with the new name already exists.");
                string originalPath = (string)doc.FullName;
                return WordContext.Apply(ct, (object)doc, expectedDocumentName, originalPath,
                    "Rename custom Word paragraph style", styleName,
                    styleName, newStyleName,
                    () =>
                    {
                        string currentName = (string)st.NameLocal;
                        if (string.Equals(currentName, styleName, StringComparison.OrdinalIgnoreCase) &&
                            Exists(doc, newStyleName))
                            return "[new style name became occupied]";
                        return !(bool)st.BuiltIn && (int)st.Type == 1
                            ? currentName : "[style identity changed]";
                    },
                    () => st.NameLocal = newStyleName);
            }
            finally { OfficeCom.Release(selected); }
        });

    [McpServerTool, Description(
        "Modify exactly one font property on an existing CUSTOM paragraph style " +
        "(not Word built-in styles): Bold, Italic, Size or Name. Requires expected old " +
        "value and local approval. All text using this style may reformat.")]
    public static string WordSetCustomParagraphStyleFont(int documentIndex,
        string expectedDocumentName, string styleName, string property,
        string expectedValue, string newValue) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (string.IsNullOrWhiteSpace(styleName) || styleName.Length > 100 ||
                expectedValue is null || newValue is null || !Valid(property, newValue))
                return WordContext.Error("invalid_style", "Invalid custom style or font parameter.");

            object? selected = null, font = null;
            try
            {
                selected = doc.Styles.Item(styleName);
                dynamic st = selected;
                if ((bool)st.BuiltIn || (int)st.Type != 1 ||
                    !string.Equals((string)st.NameLocal, styleName,
                        StringComparison.OrdinalIgnoreCase))
                    return WordContext.Error("not_custom_style", "Only an existing user-defined paragraph style is editable.");

                font = st.Font;
                dynamic f = font;
                string Read()
                {
                    if ((bool)st.BuiltIn || (int)st.Type != 1 ||
                        !string.Equals((string)st.NameLocal, styleName,
                            StringComparison.OrdinalIgnoreCase))
                        return "[style identity changed]";
                    return property switch
                    {
                        "Bold" => Convert.ToString((int)f.Bold, CultureInfo.InvariantCulture) ?? "",
                        "Italic" => Convert.ToString((int)f.Italic, CultureInfo.InvariantCulture) ?? "",
                        "Size" => ((double)f.Size).ToString("0.##", CultureInfo.InvariantCulture),
                        "Name" => (string)f.Name,
                        _ => "[invalid property]"
                    };
                }
                void Write()
                {
                    switch (property)
                    {
                        case "Bold": f.Bold = int.Parse(newValue, CultureInfo.InvariantCulture); break;
                        case "Italic": f.Italic = int.Parse(newValue, CultureInfo.InvariantCulture); break;
                        case "Size": f.Size = double.Parse(newValue, CultureInfo.InvariantCulture); break;
                        case "Name": f.Name = newValue; break;
                        default: throw new ArgumentException("Unsupported style font property.");
                    }
                }
                string canonicalNext = property == "Size"
                    ? double.Parse(newValue, CultureInfo.InvariantCulture)
                        .ToString("0.##", CultureInfo.InvariantCulture)
                    : newValue;
                return WordContext.Apply(ct, (object)doc, expectedDocumentName, (string)doc.FullName,
                    "Update custom Word style font " + property,
                    $"style {styleName} (affects all text using it)", expectedValue,
                    canonicalNext, Read, Write);
            }
            finally { OfficeCom.Release(font); OfficeCom.Release(selected); }
        });

    private static bool Exists(dynamic document, string name)
    {
        int count = (int)document.Styles.Count;
        if (count > 5000) return true; // fail closed
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = document.Styles.Item(i);
                dynamic style = item;
                if (string.Equals((string)style.NameLocal, name,
                    StringComparison.OrdinalIgnoreCase)) return true;
            }
            finally { OfficeCom.Release(item); }
        }
        return false;
    }

    private static bool Valid(string property, string value) => property switch
    {
        "Bold" or "Italic" => value is "-1" or "0",
        "Size" => double.TryParse(value, NumberStyles.Float,
            CultureInfo.InvariantCulture, out double size) &&
            double.IsFinite(size) && size is >= 1 and <= 200,
        "Name" => !string.IsNullOrWhiteSpace(value) && value.Length <= 100 &&
            value.IndexOfAny(new[] { '\r', '\n', '\a' }) < 0,
        _ => false
    };
}
