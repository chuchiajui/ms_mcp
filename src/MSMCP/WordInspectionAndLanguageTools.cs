using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Read-only Word diagnostics and a bounded legacy text-field editor.
/// Does not call remote language services, execute macros or save documents.
/// </summary>
[McpServerToolType]
public static class WordInspectionAndLanguageTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    [McpServerTool, Description(
        "Read the native Word document compatibility mode and save format for " +
        "an explicitly allowlisted open document. Does not change compatibility.")]
    public static string WordInspectCompatibilityMode(
        int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? app = null;
            try
            {
                app = d.Application;
                dynamic word = app;
                return Json(new
                {
                    compatibilityMode = (int)d.CompatibilityMode,
                    saveFormat = (int)d.SaveFormat,
                    wordVersion = WordContext.Short(Convert.ToString(word.Version), 30),
                    saved = (bool)d.Saved,
                    note = "CompatibilityMode is the mode Word reports, not a guarantee of all features."
                });
            }
            finally { OfficeCom.Release(app); }
        });

    [McpServerTool, Description(
        "Inspect explicit proofing language IDs and NoProofing for an exact, " +
        "bounded existing text span. This reports Word's assigned language; " +
        "it does not infer the language using an external service.")]
    public static string WordInspectRangeProofingLanguage(
        int documentIndex, string expectedDocumentName, int start, string expectedText) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (start < 0 || string.IsNullOrEmpty(expectedText) ||
                expectedText.Length > 2000 ||
                expectedText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_language_range",
                    "Supply a plain-text span of 1–2000 characters with exact offset.");
            object? content = null, span = null;
            try
            {
                content = d.Content;
                if (start + expectedText.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Span includes final Word paragraph marker.");
                span = d.Range(start, start + expectedText.Length);
                dynamic r = span;
                if ((int)r.Start != start || (string)r.Text != expectedText)
                    return WordContext.Error("edit_conflict", "Text span changed.");
                return Json(new {
                    start, length = expectedText.Length,
                    languageId = (int)r.LanguageID,
                    languageIdFarEast = (int)r.LanguageIDFarEast,
                    noProofing = (int)r.NoProofing,
                    note = "Mixed-language ranges can return Word's mixed/undefined values."
                });
            }
            finally { OfficeCom.Release(span); OfficeCom.Release(content); }
        });

    [McpServerTool, Description(
        "Inspect Word's existing document protection, read-only status and IRM " +
        "enabled flag. Does not enumerate people or grant/revoke permissions.")]
    public static string WordInspectPermissionStatus(
        int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? permission = null;
            bool? irmEnabled = null;
            try
            {
                try
                {
                    permission = d.Permission;
                    irmEnabled = (bool)((dynamic)permission).Enabled;
                }
                catch
                {
                    irmEnabled = null; // Unsupported/no IRM provider.
                }
                return Json(new {
                    protectionType = (int)d.ProtectionType,
                    readOnly = (bool)d.ReadOnly,
                    saved = (bool)d.Saved,
                    rightsManaged = irmEnabled,
                    note = irmEnabled is null
                        ? "IRM status not exposed by this Office configuration."
                        : "IRM enabled does not describe a user's effective privileges. No identities were read."
                });
            }
            finally { OfficeCom.Release(permission); }
        });

    [McpServerTool, Description(
        "Read a bounded page of Word built-in document metadata properties " +
        "(for example Author, Last Author, Comments). Some values can contain " +
        "private information. Undefined properties are reported unavailable.")]
    public static string WordInspectPrivacyMetadata(
        int documentIndex, string expectedDocumentName,
        int startIndex = 1, int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 1000 || pageSize is < 1 or > 30)
                return WordContext.Error("invalid_page", "Use startIndex 1–1000, pageSize 1–30.");
            object? props = null;
            try
            {
                props = d.BuiltInDocumentProperties;
                dynamic all = props;
                int count = (int)all.Count;
                var entries = new List<object>();
                for (int i = startIndex; i <= Math.Min(count, startIndex + pageSize - 1); i++)
                {
                    object? property = null;
                    try
                    {
                        property = all.Item(i);
                        dynamic p = property;
                        string name = WordContext.Short(Convert.ToString(p.Name), 100);
                        string? value;
                        try { value = WordContext.Short(Convert.ToString(p.Value), 500); }
                        catch { value = null; } // Word throws on unset properties.
                        entries.Add(new { index = i, name, value,
                            available = value is not null });
                    }
                    finally { OfficeCom.Release(property); }
                }
                return Json(new { total = count, entries,
                    note = "This is an inspection of built-in metadata only; it does not remove personal information, inspect hidden text, or certify document privacy." });
            }
            finally { OfficeCom.Release(props); }
        });

    [McpServerTool, Description(
        "Read up to 30 synonyms for a word from Microsoft Word's locally " +
        "available thesaurus, using a specified installed proofing language. " +
        "Read-only; does not translate or replace document text.")]
    public static string WordThesaurusSuggestions(
        int documentIndex, string expectedDocumentName, string word,
        int languageId = 1033, int meaningIndex = 1, int maxResults = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (string.IsNullOrWhiteSpace(word) || word.Length > 80 ||
                word.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                languageId is < 1 or > 65535 ||
                meaningIndex is < 1 or > 30 || maxResults is < 1 or > 30)
                return WordContext.Error("invalid_thesaurus",
                    "Supply 1–80 characters, language ID, meaning index 1–30 and maxResults 1–30.");
            object? app = null, info = null;
            try
            {
                app = d.Application;
                info = ((dynamic)app).SynonymInfo(word, languageId);
                dynamic lookup = info;
                int count = (int)lookup.MeaningCount;
                if (meaningIndex > count)
                    return Json(new {
                        word, languageId, meaningCount = count,
                        synonyms = Array.Empty<string>(),
                        note = "No matching meaning in installed Word thesaurus."
                    });
                object? raw = lookup.SynonymList(meaningIndex);
                var entries = new List<string>();
                if (raw is Array array)
                {
                    for (int i = array.GetLowerBound(0);
                         i <= array.GetUpperBound(0) && entries.Count < maxResults; i++)
                        entries.Add(WordContext.Short(Convert.ToString(array.GetValue(i)), 100));
                }
                return Json(new {
                    word, languageId, meaningIndex, meaningCount = count,
                    synonyms = entries,
                    note = "Suggestions come from Word's installed thesaurus; no document changes were made."
                });
            }
            finally { OfficeCom.Release(info); OfficeCom.Release(app); }
        });

    [McpServerTool, Description(
        "Set the RESULT of one already-existing legacy Word TEXT INPUT form field. " +
        "Requires exact field index, name, existing result and local confirmation. " +
        "Does not change document protection or automatically save.")]
    public static string WordSetLegacyTextInputResult(
        int documentIndex, string expectedDocumentName, int fieldIndex,
        string expectedFieldName, string expectedResult, string newResult) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (fieldIndex is < 1 or > 10000 || fieldIndex > (int)d.FormFields.Count ||
                string.IsNullOrWhiteSpace(expectedFieldName) ||
                expectedFieldName.Length > 80 ||
                expectedResult is null || expectedResult.Length > 255 ||
                newResult is null || newResult.Length > 255 ||
                expectedResult.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                newResult.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_form_text",
                    "Supply an existing legacy text input, exact old result and max 255 characters.");
            object? field = null, input = null;
            try
            {
                field = d.FormFields.Item(fieldIndex);
                dynamic f = field;
                if ((int)f.Type != 70 ||
                    !string.Equals((string)f.Name, expectedFieldName, StringComparison.Ordinal))
                    return WordContext.Error("wrong_field",
                        "The selected field is not the named legacy text input.");
                input = f.TextInput;
                if (!(bool)((dynamic)input).Valid)
                    return WordContext.Error("invalid_input", "Word does not expose a valid TextInput object.");
                string Read()
                {
                    try
                    {
                        return (int)f.Type == 70 &&
                               (string)f.Name == expectedFieldName
                            ? (string)f.Result : "[field identity changed]";
                    }
                    catch { return "[field unreadable]"; }
                }
                void Write() => f.Result = newResult;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set legacy Word text-input result",
                    expectedFieldName + " (field " + fieldIndex + ")",
                    expectedResult, newResult, Read, Write);
            }
            finally { OfficeCom.Release(input); OfficeCom.Release(field); }
        });

    [McpServerTool, Description(
        "Read native properties of an existing legacy Word TEXT INPUT field: " +
        "type, default text, displayed result, format and width. Read-only.")]
    public static string WordInspectLegacyTextInputOptions(
        int documentIndex, string expectedDocumentName, int fieldIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (fieldIndex is < 1 or > 10000 || fieldIndex > (int)d.FormFields.Count)
                return WordContext.Error("invalid_form_field", "Select an existing Word form field.");
            object? field = null, input = null;
            try
            {
                field = d.FormFields.Item(fieldIndex);
                dynamic f = field;
                if ((int)f.Type != 70)
                    return WordContext.Error("wrong_field", "Field is not a legacy text input.");
                input = f.TextInput;
                dynamic t = input;
                if (!(bool)t.Valid)
                    return WordContext.Error("invalid_input", "Word reported an invalid text input.");
                return Json(new {
                    fieldIndex,
                    fieldName = WordContext.Short((string)f.Name, 100),
                    inputType = (int)t.Type,
                    defaultText = WordContext.Short((string)t.Default, 255),
                    resultText = WordContext.Short((string)f.Result, 255),
                    format = WordContext.Short((string)t.Format, 100),
                    widthPt = (int)t.Width,
                    note = "Field result and default may contain private information."
                });
            }
            finally { OfficeCom.Release(input); OfficeCom.Release(field); }
        });

    [McpServerTool, Description(
        "Change the DEFAULT value of one named legacy Word text-input form field " +
        "(not the current Result). Requires exact original default, field name, " +
        "index, local approval, and read-back. Max 255 characters; no auto-save.")]
    public static string WordSetLegacyTextInputDefault(
        int documentIndex, string expectedDocumentName, int fieldIndex,
        string expectedFieldName, string expectedDefault, string newDefault) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (fieldIndex is < 1 or > 10000 || fieldIndex > (int)d.FormFields.Count ||
                string.IsNullOrWhiteSpace(expectedFieldName) ||
                expectedFieldName.Length > 80 ||
                expectedDefault is null || expectedDefault.Length > 255 ||
                newDefault is null || newDefault.Length > 255 ||
                expectedDefault.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                newDefault.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_default", "Specify a text field and bounded old/new default.");
            object? field = null, input = null;
            try
            {
                field = d.FormFields.Item(fieldIndex);
                dynamic f = field;
                if ((int)f.Type != 70 ||
                    (string)f.Name != expectedFieldName)
                    return WordContext.Error("wrong_field", "Field index/name/type does not match.");
                input = f.TextInput;
                dynamic t = input;
                if (!(bool)t.Valid)
                    return WordContext.Error("invalid_text_input", "Word text input is invalid.");
                string Read() =>
                    (int)f.Type == 70 && (string)f.Name == expectedFieldName && (bool)t.Valid
                        ? (string)t.Default : "[form field identity changed]";
                void Write() => t.Default = newDefault;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Change legacy text form default",
                    expectedFieldName + " (form field " + fieldIndex + ")",
                    expectedDefault, newDefault, Read, Write);
            }
            finally { OfficeCom.Release(input); OfficeCom.Release(field); }
        });

}
