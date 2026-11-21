using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Bounded legacy Word checkbox form fields. The common Word write
/// gate rejects protected/readonly documents; no tool changes protection.</summary>
[McpServerToolType]
public static class WordLegacyFormTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description(
        "Read a bounded list of legacy Word form fields (type, name, and checkbox " +
        "state only). This is distinct from modern ContentControls; read-only.")]
    public static string WordListLegacyFormFields(int documentIndex,
        string expectedDocumentName, int startIndex = 1, int maxItems = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 20000 || maxItems is < 1 or > 30)
                return WordContext.Error("invalid_page", "startIndex 1+, maxItems 1–30.");
            object? fields = null;
            try
            {
                fields = d.FormFields;
                dynamic collection = fields;
                int count = (int)collection.Count;
                var values = new List<object>();
                for (int i = startIndex; i <= Math.Min(count, startIndex + maxItems - 1); i++)
                {
                    object? field = null, checkbox = null;
                    try
                    {
                        field = collection.Item(i);
                        dynamic item = field;
                        int kind = (int)item.Type;
                        bool? checkedValue = null;
                        if (kind == 71)
                        {
                            checkbox = item.CheckBox;
                            checkedValue = (bool)((dynamic)checkbox).Value;
                        }
                        values.Add(new {
                            index = i, name = WordContext.Short((string)item.Name, 80),
                            type = kind, checkedValue
                        });
                    }
                    finally { OfficeCom.Release(checkbox); OfficeCom.Release(field); }
                }
                return Json(new { total = count, fields = values,
                    note = "Word legacy form fields are not the same as modern content controls." });
            }
            finally { OfficeCom.Release(fields); }
        });

    [McpServerTool, Description(
        "Insert a legacy Word CHECKBOX at a collapsed exact body offset. " +
        "Requires a unique form field name, original count and native consent.")]
    public static string WordInsertLegacyCheckbox(int documentIndex,
        string expectedDocumentName, int position, string expectedLeftText,
        string expectedRightText, string fieldName, int expectedFormFieldCount) =>
        InsertLegacyField(documentIndex, expectedDocumentName, position,
            expectedLeftText, expectedRightText, fieldName, expectedFormFieldCount,
            71, "checkbox");

    [McpServerTool, Description(
        "Insert a legacy Word TEXT INPUT form field at a collapsed body offset. " +
        "Requires unique name, exact old form field count and native consent.")]
    public static string WordInsertLegacyTextInput(int documentIndex,
        string expectedDocumentName, int position, string expectedLeftText,
        string expectedRightText, string fieldName, int expectedFormFieldCount) =>
        InsertLegacyField(documentIndex, expectedDocumentName, position,
            expectedLeftText, expectedRightText, fieldName, expectedFormFieldCount,
            70, "text input");

    private static string InsertLegacyField(int documentIndex,
        string expectedDocumentName, int position, string expectedLeftText,
        string expectedRightText, string fieldName, int expectedFormFieldCount,
        int fieldType, string fieldKind) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (position < 0 || string.IsNullOrWhiteSpace(fieldName) ||
                fieldName.Length > 35 ||
                !fieldName.All(x => char.IsLetterOrDigit(x) || x == '_') ||
                expectedFormFieldCount is < 0 or > 1000 ||
                expectedLeftText is null || expectedRightText is null ||
                expectedLeftText.Length > 80 || expectedRightText.Length > 80 ||
                expectedLeftText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                expectedRightText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_form_field",
                    "Use a unique short form-field name and exact 80-character body anchors.");

            object? body = null, range = null, fields = null, inserted = null;
            try
            {
                body = d.Content;
                if (position < expectedLeftText.Length ||
                    position + expectedRightText.Length >= (int)((dynamic)body).End)
                    return WordContext.Error("invalid_position", "Form field position must lie inside document body.");
                range = d.Range(position, position);
                fields = d.FormFields;
                dynamic target = range, collection = fields;
                bool Matches()
                {
                    object? left = null, right = null;
                    try
                    {
                        if ((int)collection.Count != expectedFormFieldCount ||
                            (int)target.Start != position || (int)target.End != position ||
                            (int)target.Tables.Count != 0 ||
                            (bool)d.Bookmarks.Exists(fieldName))
                            return false;
                        for (int i = 1; i <= expectedFormFieldCount; i++)
                        {
                            object? item = null;
                            try
                            {
                                item = collection.Item(i);
                                if (string.Equals((string)((dynamic)item).Name, fieldName,
                                    StringComparison.OrdinalIgnoreCase))
                                    return false;
                            }
                            finally { OfficeCom.Release(item); }
                        }
                        left = d.Range(position - expectedLeftText.Length, position);
                        right = d.Range(position, position + expectedRightText.Length);
                        return (string)((dynamic)left).Text == expectedLeftText &&
                            (string)((dynamic)right).Text == expectedRightText;
                    }
                    catch { return false; }
                    finally { OfficeCom.Release(right); OfficeCom.Release(left); }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Form field name, count or insertion anchor changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Insert legacy Word " + fieldKind,
                    fieldName + " at position " + position,
                    "No matching legacy form field", "Add a new legacy " + fieldKind + "; no automatic save"))
                    return WordContext.Error("cancelled", "User declined form-field insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document or form field changed during confirmation.");
                inserted = collection.Add(Range: range, Type: fieldType);
                dynamic created = inserted;
                created.Name = fieldName;
                return Json(new {
                    status = (int)collection.Count == expectedFormFieldCount + 1 &&
                        (int)created.Type == fieldType && (string)created.Name == fieldName
                            ? "applied" : "verification_failed",
                    fieldName, saved = false, automaticRollback = false,
                    note = "Inspect the inserted legacy form field in Word. Form protection is not enabled."
                });
            }
            catch
            {
                return WordContext.Error("partial_failure",
                    "Word may have inserted a form field before an error. Inspect fields before retrying.");
            }
            finally
            {
                OfficeCom.Release(inserted); OfficeCom.Release(fields);
                OfficeCom.Release(range); OfficeCom.Release(body);
            }
        });


    [McpServerTool, Description(
        "Set one named legacy Word checkbox's checked state, using exact old " +
        "state and field index/type/name. Requires local approval. Refuses " +
        "protected/read-only DOCX; never saves.")]
    public static string WordSetLegacyCheckboxState(int documentIndex,
        string expectedDocumentName, int fieldIndex, string expectedFieldName,
        bool expectedChecked, bool newChecked) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (fieldIndex is < 1 or > 10000 ||
                fieldIndex > (int)d.FormFields.Count ||
                string.IsNullOrWhiteSpace(expectedFieldName))
                return WordContext.Error("invalid_form_field", "Provide a current Word legacy form-field index/name.");
            object? field = null, checkbox = null;
            try
            {
                field = d.FormFields.Item(fieldIndex);
                dynamic item = field;
                if ((int)item.Type != 71 || (string)item.Name != expectedFieldName)
                    return WordContext.Error("wrong_field", "Form field is not the expected checkbox.");
                checkbox = item.CheckBox;
                dynamic cb = checkbox;
                string Read() =>
                    (int)item.Type == 71 && (string)item.Name == expectedFieldName
                        ? ((bool)cb.Value ? "true" : "false")
                        : "[form field identity changed]";
                void Write() => cb.Value = newChecked;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set Word legacy checkbox",
                    expectedFieldName + " (field " + fieldIndex + ")",
                    expectedChecked ? "true" : "false",
                    newChecked ? "true" : "false", Read, Write);
            }
            finally { OfficeCom.Release(checkbox); OfficeCom.Release(field); }
        });
}
