using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Bounded document variables; not content controls or mail merge.
/// Users must approve each change; values remain in the unsaved DOCX.
/// </summary>
[McpServerToolType]
public static class WordVariableTools
{
    private static string Json(object v) => JsonSerializer.Serialize(v);
    private static bool ValidName(string? n) =>
        !string.IsNullOrWhiteSpace(n) && n.Length <= 80 &&
        n.All(ch => char.IsLetterOrDigit(ch) || ch == '_');

    [McpServerTool, Description(
        "List up to 100 Word document variables with names and bounded values. " +
        "Document variables may contain private content; read access is file-allowlisted.")]
    public static string WordListDocumentVariables(int documentIndex,
        string expectedDocumentName, int startIndex = 1, int pageSize = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 10000 || pageSize is < 1 or > 30)
                return WordContext.Error("invalid_page", "startIndex >=1, pageSize 1-30.");
            object? variables = null;
            try
            {
                variables = d.Variables;
                dynamic vars = variables;
                int count = (int)vars.Count;
                var entries = new List<object>();
                for (int i = startIndex; i <= Math.Min(count, startIndex + pageSize - 1); i++)
                {
                    object? variable = null;
                    try
                    {
                        variable = vars.Item(i);
                        dynamic v = variable;
                        entries.Add(new {
                            index = i, name = WordContext.Short((string)v.Name, 100),
                            value = WordContext.Short((string)v.Value, 1000)
                        });
                    }
                    finally { OfficeCom.Release(variable); }
                }
                return Json(new { total = count, variables = entries,
                    note = "Values are sensitive document data; do not log or publish them." });
            }
            finally { OfficeCom.Release(variables); }
        });

    [McpServerTool, Description(
        "Update an existing named Word document variable using exact old value and " +
        "native approval. Does not modify text directly or auto-save.")]
    public static string WordSetDocumentVariable(int documentIndex,
        string expectedDocumentName, string variableName,
        string expectedValue, string newValue) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (!ValidName(variableName) || expectedValue is null || newValue is null ||
                expectedValue.Length > 2000 || newValue.Length is < 1 or > 2000)
                return WordContext.Error("invalid_variable", "Use a short variable name and a nonempty value up to 2000 characters.");
            object? variable = null;
            try
            {
                variable = d.Variables.Item(variableName);
                dynamic v = variable;
                string Read() => (string)v.Name == variableName
                    ? (string)v.Value : "[variable identity changed]";
                void Write() => v.Value = newValue;
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Set Word document variable",
                    variableName, expectedValue, newValue, Read, Write);
            }
            finally { OfficeCom.Release(variable); }
        });

    [McpServerTool, Description(
        "Create one new Word document variable by exact name and previous variable " +
        "count. Refuses duplicates; native user approval required.")]
    public static string WordAddDocumentVariable(int documentIndex,
        string expectedDocumentName, string variableName,
        string value, int expectedVariableCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (!ValidName(variableName) || string.IsNullOrEmpty(value) ||
                value.Length > 2000 || expectedVariableCount is < 0 or > 10000)
                return WordContext.Error("invalid_variable", "Use a valid name, value and existing count.");
            object? variables = null, added = null;
            try
            {
                variables = d.Variables;
                dynamic vars = variables;
                bool Matches()
                {
                    try
                    {
                        if ((int)vars.Count != expectedVariableCount) return false;
                        for (int i = 1; i <= expectedVariableCount; i++)
                        {
                            object? v = null;
                            try
                            {
                                v = vars.Item(i);
                                if (string.Equals((string)((dynamic)v).Name,
                                    variableName, StringComparison.OrdinalIgnoreCase))
                                    return false;
                            }
                            finally { OfficeCom.Release(v); }
                        }
                        return true;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict", "A variable exists or count changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Add Word document variable",
                    variableName, "No variable with this name",
                    "New value: " + WordContext.Short(value, 250)))
                    return WordContext.Error("cancelled", "User declined variable creation.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Document/variables changed.");
                added = vars.Add(variableName, value);
                return Json(new { status = (int)vars.Count == expectedVariableCount + 1
                    ? "applied" : "verification_failed", variableName, saved = false,
                    automaticRollback = false });
            }
            finally { OfficeCom.Release(added); OfficeCom.Release(variables); }
        });
}
