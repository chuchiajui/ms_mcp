using System.ComponentModel;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Safe-bounded tab-delimited Word table conversion without clipboard.</summary>
[McpServerToolType]
public static class WordTableConversionTools
{
    private static string Hash(string text) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));

    [McpServerTool, Description(
        "Convert a simple rectangular Word table into TAB-delimited text, using " +
        "its exact SHA-256 snapshot, dimensions and native consent. No auto-save.")]
    public static string WordConvertTableToText(int documentIndex,
        string expectedDocumentName, int tableIndex, int expectedRangeStart,
        int expectedRows, int expectedColumns, string expectedTableTextSha256) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex is < 1 or > 10000 || tableIndex > (int)d.Tables.Count ||
                expectedRangeStart < 0 || expectedRows is < 1 or > 100 ||
                expectedColumns is < 1 or > 30 || expectedRows * expectedColumns > 500 ||
                expectedTableTextSha256 is not { Length: 64 } ||
                !expectedTableTextSha256.All(c => c is >= '0' and <= '9' or >= 'A' and <= 'F'))
                return WordContext.Error("invalid_table", "Use WordInspectTableSnapshot first; maximum 500 cells.");
            object? table = null, range = null, result = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                range = t.Range;
                dynamic r = range;
                int total = (int)d.Tables.Count;
                bool Matches()
                {
                    try
                    {
                        if ((int)d.Tables.Count != total ||
                            (int)r.Start != expectedRangeStart ||
                            (int)t.Rows.Count != expectedRows ||
                            (int)t.Columns.Count != expectedColumns)
                            return false;
                        string oldText = (string)r.Text;
                        if (oldText.Length > 100_000 || Hash(oldText) != expectedTableTextSha256)
                            return false;
                        for (int i = 1; i <= expectedRows; i++)
                        {
                            object? row = null;
                            try
                            {
                                row = t.Rows.Item(i);
                                if ((int)((dynamic)row).Cells.Count != expectedColumns)
                                    return false;
                            }
                            finally { OfficeCom.Release(row); }
                        }
                        return true;
                    }
                    catch { return false; }
                }
                if (!Matches()) return WordContext.Error("edit_conflict", "Table changed or contains merged cells.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Convert Word TABLE to tab-separated text",
                    "table " + tableIndex + " at " + expectedRangeStart,
                    expectedRows + " x " + expectedColumns + " table",
                    "Plain text; the original table, its layout and its styles will be removed"))
                    return WordContext.Error("cancelled", "User declined conversion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Table or document changed.");
                result = t.ConvertToText(Separator: 1);
                return JsonSerializer.Serialize(new {
                    status = (int)d.Tables.Count == total - 1 ? "applied" : "verification_failed",
                    saved = false, automaticRollback = false,
                    resultPreview = WordContext.Short((string)((dynamic)result).Text, 500),
                    note = "Inspect the text and paragraph structure in Word before saving." });
            }
            finally { OfficeCom.Release(result); OfficeCom.Release(range); OfficeCom.Release(table); }
        });

    [McpServerTool, Description(
        "Convert a single exact tab-delimited text range in the main Word story " +
        "into a rectangular table. All rows must have the same number of columns. " +
        "Native approval and unchanged source text are required.")]
    public static string WordConvertTextToTable(int documentIndex,
        string expectedDocumentName, int start, string expectedDelimitedText,
        int rows, int columns, int expectedTableCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || string.IsNullOrEmpty(expectedDelimitedText) ||
                expectedDelimitedText.Length > 10000 || rows is < 1 or > 50 ||
                columns is < 2 or > 20 || rows * columns > 500 ||
                expectedTableCount is < 0 or > 10000 ||
                expectedDelimitedText.IndexOf('\a') >= 0)
                return WordContext.Error("invalid_text_table", "Use 2–20 tab-delimited columns, up to 500 cells.");
            string[] lines = expectedDelimitedText.TrimEnd('\r').Split('\r');
            if (lines.Length != rows ||
                lines.Any(line => line.Split('\t').Length != columns))
                return WordContext.Error("invalid_text_table", "Text rows and tab-separated column counts must exactly match.");
            object? content = null, range = null, result = null;
            try
            {
                content = d.Content;
                if (start + expectedDelimitedText.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range", "Cannot include document's final paragraph mark.");
                range = d.Range(start, start + expectedDelimitedText.Length);
                dynamic r = range;
                bool Matches() => (int)r.Start == start &&
                    (int)r.End == start + expectedDelimitedText.Length &&
                    (string)r.Text == expectedDelimitedText &&
                    (int)r.Tables.Count == 0 &&
                    (int)r.Fields.Count == 0 &&
                    (int)d.Tables.Count == expectedTableCount;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Table source text or document table count changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Convert Word TEXT to table",
                    "text at " + start + ", " + rows + " x " + columns,
                    WordContext.Short(expectedDelimitedText, 500),
                    "Create a real Word table; tabs/paragraphs become cell structure"))
                    return WordContext.Error("cancelled", "User declined table conversion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Source text or document changed.");
                result = r.ConvertToTable(Separator: 1, NumRows: rows, NumColumns: columns);
                return JsonSerializer.Serialize(new {
                    status = (int)d.Tables.Count == expectedTableCount + 1
                        ? "applied" : "verification_failed",
                    saved = false, automaticRollback = false,
                    note = "Inspect resulting table cell data and widths in Word." });
            }
            finally { OfficeCom.Release(result); OfficeCom.Release(range); OfficeCom.Release(content); }
        });
}
