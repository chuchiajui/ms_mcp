using System.ComponentModel;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Essential destructive table edits. Every mutation checks the table's exact
/// Word range and a SHA-256 fingerprint of its complete old contents before
/// and after the native consent prompt. No automatic saving or rollback.
/// </summary>
[McpServerToolType]
public static class WordTableEssentialTools
{
    private static string Json(object obj) => JsonSerializer.Serialize(obj);
    private static string Fingerprint(string text) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(text)));
    private static bool ValidFingerprint(string? value) =>
        value is { Length: 64 } &&
        value.All(c => c is >= '0' and <= '9' or >= 'A' and <= 'F');

    [McpServerTool, Description(
        "Inspect one ordinary Word table and return range, dimensions, full-text SHA-256 " +
        "and bounded preview for guarded delete/row/column/split actions. Read-only.")]
    public static string WordInspectTableSnapshot(int documentIndex, string expectedDocumentName,
        int tableIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (tableIndex is < 1 or > 10000 || tableIndex > (int)d.Tables.Count)
                return WordContext.Error("invalid_table", "Table index is out of range.");
            object? table = null, range = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                range = t.Range;
                dynamic r = range;
                string allText = (string)r.Text;
                if (allText.Length > 100_000)
                    return WordContext.Error("table_too_large", "Table exceeds the 100,000 character inspection limit.");
                int rows = (int)t.Rows.Count;
                int columns = (int)t.Columns.Count;
                return Json(new { tableIndex,
                    rangeStart = (int)r.Start, rows, columns,
                    tableTextSha256 = Fingerprint(allText),
                    textPreview = WordContext.Short(allText, 300),
                    note = "Hash covers all Word table text including cell/paragraph markers." });
            }
            catch
            {
                return WordContext.Error("nonrectangular_table",
                    "This table may contain merges/nesting; exact structural edits are unavailable.");
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(table); }
        });

    [McpServerTool, Description(
        "Delete an entire Word table after verifying its exact start, dimensions, and " +
        "full-text SHA-256. Requires Windows confirmation and changes remain unsaved.")]
    public static string WordDeleteTable(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedRangeStart, int expectedRows, int expectedColumns,
        string expectedTableTextSha256) =>
        Change(documentIndex, expectedDocumentName, "table", tableIndex,
            expectedRangeStart, expectedRows, expectedColumns, expectedTableTextSha256, 0, 0);

    [McpServerTool, Description(
        "Delete a complete row of a simple Word table, preserving other rows. " +
        "Requires current table snapshot and native Windows confirmation.")]
    public static string WordDeleteTableRow(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedRangeStart, int expectedRows, int expectedColumns,
        string expectedTableTextSha256, int rowIndex) =>
        Change(documentIndex, expectedDocumentName, "row", tableIndex,
            expectedRangeStart, expectedRows, expectedColumns, expectedTableTextSha256, rowIndex, 0);

    [McpServerTool, Description(
        "Delete a complete column of a rectangular Word table. Refuses the final column, " +
        "merged/nonuniform tables and stale content. Explicit native approval required.")]
    public static string WordDeleteTableColumn(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedRangeStart, int expectedRows, int expectedColumns,
        string expectedTableTextSha256, int columnIndex) =>
        Change(documentIndex, expectedDocumentName, "column", tableIndex,
            expectedRangeStart, expectedRows, expectedColumns, expectedTableTextSha256, 0, columnIndex);

    [McpServerTool, Description(
        "Split one Word table cell into two columns. Requires current rectangular table " +
        "fingerprint, stable row/column coordinates and native confirmation. Does not save.")]
    public static string WordSplitTableCell(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedRangeStart, int expectedRows, int expectedColumns,
        string expectedTableTextSha256, int rowIndex, int columnIndex) =>
        Change(documentIndex, expectedDocumentName, "split", tableIndex,
            expectedRangeStart, expectedRows, expectedColumns,
            expectedTableTextSha256, rowIndex, columnIndex);

    private static string Change(int documentIndex, string expectedDocumentName,
        string action, int tableIndex, int expectedRangeStart,
        int expectedRows, int expectedColumns, string expectedHash,
        int rowIndex, int columnIndex) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
            ApplyChange(ct, (object)d, expectedDocumentName, action,
                tableIndex, expectedRangeStart, expectedRows,
                expectedColumns, expectedHash, rowIndex, columnIndex));

    private static string ApplyChange(CancellationToken ct, dynamic d,
        string expectedDocumentName, string action, int tableIndex,
        int expectedRangeStart, int expectedRows, int expectedColumns,
        string expectedHash, int rowIndex, int columnIndex)
    {
        if (tableIndex is < 1 or > 10000 || tableIndex > (int)d.Tables.Count ||
            expectedRangeStart < 0 || expectedRows is < 1 or > 200 ||
            expectedColumns is < 1 or > 50 ||
            (long)expectedRows * expectedColumns > 2000 ||
            !ValidFingerprint(expectedHash) ||
            (action == "row" && (expectedRows < 2 || rowIndex < 1 || rowIndex > expectedRows)) ||
            (action == "column" && (expectedColumns < 2 ||
                columnIndex < 1 || columnIndex > expectedColumns)) ||
            (action == "split" && (rowIndex < 1 || rowIndex > expectedRows ||
                columnIndex < 1 || columnIndex > expectedColumns)))
            return WordContext.Error("invalid_table_action",
                "Read WordInspectTableSnapshot and supply its exact range, dimensions and hash.");

        object? table = null, range = null, selected = null, row = null;
        try
        {
            table = d.Tables.Item(tableIndex);
            dynamic t = table;
            range = t.Range;
            dynamic r = range;
            int initialTableCount = (int)d.Tables.Count;

            bool Matches()
            {
                try
                {
                    if ((int)d.Tables.Count != initialTableCount ||
                        (int)r.Start != expectedRangeStart ||
                        (int)t.Rows.Count != expectedRows ||
                        (int)t.Columns.Count != expectedColumns)
                        return false;
                    string contents = (string)r.Text;
                    if (contents.Length > 100_000 || Fingerprint(contents) != expectedHash)
                        return false;
                    // A merged table cannot safely be addressed by row/column.
                    for (int rowNumber = 1; rowNumber <= expectedRows; rowNumber++)
                    {
                        object? oneRow = null;
                        try
                        {
                            oneRow = t.Rows.Item(rowNumber);
                            if ((int)((dynamic)oneRow).Cells.Count != expectedColumns)
                                return false;
                        }
                        finally { OfficeCom.Release(oneRow); }
                    }
                    return true;
                }
                catch { return false; }
            }

            if (!Matches())
                return WordContext.Error("edit_conflict",
                    "Table moved, changed, was merged, or no longer matches the supplied snapshot.");

            string path = (string)d.FullName;
            string label = action switch
            {
                "table" => "delete ENTIRE table",
                "row" => "delete row " + rowIndex,
                "column" => "delete column " + columnIndex,
                "split" => "split cell (" + rowIndex + "," + columnIndex + ") into two",
                _ => "invalid"
            };
            if (!WordContext.Approve("Word table structure: " + label,
                "table " + tableIndex + " at offset " + expectedRangeStart,
                expectedRows + " rows x " + expectedColumns + " columns; hash " +
                    expectedHash[..12],
                "Change table structure; content/formatting may be lost; no automatic undo or save"))
                return WordContext.Error("cancelled", "User declined table mutation.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                return WordContext.Error("scope_changed",
                    "Table or document changed during confirmation.");

            switch (action)
            {
                case "table":
                    t.Delete();
                    break;
                case "row":
                    selected = t.Rows.Item(rowIndex);
                    ((dynamic)selected).Delete();
                    break;
                case "column":
                    selected = t.Columns.Item(columnIndex);
                    ((dynamic)selected).Delete();
                    break;
                case "split":
                    selected = t.Cell(rowIndex, columnIndex);
                    row = t.Rows.Item(rowIndex);
                    int before = (int)((dynamic)row).Cells.Count;
                    ((dynamic)selected).Split(1, 2);
                    int after = (int)((dynamic)row).Cells.Count;
                    return Json(new { status = after == before + 1 ? "applied" : "verification_failed",
                        tableIndex, rowIndex, columnIndex, rowCells = after, saved = false,
                        automaticRollback = false,
                        note = "Inspect cell text and column widths in Word." });
                default:
                    return WordContext.Error("invalid_action", "Unsupported table action.");
            }

            bool verified = action switch
            {
                "table" => (int)d.Tables.Count == initialTableCount - 1,
                "row" => (int)t.Rows.Count == expectedRows - 1,
                "column" => (int)t.Columns.Count == expectedColumns - 1,
                _ => false
            };
            return Json(new { status = verified ? "applied" : "verification_failed",
                action, tableIndex, saved = false, automaticRollback = false,
                note = "Inspect remaining table data and formatting in Word before saving." });
        }
        catch
        {
            return WordContext.Error("table_operation_failed",
                "Word failed to modify the table. It may be partially changed; inspect Word before retrying.");
        }
        finally
        {
            OfficeCom.Release(row); OfficeCom.Release(selected);
            OfficeCom.Release(range); OfficeCom.Release(table);
        }
    }
}
