using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Table operations on an explicitly allowlisted, already-open .docx file.
/// The requested table must retain its range start and rectangular shape
/// through the native Windows consent dialog.
/// </summary>
[McpServerToolType]
public static class WordTableStructureTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    private static string StyleName(object? style)
    {
        if (style is null) return "";
        if (style is string name) return name;
        try { return (string)((dynamic)style).NameLocal; }
        catch { return Convert.ToString(style) ?? ""; }
    }

    [McpServerTool, Description(
        "Inspect a Word table's range identity, rectangular row/column counts, existing style and title. " +
        "Use the returned values as preconditions for structural changes.")]
    public static string WordInspectTable(int documentIndex, string expectedDocumentName,
        int tableIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count)
                return WordContext.Error("invalid_table", "Invalid table index.");
            object? table = null, range = null, style = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                range = t.Range;
                dynamic r = range;
                style = t.Style;
                dynamic st = style;
                int? rows = null, columns = null;
                try { rows = (int)t.Rows.Count; } catch { /* nonuniform/merged */ }
                try { columns = (int)t.Columns.Count; } catch { /* nonuniform/merged */ }
                return Json(new
                {
                    tableIndex, rangeStart = (int)r.Start, rangeEnd = (int)r.End,
                    rows, columns, rectangular = rows.HasValue && columns.HasValue,
                    styleName = StyleName(style),
                    title = WordContext.Short(Convert.ToString(t.Title), 250)
                });
            }
            finally
            {
                OfficeCom.Release(style);
                OfficeCom.Release(range);
                OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description(
        "Append one blank row to a rectangular Word table. Checks table index, " +
        "range start, original row/column counts, local consent and file scope. " +
        "Does not save or delete content; may change layout.")]
    public static string WordAppendTableRow(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedRangeStart, int expectedRows, int expectedColumns) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
            AppendTableDimension(ct, d, expectedDocumentName,
                tableIndex, expectedRangeStart, expectedRows, expectedColumns, row: true));

    [McpServerTool, Description(
        "Append one blank column to a rectangular Word table. Checks table index, " +
        "range start, original row/column counts, local consent and file scope. " +
        "Does not save or delete content; may change layout.")]
    public static string WordAppendTableColumn(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedRangeStart, int expectedRows, int expectedColumns) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
            AppendTableDimension(ct, d, expectedDocumentName,
                tableIndex, expectedRangeStart, expectedRows, expectedColumns, row: false));

    private static string AppendTableDimension(CancellationToken ct, dynamic doc,
        string expectedDocumentName, int tableIndex, int expectedRangeStart,
        int expectedRows, int expectedColumns, bool row)
    {
        if (tableIndex is < 1 or > 10000 || tableIndex > (int)doc.Tables.Count ||
            expectedRangeStart < 0 || expectedRows is < 1 or > 200 ||
            expectedColumns is < 1 or > 50 || (long)expectedRows * expectedColumns > 2000)
            return WordContext.Error("invalid_table", "Invalid table index or maximum 200 rows, 50 columns and 2000 cells.");

        object? table = null, range = null, collection = null, added = null;
        try
        {
            table = doc.Tables.Item(tableIndex);
            dynamic t = table;
            range = t.Range;
            dynamic r = range;
            collection = row ? (object)t.Rows : (object)t.Columns;
            dynamic c = collection;
            bool Matches()
            {
                try
                {
                    return (int)r.Start == expectedRangeStart &&
                        (int)t.Rows.Count == expectedRows &&
                        (int)t.Columns.Count == expectedColumns &&
                        (int)doc.Tables.Count >= tableIndex;
                }
                catch { return false; } // merged/nonrectangular table
            }

            if (!Matches())
                return WordContext.Error("edit_conflict",
                    "Table identity or dimensions changed, or table contains nonuniform merged cells.");

            string originalPath = (string)doc.FullName;
            string kind = row ? "row" : "column";
            if (!WordContext.Approve("Append Word table " + kind,
                $"table {tableIndex} at offset {expectedRangeStart}",
                $"{expectedRows} rows × {expectedColumns} columns",
                $"{expectedRows + (row ? 1 : 0)} rows × {expectedColumns + (row ? 0 : 1)} columns"))
                return WordContext.Error("cancelled", "Local user declined table change.");

            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(doc, expectedDocumentName, originalPath))
                return WordContext.Error("scope_changed", "Document permission or identity changed during confirmation.");
            if (!Matches())
                return WordContext.Error("edit_conflict", "Table changed during confirmation; nothing was written.");

            // Rows.Add and Columns.Add have optional BeforeRow/BeforeColumn;
            // omitting it appends at the end. See Microsoft's Word COM API docs.
            added = c.Add();
            int observedRows = (int)t.Rows.Count;
            int observedColumns = (int)t.Columns.Count;
            bool verified = observedRows == expectedRows + (row ? 1 : 0) &&
                observedColumns == expectedColumns + (row ? 0 : 1);
            return Json(new
            {
                status = verified ? "applied" : "verification_failed",
                tableIndex, observedRows, observedColumns,
                savedByMsmcp = false, automaticRollback = false,
                note = "Inspect Word layout and use Word Undo if necessary."
            });
        }
        finally
        {
            OfficeCom.Release(added);
            OfficeCom.Release(collection);
            OfficeCom.Release(range);
            OfficeCom.Release(table);
        }
    }

    [McpServerTool, Description(
        "Apply an existing built-in or custom Word table style by exact style name, " +
        "checking current style, table range and rectangular dimensions. " +
        "Requires local Windows approval; may change table layout.")]
    public static string WordSetTableStyle(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedRangeStart, int expectedRows, int expectedColumns,
        string expectedStyleName, string newStyleName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                expectedRangeStart < 0 || expectedRows < 1 || expectedColumns < 1 ||
                string.IsNullOrWhiteSpace(expectedStyleName) ||
                string.IsNullOrWhiteSpace(newStyleName) || newStyleName.Length > 150)
                return WordContext.Error("invalid_table_style", "Invalid table or style arguments.");

            object? table = null, range = null, selected = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                range = t.Range;
                dynamic r = range;
                if ((int)r.Start != expectedRangeStart ||
                    (int)t.Rows.Count != expectedRows ||
                    (int)t.Columns.Count != expectedColumns)
                    return WordContext.Error("edit_conflict", "Table shape/identity differs from expected.");

                // wdStyleTypeTable = 3. Verify before showing the consent dialog.
                selected = d.Styles.Item(newStyleName);
                dynamic st = selected;
                if ((int)st.Type != 3)
                    return WordContext.Error("invalid_table_style", "The requested style is not a Word table style.");
                string canonicalName = (string)st.NameLocal;
                string Read()
                {
                    try
                    {
                        if ((int)r.Start != expectedRangeStart ||
                            (int)t.Rows.Count != expectedRows ||
                            (int)t.Columns.Count != expectedColumns)
                            return "[table identity changed]";
                        object? current = null;
                        try
                        {
                            current = t.Style;
                            return StyleName(current);
                        }
                        finally { OfficeCom.Release(current); }
                    }
                    catch { return "[table identity changed]"; }
                }
                return WordContext.Apply(ct, d, expectedDocumentName, (string)d.FullName,
                    "Apply Word table style", $"table {tableIndex}, range {expectedRangeStart}",
                    expectedStyleName, canonicalName, Read, () => t.Style = canonicalName);
            }
            finally
            {
                OfficeCom.Release(selected);
                OfficeCom.Release(range);
                OfficeCom.Release(table);
            }
        });
}
