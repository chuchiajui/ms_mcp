using System.ComponentModel;
using System.Globalization;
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
    private static string F(double value) => value.ToString("0.###", System.Globalization.CultureInfo.InvariantCulture);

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
                    title = WordContext.Short(Convert.ToString(t.Title), 250),
                    allowAutoFit = (bool)t.AllowAutoFit,
                    preferredWidthPt = (double)t.PreferredWidth,
                    preferredWidthType = (int)t.PreferredWidthType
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
        "Set Word table AutoFit behavior: 0=fixed, 1=fit contents, 2=fit window. " +
        "Checks exact table range/shape and old AllowAutoFit state; local confirmation required. " +
        "The table may resize and reflow.")]
    public static string WordSetTableAutoFitBehavior(int documentIndex,
        string expectedDocumentName, int tableIndex, int expectedTableRangeStart,
        int expectedRows, int expectedColumns, bool expectedAllowAutoFit, int newBehavior) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                expectedTableRangeStart < 0 || expectedRows is < 1 or > 200 ||
                expectedColumns is < 1 or > 50 || newBehavior is < 0 or > 2)
                return WordContext.Error("invalid_autofit", "Invalid table or AutoFit behavior (0 fixed, 1 contents, 2 window).");
            object? table = null, range = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                range = t.Range;
                dynamic r = range;
                bool Matches() => (int)r.Start == expectedTableRangeStart &&
                    (int)t.Rows.Count == expectedRows && (int)t.Columns.Count == expectedColumns &&
                    (bool)t.AllowAutoFit == expectedAllowAutoFit;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Table range, shape or AutoFit state changed.");
                string originalPath = (string)d.FullName;
                string label = newBehavior switch {
                    0 => "fixed table dimensions",
                    1 => "automatically fit cell contents",
                    2 => "automatically fit document window",
                    _ => "invalid"
                };
                if (!WordContext.Approve("Change Word table AutoFit",
                    $"table {tableIndex}, range {expectedTableRangeStart}",
                    $"AllowAutoFit={expectedAllowAutoFit}",
                    label))
                    return WordContext.Error("cancelled", "User declined table AutoFit change.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Table changed during confirmation.");
                t.AutoFitBehavior(newBehavior);
                bool expectedResult = newBehavior != 0;
                bool verified = (bool)t.AllowAutoFit == expectedResult;
                return Json(new {
                    status = verified ? "applied" : "verification_failed",
                    behavior = newBehavior, allowAutoFit = (bool)t.AllowAutoFit,
                    preferredWidthPt = (double)t.PreferredWidth,
                    savedByMsmcp = false, automaticRollback = false,
                    note = "AutoFit can resize columns and change wrapping/page layout; inspect the table in Word."
                });
            }
            catch
            {
                return WordContext.Error("autofit_failed", "Word could not change table AutoFit behavior.");
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(table); }
        });

    [McpServerTool, Description("Inspect a table row's exact Word range, height and repeat-header state for a later guarded edit.")]
    public static string WordInspectTableRow(int documentIndex, string expectedDocumentName,
        int tableIndex, int rowIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count)
                return WordContext.Error("invalid_table", "Invalid table index.");
            object? table = null, row = null, range = null, tableRange = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if (rowIndex < 1 || rowIndex > (int)t.Rows.Count)
                    return WordContext.Error("invalid_row", "Invalid table row index or nonuniform table.");
                tableRange = t.Range;
                row = t.Rows.Item(rowIndex);
                dynamic rr = row;
                range = rr.Range;
                dynamic r = range;
                return Json(new {
                    tableIndex, rowIndex, tableRangeStart = (int)((dynamic)tableRange).Start,
                    rangeStart = (int)r.Start, rangeEnd = (int)r.End,
                    heightPt = (int)rr.HeightRule == 0 ? (double?)null : (double)rr.Height,
                    heightValue = (int)rr.HeightRule == 0 ? "auto" : F((double)rr.Height),
                    heightRule = (int)rr.HeightRule, repeatHeader = (int)rr.HeadingFormat
                });
            }
            catch
            {
                return WordContext.Error("nonrectangular_table", "Word could not inspect this row, often due to merged cells.");
            }
            finally { OfficeCom.Release(tableRange); OfficeCom.Release(range); OfficeCom.Release(row); OfficeCom.Release(table); }
        });

    [McpServerTool, Description("Inspect one Word table column's range boundaries and width. Refuses nonuniform merged-cell columns.")]
    public static string WordInspectTableColumn(int documentIndex, string expectedDocumentName,
        int tableIndex, int columnIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count)
                return WordContext.Error("invalid_table", "Invalid table index.");
            object? table = null, column = null, cells = null, first = null, last = null,
                firstRange = null, lastRange = null, tableRange = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if (columnIndex < 1 || columnIndex > (int)t.Columns.Count)
                    return WordContext.Error("invalid_column", "Invalid table column index or nonuniform table.");
                column = t.Columns.Item(columnIndex);
                dynamic col = column;
                cells = col.Cells;
                dynamic cs = cells;
                int count = (int)cs.Count;
                if (count < 1) return WordContext.Error("empty_column", "Column has no accessible cells.");
                first = cs.Item(1);
                last = cs.Item(count);
                firstRange = ((dynamic)first).Range;
                lastRange = ((dynamic)last).Range;
                tableRange = t.Range;
                return Json(new {
                    tableIndex, columnIndex, tableRangeStart = (int)((dynamic)tableRange).Start,
                    rangeStart = (int)((dynamic)firstRange).Start,
                    rangeEnd = (int)((dynamic)lastRange).End,
                    widthPt = (double)col.Width, cells = count
                });
            }
            catch
            {
                return WordContext.Error("nonrectangular_table", "Word could not inspect this column, often due to merged cells.");
            }
            finally
            {
                OfficeCom.Release(tableRange); OfficeCom.Release(lastRange);
                OfficeCom.Release(firstRange); OfficeCom.Release(last);
                OfficeCom.Release(first); OfficeCom.Release(cells);
                OfficeCom.Release(column); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description("Set a Word table row's height in points while preserving its current HeightRule (Auto becomes AtLeast). Checks table/row ranges and old height.")]
    public static string WordSetTableRowHeight(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedTableRangeStart, int rowIndex,
        int expectedRowRangeStart, int expectedRowRangeEnd,
        int expectedRows, int expectedColumns, int expectedHeightRule,
        string expectedHeightValue, double newHeightPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                expectedTableRangeStart < 0 || rowIndex < 1 ||
                expectedRows is < 1 or > 200 || expectedColumns is < 1 or > 50 ||
                expectedHeightRule is < 0 or > 2 ||
                expectedHeightValue is null ||
                (expectedHeightRule == 0
                    ? expectedHeightValue != "auto"
                    : !double.TryParse(expectedHeightValue,
                        System.Globalization.NumberStyles.Float,
                        System.Globalization.CultureInfo.InvariantCulture, out double expectedHeight) ||
                      !double.IsFinite(expectedHeight) || expectedHeight is < 0 or > 2000) ||
                !double.IsFinite(newHeightPt) || newHeightPt is < 1 or > 1000)
                return WordContext.Error("invalid_row_height", "Invalid table row or point values.");
            object? table = null, row = null, range = null, tableRange = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if ((int)t.Rows.Count != expectedRows || (int)t.Columns.Count != expectedColumns)
                    return WordContext.Error("edit_conflict", "Table shape changed.");
                tableRange = t.Range;
                if ((int)((dynamic)tableRange).Start != expectedTableRangeStart)
                    return WordContext.Error("edit_conflict", "Table range changed.");
                row = t.Rows.Item(rowIndex);
                dynamic rr = row;
                range = rr.Range;
                dynamic r = range;
                bool Matches() => (int)((dynamic)tableRange).Start == expectedTableRangeStart &&
                    (int)r.Start == expectedRowRangeStart && (int)r.End == expectedRowRangeEnd &&
                    (int)t.Rows.Count == expectedRows && (int)t.Columns.Count == expectedColumns &&
                    (int)rr.HeightRule == expectedHeightRule &&
                    (expectedHeightRule == 0 ||
                        Math.Abs((double)rr.Height -
                            double.Parse(expectedHeightValue,
                                System.Globalization.CultureInfo.InvariantCulture)) <= 0.1);
                if (!Matches()) return WordContext.Error("edit_conflict", "Row identity or height changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Set Word table row minimum height",
                    $"table {tableIndex}, row {rowIndex}",
                    expectedHeightValue == "auto" ? "automatic height" : $"{expectedHeightValue} pt",
                    $"{F(newHeightPt)} pt (preserve current height rule)"))
                    return WordContext.Error("cancelled", "User declined row height change.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if (!Matches()) return WordContext.Error("edit_conflict", "Row changed during confirmation.");
                rr.Height = newHeightPt; // preserves the row's existing HeightRule
                double observed = (double)rr.Height;
                return Json(new { status = Math.Abs(observed - newHeightPt) <= 0.1
                    ? "applied" : "verification_failed", heightPt = observed,
                    heightRule = (int)rr.HeightRule, savedByMsmcp = false,
                    automaticRollback = false });
            }
            catch { return WordContext.Error("table_operation_failed", "Word rejected the row height operation; inspect the table manually."); }
            finally
            {
                OfficeCom.Release(tableRange); OfficeCom.Release(range);
                OfficeCom.Release(row); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description("Set one Word table column width in points. Uses the first/last cell ranges as identity and refuses merged/nonuniform columns.")]
    public static string WordSetTableColumnWidth(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedTableRangeStart, int columnIndex,
        int expectedColumnRangeStart, int expectedColumnRangeEnd,
        int expectedRows, int expectedColumns, double expectedWidthPt, double newWidthPt) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                expectedTableRangeStart < 0 || columnIndex < 1 ||
                expectedRows is < 1 or > 200 || expectedColumns is < 1 or > 50 ||
                !double.IsFinite(expectedWidthPt) || !double.IsFinite(newWidthPt) ||
                expectedWidthPt is < 1 or > 2000 || newWidthPt is < 1 or > 1000)
                return WordContext.Error("invalid_column_width", "Invalid table column or point values.");
            object? table = null, column = null, cells = null, first = null, last = null,
                firstRange = null, lastRange = null, tableRange = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if ((int)t.Rows.Count != expectedRows || (int)t.Columns.Count != expectedColumns)
                    return WordContext.Error("edit_conflict", "Table shape changed.");
                tableRange = t.Range;
                if ((int)((dynamic)tableRange).Start != expectedTableRangeStart)
                    return WordContext.Error("edit_conflict", "Table range changed.");
                column = t.Columns.Item(columnIndex);
                dynamic col = column;
                cells = col.Cells;
                dynamic cs = cells;
                int count = (int)cs.Count;
                if (count != expectedRows)
                    return WordContext.Error("nonrectangular_table", "Column cell count differs from row count.");
                first = cs.Item(1); last = cs.Item(count);
                firstRange = ((dynamic)first).Range; lastRange = ((dynamic)last).Range;
                bool Matches() => (int)((dynamic)tableRange).Start == expectedTableRangeStart &&
                    (int)((dynamic)firstRange).Start == expectedColumnRangeStart &&
                    (int)((dynamic)lastRange).End == expectedColumnRangeEnd &&
                    (int)t.Rows.Count == expectedRows && (int)t.Columns.Count == expectedColumns &&
                    Math.Abs((double)col.Width - expectedWidthPt) <= 0.1;
                if (!Matches()) return WordContext.Error("edit_conflict", "Column identity or width changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Set Word table column width",
                    $"table {tableIndex}, column {columnIndex}",
                    $"{F(expectedWidthPt)} pt", $"{F(newWidthPt)} pt"))
                    return WordContext.Error("cancelled", "User declined column width change.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if (!Matches()) return WordContext.Error("edit_conflict", "Column changed during confirmation.");
                col.Width = newWidthPt;
                double observed = (double)col.Width;
                return Json(new { status = Math.Abs(observed - newWidthPt) <= 0.1
                    ? "applied" : "verification_failed", widthPt = observed,
                    savedByMsmcp = false, automaticRollback = false });
            }
            catch { return WordContext.Error("table_operation_failed", "Word rejected the column width operation; inspect the table manually."); }
            finally
            {
                OfficeCom.Release(tableRange); OfficeCom.Release(lastRange);
                OfficeCom.Release(firstRange); OfficeCom.Release(last);
                OfficeCom.Release(first); OfficeCom.Release(cells);
                OfficeCom.Release(column); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description("Enable or disable repeating the first row of a Word table on subsequent pages, with range and old-state checks.")]
    public static string WordSetFirstRowRepeatHeader(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedTableRangeStart, int expectedRows, int expectedColumns,
        int expectedHeaderFormat, int newHeaderFormat) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                expectedTableRangeStart < 0 || expectedRows is < 1 or > 200 ||
                expectedColumns is < 1 or > 50 ||
                expectedHeaderFormat is not (-1 or 0) || newHeaderFormat is not (-1 or 0))
                return WordContext.Error("invalid_header_row", "Header format must be -1 (enabled) or 0 (disabled).");
            object? table = null, row = null, range = null, tableRange = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if ((int)t.Rows.Count != expectedRows || (int)t.Columns.Count != expectedColumns)
                    return WordContext.Error("edit_conflict", "Table shape changed.");
                tableRange = t.Range;
                row = t.Rows.Item(1);
                dynamic rr = row;
                range = rr.Range;
                dynamic r = range;
                bool Matches() => (int)((dynamic)tableRange).Start == expectedTableRangeStart &&
                    (int)t.Rows.Count == expectedRows && (int)t.Columns.Count == expectedColumns &&
                    (int)rr.HeadingFormat == expectedHeaderFormat;
                if (!Matches()) return WordContext.Error("edit_conflict", "Table or first-row header state changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Set repeating Word table header",
                    $"table {tableIndex}, first row ({(int)r.Start}–{(int)r.End})",
                    expectedHeaderFormat.ToString(), newHeaderFormat.ToString()))
                    return WordContext.Error("cancelled", "User declined header row change.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if (!Matches()) return WordContext.Error("edit_conflict", "Table changed during confirmation.");
                rr.HeadingFormat = newHeaderFormat;
                return Json(new { status = (int)rr.HeadingFormat == newHeaderFormat
                    ? "applied" : "verification_failed", repeatHeader = (int)rr.HeadingFormat,
                    savedByMsmcp = false, automaticRollback = false });
            }
            catch { return WordContext.Error("table_operation_failed", "Word rejected the repeat-header operation."); }
            finally
            {
                OfficeCom.Release(tableRange); OfficeCom.Release(range);
                OfficeCom.Release(row); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description("Inspect one Word table cell's exact range, visible text and shading color.")]
    public static string WordInspectTableCellFormatting(int documentIndex,
        string expectedDocumentName, int tableIndex, int rowIndex, int columnIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count)
                return WordContext.Error("invalid_table", "Invalid table index.");
            object? table = null, cell = null, tableRange = null, cellRange = null,
                visibleRange = null, shading = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if (rowIndex < 1 || rowIndex > (int)t.Rows.Count ||
                    columnIndex < 1 || columnIndex > (int)t.Columns.Count)
                    return WordContext.Error("invalid_cell", "Invalid cell coordinates or nonuniform table.");
                tableRange = t.Range;
                cell = t.Cell(rowIndex, columnIndex);
                dynamic c = cell;
                cellRange = c.Range;
                dynamic full = cellRange;
                visibleRange = full.Duplicate;
                dynamic visible = visibleRange;
                if ((int)visible.End - (int)visible.Start >= 2)
                    visible.End = (int)visible.End - 2;
                shading = c.Shading;
                dynamic sh = shading;
                var borders = new List<object>();
                foreach (int edge in new[] { -1, -2, -3, -4 })
                {
                    object? border = null;
                    try
                    {
                        border = c.Borders.Item(edge);
                        dynamic bd = border;
                        borders.Add(new {
                            edge, lineStyle = (int)bd.LineStyle,
                            lineWidth = SafeInt(() => (int)bd.LineWidth),
                            color = SafeInt(() => (int)bd.Color),
                            visible = SafeInt(() => (int)bd.Visible)
                        });
                    }
                    catch
                    {
                        borders.Add(new { edge, unavailable = true });
                    }
                    finally { OfficeCom.Release(border); }
                }
                return Json(new {
                    tableIndex, rowIndex, columnIndex,
                    tableRangeStart = (int)((dynamic)tableRange).Start,
                    cellRangeStart = (int)full.Start, cellRangeEnd = (int)full.End,
                    text = WordContext.CleanText((string)visible.Text, 3000),
                    shadingColor = (int)sh.BackgroundPatternColor, borders
                });
            }
            catch
            {
                return WordContext.Error("cell_unavailable", "Word could not inspect this cell, possibly due to merged-cell geometry.");
            }
            finally
            {
                OfficeCom.Release(shading); OfficeCom.Release(visibleRange);
                OfficeCom.Release(cellRange); OfficeCom.Release(tableRange);
                OfficeCom.Release(cell); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description("Set one Word table cell's shading background color using WdColor. Requires exact table/cell range, text and old color; local confirmation required.")]
    public static string WordSetTableCellShadingColor(int documentIndex,
        string expectedDocumentName, int tableIndex, int rowIndex, int columnIndex,
        int expectedTableRangeStart, int expectedCellRangeStart, int expectedCellRangeEnd,
        string expectedCellText, int expectedColor, int newColor) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                rowIndex < 1 || columnIndex < 1 || expectedTableRangeStart < 0 ||
                expectedCellRangeStart < 0 || expectedCellRangeEnd < expectedCellRangeStart ||
                expectedCellText is null || expectedCellText.Length > 3000 ||
                !ValidWordColor(expectedColor) || !ValidWordColor(newColor))
                return WordContext.Error("invalid_cell_shading", "Invalid table cell or WdColor value.");
            object? table = null, cell = null, tableRange = null, cellRange = null,
                visibleRange = null, shading = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if (rowIndex > (int)t.Rows.Count || columnIndex > (int)t.Columns.Count)
                    return WordContext.Error("invalid_cell", "Invalid cell coordinates.");
                tableRange = t.Range;
                cell = t.Cell(rowIndex, columnIndex);
                dynamic c = cell;
                cellRange = c.Range;
                dynamic full = cellRange;
                visibleRange = full.Duplicate;
                dynamic visible = visibleRange;
                if ((int)visible.End - (int)visible.Start >= 2)
                    visible.End = (int)visible.End - 2;
                shading = c.Shading;
                dynamic sh = shading;
                bool Matches() => (int)((dynamic)tableRange).Start == expectedTableRangeStart &&
                    (int)full.Start == expectedCellRangeStart && (int)full.End == expectedCellRangeEnd &&
                    WordContext.CleanText((string)visible.Text, 3000) == expectedCellText;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Table/cell range or visible text changed.");
                string Read() => Matches()
                    ? Convert.ToString((int)sh.BackgroundPatternColor, CultureInfo.InvariantCulture) ?? ""
                    : "[cell identity changed]";
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word table cell shading", $"table {tableIndex}, cell ({rowIndex},{columnIndex})",
                    expectedColor.ToString(CultureInfo.InvariantCulture),
                    newColor.ToString(CultureInfo.InvariantCulture), Read,
                    () => sh.BackgroundPatternColor = newColor);
            }
            catch
            {
                return WordContext.Error("cell_unavailable", "Word could not update this cell, possibly due to merged-cell geometry.");
            }
            finally
            {
                OfficeCom.Release(shading); OfficeCom.Release(visibleRange);
                OfficeCom.Release(cellRange); OfficeCom.Release(tableRange);
                OfficeCom.Release(cell); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description("Set one table cell's top/left/bottom/right border line style. Keeps existing width and color; requires exact cell range/text and old line style.")]
    public static string WordSetTableCellBorderStyle(int documentIndex,
        string expectedDocumentName, int tableIndex, int rowIndex, int columnIndex,
        int expectedTableRangeStart, int expectedCellRangeStart, int expectedCellRangeEnd,
        string expectedCellText, int edge, int expectedLineStyle, int newLineStyle) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex < 1 || tableIndex > (int)d.Tables.Count ||
                rowIndex < 1 || columnIndex < 1 || expectedTableRangeStart < 0 ||
                expectedCellRangeStart < 0 || expectedCellRangeEnd < expectedCellRangeStart ||
                expectedCellText is null || expectedCellText.Length > 3000 ||
                edge is not (-1 or -2 or -3 or -4) ||
                !ValidBorderLineStyle(expectedLineStyle) || !ValidBorderLineStyle(newLineStyle))
                return WordContext.Error("invalid_cell_border", "Use a valid cell, edge (-1 top, -2 left, -3 bottom, -4 right) and supported line style.");
            object? table = null, cell = null, tableRange = null, cellRange = null,
                visibleRange = null, border = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                if (rowIndex > (int)t.Rows.Count || columnIndex > (int)t.Columns.Count)
                    return WordContext.Error("invalid_cell", "Invalid cell coordinates.");
                tableRange = t.Range;
                cell = t.Cell(rowIndex, columnIndex);
                dynamic c = cell;
                cellRange = c.Range;
                dynamic full = cellRange;
                visibleRange = full.Duplicate;
                dynamic visible = visibleRange;
                if ((int)visible.End - (int)visible.Start >= 2)
                    visible.End = (int)visible.End - 2;
                border = c.Borders.Item(edge);
                dynamic bd = border;
                bool Matches() => (int)((dynamic)tableRange).Start == expectedTableRangeStart &&
                    (int)full.Start == expectedCellRangeStart && (int)full.End == expectedCellRangeEnd &&
                    WordContext.CleanText((string)visible.Text, 3000) == expectedCellText;
                if (!Matches()) return WordContext.Error("edit_conflict", "Table/cell range or text changed.");
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word table cell border style", $"table {tableIndex}, cell ({rowIndex},{columnIndex}), edge {edge}",
                    expectedLineStyle.ToString(CultureInfo.InvariantCulture),
                    newLineStyle.ToString(CultureInfo.InvariantCulture),
                    () => Matches() ? Convert.ToString((int)bd.LineStyle, CultureInfo.InvariantCulture) ?? ""
                        : "[cell identity changed]",
                    () => bd.LineStyle = newLineStyle);
            }
            catch
            {
                return WordContext.Error("cell_border_unavailable", "Word could not access or update this border, possibly due to merged-cell geometry.");
            }
            finally
            {
                OfficeCom.Release(border); OfficeCom.Release(visibleRange);
                OfficeCom.Release(cellRange); OfficeCom.Release(tableRange);
                OfficeCom.Release(cell); OfficeCom.Release(table);
            }
        });

    private static bool ValidBorderLineStyle(int value) =>
        value is 0 or 1 or 2 or 3 or 4 or 5 or 6 or 7 or 8 or 12 or 13;

    private static int SafeInt(Func<int> read)
    {
        try { return read(); }
        catch { return int.MinValue; }
    }

    private static bool ValidWordColor(int value) =>
        value == -16777216 || value is >= 0 and <= 16777215;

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
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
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
