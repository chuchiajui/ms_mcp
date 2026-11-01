using System.ComponentModel;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Core Word editing that users need for actual documents. No Office process
/// is launched; the document must already be open, saved, and exactly
/// allowlisted. Every mutation is locally consented and revalidated.
/// </summary>
[McpServerToolType]
public static class WordCoreTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    [McpServerTool, Description(
        "Explicitly SAVE the current already-open .docx after native Windows confirmation. " +
        "Requires MSMCP_ENABLE_WRITES=1, MSMCP_ENABLE_FILE_IO=1, exact document allowlist, " +
        "expected current Saved state. No SaveAs, new filename or automatic background saving.")]
    public static string WordSaveDocument(
        int documentIndex, string expectedDocumentName, bool expectedSaved) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1")
                return WordContext.Error("file_io_disabled",
                    "Saving requires a separate local MSMCP_ENABLE_FILE_IO=1 opt-in.");
            string originalPath = (string)d.FullName;
            bool Matches()
            {
                try
                {
                    return WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) &&
                        (bool)d.Saved == expectedSaved && File.Exists(originalPath);
                }
                catch { return false; }
            }
            if (!Matches())
                return WordContext.Error("edit_conflict",
                    "Document identity, on-disk file or expected Saved state differs.");
            if (expectedSaved)
                return Json(new { status = "unchanged", saved = true });
            if (!WordContext.Approve("SAVE existing Word DOCX",
                originalPath, "Unsaved changes in the open document",
                "Write changes to the SAME existing .docx on disk; cannot be automatically undone"))
                return WordContext.Error("cancelled", "Local user declined document save.");
            ct.ThrowIfCancellationRequested();
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1" || !Matches())
                return WordContext.Error("scope_changed",
                    "Document scope, state or file I/O permission changed while confirming.");
            // The only Word Save invocation exposed by MSMCP. This is deliberately
            // not an automatically triggered save during normal editing.
            d.Save();
            return (bool)d.Saved && File.Exists(originalPath)
                ? Json(new { status = "applied", saved = true,
                    document = expectedDocumentName, path = originalPath,
                    note = "Saved to the existing file after local consent." })
                : WordContext.Error("verification_failed",
                    "Word reported that the file might not be saved; inspect it in Word.");
        });

    [McpServerTool, Description(
        "Insert an EMBEDDED local PNG/JPG picture at an exact collapsed text position. " +
        "Requires MSMCP_ALLOWED_ASSETS exact image-file allowlist, matching context around " +
        "the position and native Windows approval. Does not save the .docx.")]
    public static string WordInsertInlinePicture(
        int documentIndex, string expectedDocumentName, int position,
        string expectedLeftText, string expectedRightText, string imagePath) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (position < 0 || expectedLeftText is null || expectedRightText is null ||
                expectedLeftText.Length > 80 || expectedRightText.Length > 80 ||
                expectedLeftText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                expectedRightText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                !ApprovedImagePath(imagePath, out string fullPath))
                return WordContext.Error("invalid_image_request",
                    "Use an exact approved local .png/.jpg/.jpeg file and up to 80 characters of each adjacent text.");
            object? content = null, range = null, image = null;
            try
            {
                content = d.Content;
                int end = (int)((dynamic)content).End;
                if (position < expectedLeftText.Length ||
                    position + expectedRightText.Length >= end)
                    return WordContext.Error("invalid_position",
                        "Insertion must be inside the document body before its final paragraph mark.");
                range = d.Range(position, position);
                dynamic insertion = range;
                int expectedCount = (int)d.InlineShapes.Count;
                string? initialHash = ImageHash(fullPath);
                if (initialHash is null)
                    return WordContext.Error("image_unavailable", "Image cannot be read safely.");
                bool Matches()
                {
                    try
                    {
                        object? left = null, right = null;
                        try
                        {
                            left = d.Range(position - expectedLeftText.Length, position);
                            right = d.Range(position, position + expectedRightText.Length);
                            return (int)insertion.Start == position && (int)insertion.End == position &&
                                (string)((dynamic)left).Text == expectedLeftText &&
                                (string)((dynamic)right).Text == expectedRightText &&
                                (int)d.InlineShapes.Count == expectedCount &&
                                ImageHash(fullPath) == initialHash;
                        }
                        finally { OfficeCom.Release(right); OfficeCom.Release(left); }
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Insertion text, picture count or image bytes changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Insert embedded Word picture",
                    "character offset " + position + " in " + expectedDocumentName,
                    expectedLeftText + " | " + expectedRightText,
                    "Embed " + fullPath + " (not linked); original DOCX remains unsaved"))
                    return WordContext.Error("cancelled", "Local user declined picture insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) ||
                    !ApprovedImagePath(fullPath, out _) || !Matches())
                    return WordContext.Error("scope_changed",
                        "Document, image file or insertion position changed during confirmation.");
                image = d.InlineShapes.AddPicture(fullPath, false, true, range);
                int observed = (int)d.InlineShapes.Count;
                return Json(new { status = observed == expectedCount + 1 ? "applied" : "verification_failed",
                    inlineShapeCount = observed, saved = false, automaticRollback = false,
                    note = "Inspect image size and wrapping in Word; no automatic save was performed." });
            }
            finally { OfficeCom.Release(image); OfficeCom.Release(range); OfficeCom.Release(content); }
        });

    [McpServerTool, Description(
        "Merge TWO horizontally adjacent cells in an ordinary rectangular Word table. " +
        "Requires exact original texts, row cell count and table range start; local approval. " +
        "Merging changes cell structure and may change formatting. Does not save.")]
    public static string WordMergeAdjacentCells(
        int documentIndex, string expectedDocumentName, int tableIndex,
        int rowIndex, int firstColumn, int expectedTableStart,
        int expectedRowCells, string expectedFirstText, string expectedSecondText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex is < 1 or > 10000 || rowIndex is < 1 or > 10000 ||
                firstColumn is < 1 or > 1000 || expectedTableStart < 0 ||
                expectedRowCells is < 2 or > 100 ||
                expectedFirstText is null || expectedSecondText is null ||
                expectedFirstText.Length > 2000 || expectedSecondText.Length > 2000 ||
                tableIndex > (int)d.Tables.Count)
                return WordContext.Error("invalid_table",
                    "Choose two neighboring cells in one table row, with exact original text.");
            object? table = null, tableRange = null, row = null, first = null, second = null,
                firstRange = null, secondRange = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                dynamic t = table;
                tableRange = t.Range;
                row = t.Rows.Item(rowIndex);
                dynamic rw = row;
                if (firstColumn >= expectedRowCells)
                    return WordContext.Error("invalid_cell", "The second column is outside this row.");
                first = t.Cell(rowIndex, firstColumn);
                second = t.Cell(rowIndex, firstColumn + 1);
                dynamic a = first;
                firstRange = a.Range;
                secondRange = ((dynamic)second).Range;
                bool Matches()
                {
                    try
                    {
                        return (int)((dynamic)tableRange).Start == expectedTableStart &&
                            (int)rw.Cells.Count == expectedRowCells &&
                            WordContext.CleanText((string)((dynamic)firstRange).Text, 2000) == expectedFirstText &&
                            WordContext.CleanText((string)((dynamic)secondRange).Text, 2000) == expectedSecondText;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Cell texts or table structure changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Merge Word table cells",
                    "table " + tableIndex + ", row " + rowIndex + ", columns " +
                    firstColumn + " and " + (firstColumn + 1),
                    expectedFirstText + " | " + expectedSecondText,
                    "One merged cell; its text, layout and formatting may change"))
                    return WordContext.Error("cancelled", "Local user declined cell merge.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) ||
                    !Matches())
                    return WordContext.Error("scope_changed",
                        "Table or document identity changed during local confirmation.");
                a.Merge(second);
                int observed = (int)rw.Cells.Count;
                return Json(new {
                    status = observed == expectedRowCells - 1 ? "applied" : "verification_failed",
                    rowCellCount = observed, saved = false, automaticRollback = false,
                    note = "Inspect merged cell content and styling in Word before saving."
                });
            }
            finally
            {
                OfficeCom.Release(secondRange); OfficeCom.Release(firstRange);
                OfficeCom.Release(second); OfficeCom.Release(first);
                OfficeCom.Release(row); OfficeCom.Release(tableRange); OfficeCom.Release(table);
            }
        });

    [McpServerTool, Description(
        "Convert an exact existing plain-text math expression into a native Word equation " +
        "(OMaths.Add + BuildUp). Does not accept arbitrary MathML or external files. " +
        "Requires exact text span and Windows approval; does not save.")]
    public static string WordConvertTextToEquation(
        int documentIndex, string expectedDocumentName, int start,
        string expectedExpression) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (start < 0 || string.IsNullOrWhiteSpace(expectedExpression) ||
                expectedExpression.Length > 300 ||
                expectedExpression.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_equation",
                    "Provide a 1–300 character expression without document control marks.");
            object? content = null, range = null, equations = null, equationRange = null, equation = null;
            try
            {
                content = d.Content;
                if (start + expectedExpression.Length >= (int)((dynamic)content).End)
                    return WordContext.Error("invalid_range",
                        "Cannot convert the document's final paragraph mark.");
                range = d.Range(start, start + expectedExpression.Length);
                dynamic r = range;
                bool Matches()
                {
                    try
                    {
                        return (int)r.Start == start &&
                            (string)r.Text == expectedExpression &&
                            (int)r.OMaths.Count == 0;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "The expression or target equation range changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Convert text to Word equation",
                    "character offset " + start,
                    expectedExpression,
                    "Native Word math equation (professional layout may change the text display)"))
                    return WordContext.Error("cancelled", "Local user declined equation conversion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) ||
                    !Matches())
                    return WordContext.Error("scope_changed", "Expression or document changed during approval.");
                equations = r.OMaths;
                equationRange = ((dynamic)equations).Add(range);
                equation = ((dynamic)equationRange).OMaths.Item(1);
                ((dynamic)equation).BuildUp();
                return Json(new {
                    status = (int)((dynamic)equationRange).OMaths.Count >= 1
                        ? "applied" : "verification_failed",
                    saved = false, automaticRollback = false,
                    note = "Inspect rendered math in Word; not all linear expressions translate identically."
                });
            }
            finally
            {
                OfficeCom.Release(equation); OfficeCom.Release(equationRange);
                OfficeCom.Release(equations); OfficeCom.Release(range); OfficeCom.Release(content);
            }
        });

    internal static bool ApprovedImagePath(string? path, out string fullPath)
    {
        fullPath = "";
        if (string.IsNullOrWhiteSpace(path) || !Path.IsPathFullyQualified(path) ||
            path.StartsWith(@"\\", StringComparison.Ordinal))
            return false;
        try
        {
            fullPath = Path.GetFullPath(path);
            string extension = Path.GetExtension(fullPath).ToLowerInvariant();
            if (extension is not (".png" or ".jpg" or ".jpeg") || !File.Exists(fullPath))
                return false;
            var info = new FileInfo(fullPath);
            if (info.Length is < 1 or > 10_000_000 ||
                (info.Attributes & FileAttributes.ReparsePoint) != 0)
                return false;
            string? cfg = Environment.GetEnvironmentVariable("MSMCP_ALLOWED_ASSETS");
            if (string.IsNullOrWhiteSpace(cfg)) return false;
            // C# forbids capturing an out parameter inside a lambda. Capture
            // a normal local instead while retaining the exact-path allowlist.
            string approvedCandidate = fullPath;
            return cfg.Split('|', StringSplitOptions.RemoveEmptyEntries)
                .Select(x => x.Trim())
                .Any(x => Path.IsPathFullyQualified(x) &&
                    string.Equals(Path.GetFullPath(x), approvedCandidate,
                        StringComparison.OrdinalIgnoreCase));
        }
        catch { return false; }
    }

    internal static string? ImageHash(string path)
    {
        try
        {
            if (!ApprovedImagePath(path, out _)) return null;
            using var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read);
            return Convert.ToHexString(SHA256.HashData(stream));
        }
        catch { return null; }
    }
}
