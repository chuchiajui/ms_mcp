using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Explicitly consented Word operations that affect document structure or
/// export a new file. No automatic Save or arbitrary paths are exposed.
/// </summary>
[McpServerToolType]
public static class WordStructureTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description("Insert a bounded rows-by-columns Word table at the end of an allowed open document after checking the existing table count. Not auto-saved.")]
    public static string WordInsertTableAtEnd(int documentIndex, string expectedDocumentName,
        int rows, int columns, int expectedTableCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (rows is < 1 or > 50 || columns is < 1 or > 30 || rows * columns > 300 ||
                expectedTableCount < 0)
                return WordContext.Error("invalid_table", "Table must fit within 50 rows, 30 columns and 300 total cells.");
            if ((int)d.Tables.Count != expectedTableCount)
                return WordContext.Error("edit_conflict", "Document table count changed.");
            object? content = null, position = null, table = null;
            try
            {
                content = d.Content;
                int end = (int)((dynamic)content).End;
                position = d.Range(end - 1, end - 1);
                string originalFullPath = (string)d.FullName;
                if (!WordContext.Approve("Insert Word table", "end of document",
                    $"{expectedTableCount} existing tables", $"{rows} rows × {columns} columns"))
                    return WordContext.Error("cancelled", "User declined table insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalFullPath))
                    return WordContext.Error("scope_changed", "Word document identity, permission or write opt-in changed during local confirmation.");
                if ((int)d.Tables.Count != expectedTableCount || (int)((dynamic)content).End != end)
                    return WordContext.Error("edit_conflict", "Document changed during confirmation.");
                table = d.Tables.Add(position, rows, columns);
                int resultCount = (int)d.Tables.Count;
                return Json(new { status = resultCount == expectedTableCount + 1 ? "applied" : "verify_manually",
                    count = resultCount, saved = false, automaticRollback = false });
            }
            finally { OfficeCom.Release(table); OfficeCom.Release(position); OfficeCom.Release(content); }
        });

    [McpServerTool, Description("Read and replace Word header/footer text by section, kind and variant, with local user approval. May change header formatting.")]
    public static string WordSetHeaderFooterText(int documentIndex, string expectedDocumentName,
        int sectionIndex, string kind, string variant, string expectedText, string newText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                (kind != "header" && kind != "footer") ||
                expectedText is null || newText is null || newText.Length > 3000 ||
                newText.Contains('\r') || newText.Contains('\a'))
                return WordContext.Error("invalid_header", "Invalid header/footer target or text.");
            int type = variant switch { "primary" => 1, "first" => 2, "even" => 3, _ => 0 };
            if (type == 0) return WordContext.Error("invalid_variant", "Use primary, first or even.");
            object? section = null, hf = null, span = null, duplicate = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                dynamic s = section;
                hf = kind == "header" ? s.Headers.Item(type) : s.Footers.Item(type);
                dynamic h = hf;
                if (!(bool)h.Exists)
                    return WordContext.Error("header_not_enabled", "This header/footer variant is not enabled.");
                if ((bool)h.LinkToPrevious)
                    return WordContext.Error("linked_header", "This header/footer links to previous section; unlink manually first.");
                span = h.Range;
                dynamic full = span;
                duplicate = full.Duplicate;
                dynamic r = duplicate;
                if ((int)r.End > (int)r.Start) r.End = (int)r.End - 1;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Replace Word " + kind, $"section {sectionIndex}, {variant}",
                    expectedText, newText, () => (string)r.Text, () => r.Text = newText);
            }
            finally {
                OfficeCom.Release(duplicate); OfficeCom.Release(span);
                OfficeCom.Release(hf); OfficeCom.Release(section);
            }
        });

    [McpServerTool, Description("Apply or remove a simple Word bullet/numbered list for one paragraph. May affect linked numbering; manual verification required.")]
    public static string WordSetSimpleList(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, int expectedListType, string newListKind) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                (newListKind != "none" && newListKind != "bullet" && newListKind != "number"))
                return WordContext.Error("invalid_list", "Use none, bullet or number.");
            object? paragraph = null, span = null, list = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                span = p.Range;
                dynamic r = span;
                list = r.ListFormat;
                dynamic l = list;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText ||
                    (int)l.ListType != expectedListType)
                    return WordContext.Error("edit_conflict", "Paragraph or list type changed.");
                string originalFullPath = (string)d.FullName;
                if (!WordContext.Approve("Change Word list formatting", $"paragraph {paragraphIndex}",
                    $"list type {expectedListType}", newListKind))
                    return WordContext.Error("cancelled", "User declined list formatting.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalFullPath))
                    return WordContext.Error("scope_changed", "Word document identity, permission or write opt-in changed during local confirmation.");
                if ((int)l.ListType != expectedListType ||
                    WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "List target changed during confirmation.");
                if (newListKind == "none") l.RemoveNumbers();
                else if (newListKind == "bullet") l.ApplyBulletDefault();
                else l.ApplyNumberDefault();
                return Json(new { status = "applied", saved = false,
                    actualListType = (int)l.ListType,
                    warning = "Linked numbering and adjacent list items may be affected; inspect Word." });
            }
            finally { OfficeCom.Release(list); OfficeCom.Release(span); OfficeCom.Release(paragraph); }
        });

    [McpServerTool, Description("Change plain/rich-text Word content control text, with ID and old text verification. Other control types are excluded.")]
    public static string WordSetContentControlText(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedControlId, string expectedText, string newText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (controlIndex < 1 || controlIndex > (int)d.ContentControls.Count ||
                string.IsNullOrWhiteSpace(expectedControlId) || expectedText is null || newText is null ||
                newText.Length > 5000)
                return WordContext.Error("invalid_content_control", "Invalid content control or text.");
            object? control = null, range = null;
            try
            {
                control = d.ContentControls.Item(controlIndex);
                dynamic c = control;
                if ((string)c.ID != expectedControlId || (int)c.Type is not (0 or 1) ||
                    (bool)c.LockContents || (bool)c.LockContentControl)
                    return WordContext.Error("control_not_editable", "Only unlocked plain/rich text controls may be edited.");
                range = c.Range;
                dynamic r = range;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Set Word content control",
                    $"control {controlIndex}, ID {expectedControlId}",
                    expectedText, newText, () => (string)r.Text, () => r.Text = newText);
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(control); }
        });

    [McpServerTool, Description("Set an inline Word image object's alternative text using exact old-value conflict detection.")]
    public static string WordSetInlineShapeAltText(int documentIndex, string expectedDocumentName,
        int shapeIndex, string expectedAlternativeText, string newAlternativeText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (shapeIndex < 1 || shapeIndex > (int)d.InlineShapes.Count ||
                expectedAlternativeText is null || newAlternativeText is null ||
                newAlternativeText.Length > 1000)
                return WordContext.Error("invalid_shape", "Invalid inline shape or alt text.");
            object? shape = null;
            try
            {
                shape = d.InlineShapes.Item(shapeIndex);
                dynamic s = shape;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Set Word image alternative text",
                    $"inline shape {shapeIndex}", expectedAlternativeText, newAlternativeText,
                    () => (string)s.AlternativeText,
                    () => s.AlternativeText = newAlternativeText);
            }
            finally { OfficeCom.Release(shape); }
        });

    [McpServerTool, Description("Change the Word paragraph proofing language by numeric Word language ID; old value and paragraph text must match.")]
    public static string WordSetParagraphLanguage(int documentIndex, string expectedDocumentName,
        int paragraphIndex, string expectedParagraphText, int expectedLanguageId, int newLanguageId) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (paragraphIndex < 1 || paragraphIndex > (int)d.Paragraphs.Count ||
                expectedLanguageId < 0 || newLanguageId < 0)
                return WordContext.Error("invalid_language", "Invalid paragraph or language ID.");
            object? paragraph = null, range = null;
            try
            {
                paragraph = d.Paragraphs.Item(paragraphIndex);
                dynamic p = paragraph;
                range = p.Range;
                dynamic r = range;
                if (WordContext.CleanText((string)r.Text, 20000) != expectedParagraphText)
                    return WordContext.Error("edit_conflict", "Paragraph text changed.");
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Set Word proofing language", $"paragraph {paragraphIndex}",
                    expectedLanguageId.ToString(), newLanguageId.ToString(),
                    () => WordContext.CleanText((string)r.Text, 20000) == expectedParagraphText
                        ? Convert.ToString((int)r.LanguageID) ?? "" : "[paragraph changed]",
                    () => r.LanguageID = newLanguageId);
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(paragraph); }
        });

    [McpServerTool, Description("Set Word's view zoom percentage after local approval (UI setting, not an automatic file save).")]
    public static string WordSetZoom(int documentIndex, string expectedDocumentName,
        int expectedPercent, int newPercent) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (expectedPercent is < 10 or > 500 || newPercent is < 10 or > 500)
                return WordContext.Error("invalid_zoom", "Zoom percent must be between 10 and 500.");
            object? window = null, view = null, zoom = null;
            try
            {
                window = d.ActiveWindow;
                dynamic w = window;
                view = w.View;
                dynamic v = view;
                zoom = v.Zoom;
                dynamic z = zoom;
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName, "Change Word view zoom", "active Word window",
                    expectedPercent.ToString(), newPercent.ToString(),
                    () => Convert.ToString((int)z.Percentage) ?? "",
                    () => z.Percentage = newPercent);
            }
            finally { OfficeCom.Release(zoom); OfficeCom.Release(view); OfficeCom.Release(window); }
        });

    [McpServerTool, Description(
        "Enable or disable a section's different-first-page or odd/even header/footer mode. " +
        "The setting can change which header/footer variants are displayed; local approval required.")]
    public static string WordSetSectionHeaderFooterMode(int documentIndex,
        string expectedDocumentName, int sectionIndex, string mode,
        bool expectedEnabled, bool newEnabled) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                (mode != "different_first_page" && mode != "odd_even"))
                return WordContext.Error("invalid_header_mode", "Mode must be different_first_page or odd_even.");
            object? section = null, setup = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                dynamic p = setup;
                string PropertyValue()
                {
                    int value = mode == "different_first_page"
                        ? (int)p.DifferentFirstPageHeaderFooter
                        : (int)p.OddAndEvenPagesHeaderFooter;
                    if (value is not (-1 or 0))
                        return "[mixed or undefined]";
                    return value == -1 ? "true" : "false";
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Change Word section header/footer mode",
                    $"section {sectionIndex}, {mode}",
                    expectedEnabled ? "true" : "false",
                    newEnabled ? "true" : "false",
                    PropertyValue,
                    () =>
                    {
                        if (mode == "different_first_page") p.DifferentFirstPageHeaderFooter = newEnabled;
                        else p.OddAndEvenPagesHeaderFooter = newEnabled;
                    });
            }
            finally { OfficeCom.Release(setup); OfficeCom.Release(section); }
        });

    [McpServerTool, Description(
        "Link or unlink one existing header/footer variant to the corresponding variant in the previous section. " +
        "Linking can replace the current section's independent content with previous-section content; the confirmation shows both.")]
    public static string WordSetHeaderFooterLinkToPrevious(int documentIndex,
        string expectedDocumentName, int sectionIndex, string kind, string variant,
        bool expectedLinked, bool newLinked) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                (kind != "header" && kind != "footer") ||
                (newLinked && sectionIndex == 1))
                return WordContext.Error("invalid_header_link", "Invalid section or header/footer target; section 1 cannot link to a previous section.");
            int type = variant switch { "primary" => 1, "first" => 2, "even" => 3, _ => 0 };
            if (type == 0) return WordContext.Error("invalid_variant", "Use primary, first or even.");
            object? section = null, current = null, previousSection = null, previous = null,
                currentRange = null, previousRange = null;
            bool previousExists = false;
            try
            {
                section = d.Sections.Item(sectionIndex);
                dynamic sec = section;
                current = kind == "header" ? sec.Headers.Item(type) : sec.Footers.Item(type);
                dynamic hf = current;
                if (!(bool)hf.Exists)
                    return WordContext.Error("header_not_enabled", "The selected header/footer variant does not exist.");
                currentRange = hf.Range;
                string currentText = WordContext.CleanText((string)((dynamic)currentRange).Text, 1000);
                string previousText = "";
                if (sectionIndex > 1)
                {
                    previousSection = d.Sections.Item(sectionIndex - 1);
                    dynamic prevSec = previousSection;
                    previous = kind == "header" ? prevSec.Headers.Item(type) : prevSec.Footers.Item(type);
                    previousExists = (bool)((dynamic)previous).Exists;
                    if (previousExists)
                    {
                        previousRange = ((dynamic)previous).Range;
                        previousText = WordContext.CleanText((string)((dynamic)previousRange).Text, 1000);
                    }
                    else previousText = "[previous variant missing]";
                }
                bool Matches() =>
                    (bool)hf.Exists &&
                    (bool)hf.LinkToPrevious == expectedLinked &&
                    WordContext.CleanText((string)((dynamic)currentRange).Text, 1000) == currentText &&
                    (sectionIndex == 1 ||
                        (previous is not null && (bool)((dynamic)previous).Exists == previousExists &&
                         (!previousExists || (previousRange is not null &&
                             WordContext.CleanText((string)((dynamic)previousRange).Text, 1000) == previousText))));
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Header/footer link state or content changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Change Word header/footer link",
                    $"section {sectionIndex}, {kind} {variant}",
                    $"linked={expectedLinked}; current={WordContext.Short(currentText, 300)}",
                    $"linked={newLinked}; previous={WordContext.Short(previousText, 300)}"))
                    return WordContext.Error("cancelled", "User declined header/footer linking change.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or permission changed.");
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Header/footer changed during confirmation.");
                hf.LinkToPrevious = newLinked;
                bool verified = (bool)hf.LinkToPrevious == newLinked;
                string observedText = WordContext.CleanText((string)((dynamic)currentRange).Text, 1000);
                return Json(new {
                    status = verified ? "applied" : "verification_failed",
                    sectionIndex, kind, variant, linked = (bool)hf.LinkToPrevious,
                    resultingText = observedText, savedByMsmcp = false,
                    automaticRollback = false,
                    note = "Linking may replace this section's independent content with the previous section's header/footer."
                });
            }
            finally
            {
                OfficeCom.Release(previousRange); OfficeCom.Release(currentRange);
                OfficeCom.Release(previous); OfficeCom.Release(previousSection);
                OfficeCom.Release(current); OfficeCom.Release(section);
            }
        });

    [McpServerTool, Description(
        "Append a PAGE or NUMPAGES field to an existing unlinked Word header/footer. " +
        "Checks exact current text and field count; requires local Windows approval.")]
    public static string WordInsertPageNumberField(int documentIndex,
        string expectedDocumentName, int sectionIndex, string kind, string variant,
        string expectedHeaderText, int expectedFieldCount, string fieldKind) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex < 1 || sectionIndex > (int)d.Sections.Count ||
                (kind != "header" && kind != "footer") ||
                expectedHeaderText is null || expectedHeaderText.Length > 5000 ||
                expectedFieldCount is < 0 or > 100 ||
                (fieldKind != "page" && fieldKind != "total_pages"))
                return WordContext.Error("invalid_page_field", "Invalid section, header/footer, expected text, count or field kind.");
            int type = variant switch { "primary" => 1, "first" => 2, "even" => 3, _ => 0 };
            if (type == 0) return WordContext.Error("invalid_variant", "Use primary, first or even.");
            int fieldType = fieldKind == "page" ? 33 : 26; // wdFieldPage / wdFieldNumPages
            object? section = null, headerFooter = null, fullRange = null,
                visibleRange = null, insertRange = null, field = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                dynamic sec = section;
                headerFooter = kind == "header" ? sec.Headers.Item(type) : sec.Footers.Item(type);
                dynamic hf = headerFooter;
                if (!(bool)hf.Exists)
                    return WordContext.Error("header_not_enabled", "This header/footer variant is not enabled.");
                if ((bool)hf.LinkToPrevious)
                    return WordContext.Error("linked_header", "Unlink this header/footer from the previous section before inserting a field.");
                fullRange = hf.Range;
                dynamic full = fullRange;
                if ((int)full.Tables.Count > 0)
                    return WordContext.Error("header_table_unsupported", "Page field insertion is not supported in headers/footers containing tables.");
                visibleRange = full.Duplicate;
                dynamic visible = visibleRange;
                if ((int)visible.End > (int)visible.Start)
                    visible.End = (int)visible.End - 1; // preserve final paragraph mark
                if (WordContext.CleanText((string)visible.Text, 5000) != expectedHeaderText)
                    return WordContext.Error("edit_conflict", "Header/footer text differs from expected.");
                int currentCount = (int)full.Fields.Count;
                if (currentCount != expectedFieldCount)
                    return WordContext.Error("edit_conflict", "Header/footer field count differs from expected.");

                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Insert Word page field",
                    $"section {sectionIndex}, {kind} {variant}",
                    $"{expectedHeaderText} | {currentCount} fields",
                    $"Append {(fieldKind == "page" ? "PAGE" : "NUMPAGES")} field"))
                    return WordContext.Error("cancelled", "User declined page field insertion.");

                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) ||
                    !(bool)hf.Exists || (bool)hf.LinkToPrevious)
                    return WordContext.Error("scope_changed", "Document or header/footer linkage changed during confirmation.");
                if (WordContext.CleanText((string)visible.Text, 5000) != expectedHeaderText ||
                    (int)full.Fields.Count != expectedFieldCount)
                    return WordContext.Error("edit_conflict", "Header/footer changed during confirmation.");

                insertRange = visible.Duplicate;
                dynamic insertion = insertRange;
                insertion.Collapse(0); // wdCollapseEnd
                field = insertion.Fields.Add(insertRange, fieldType, Type.Missing, true);
                int observedCount = (int)full.Fields.Count;
                bool verified = observedCount == expectedFieldCount + 1 &&
                    (int)((dynamic)field).Type == fieldType;
                return Json(new {
                    status = verified ? "applied" : "verification_failed",
                    fieldKind, sectionIndex, kind, variant, fieldCount = observedCount,
                    savedByMsmcp = false, automaticRollback = false,
                    note = "Update fields and inspect the rendered page number in Word."
                });
            }
            catch
            {
                return WordContext.Error("page_field_failed", "Word could not insert the page field; inspect the header/footer manually.");
            }
            finally
            {
                OfficeCom.Release(field); OfficeCom.Release(insertRange);
                OfficeCom.Release(visibleRange); OfficeCom.Release(fullRange);
                OfficeCom.Release(headerFooter); OfficeCom.Release(section);
            }
        });

    [McpServerTool, Description("Export the allowlisted open Word document as a new PDF to MSMCP_EXPORT_DIRECTORY. Refuses overwrite, arbitrary paths and UNC/network destinations; requires native approval.")]
    public static string WordExportPdf(int documentIndex, string expectedDocumentName,
        string outputFileName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            string? root = Environment.GetEnvironmentVariable("MSMCP_EXPORT_DIRECTORY");
            if (string.IsNullOrWhiteSpace(root) || !Path.IsPathFullyQualified(root) ||
                root.StartsWith(@"\\", StringComparison.Ordinal))
                return WordContext.Error("export_directory_required", "Set MSMCP_EXPORT_DIRECTORY to an existing absolute local directory.");
            if (string.IsNullOrWhiteSpace(outputFileName) || !Regex.IsMatch(outputFileName, @"^[A-Za-z0-9][A-Za-z0-9_-]{0,63}\.pdf$",
                RegexOptions.IgnoreCase | RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(250)))
                return WordContext.Error("invalid_filename", "Output must be a simple safe .pdf filename.");
            string path = Path.Combine(Path.GetFullPath(root), outputFileName);
            if (!Directory.Exists(root) || File.Exists(path))
                return WordContext.Error("output_unavailable", "Export directory missing or output file already exists.");
            var info = new DirectoryInfo(root);
            if ((info.Attributes & FileAttributes.ReparsePoint) != 0)
                return WordContext.Error("reparse_directory", "Symlink/reparse export directories are unsupported.");
            string originalFullPath = (string)d.FullName;
                if (!WordContext.Approve("Export Word as PDF", expectedDocumentName,
                "No output file", path))
                return WordContext.Error("cancelled", "User declined PDF export.");
            ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalFullPath))
                    return WordContext.Error("scope_changed", "Word document identity, permission or write opt-in changed during local confirmation.");
            if (File.Exists(path))
                return WordContext.Error("output_conflict", "A file appeared at the requested destination.");
            // Export to a randomly named temporary file in the SAME directory.
            // This avoids the check-then-overwrite race on the final user path.
            // File.Move without overwrite atomically claims the final name.
            string temporary = Path.Combine(Path.GetDirectoryName(path)!,
                ".msmcp-" + Guid.NewGuid().ToString("N") + ".pdf");
            try
            {
                // wdExportFormatPDF = 17. Does not call Document.Save or SaveAs.
                d.ExportAsFixedFormat(temporary, 17);
                if (!File.Exists(temporary) || new FileInfo(temporary).Length == 0)
                    return WordContext.Error("verification_failed", "Word did not produce a nonempty PDF.");
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalFullPath))
                    return WordContext.Error("scope_changed", "Source changed while Word exported the PDF.");
                try
                {
                    File.Move(temporary, path, overwrite: false);
                }
                catch (IOException)
                {
                    return WordContext.Error("output_conflict", "Output already exists or could not be claimed; original file was not replaced.");
                }
                return Json(new { status = "exported", outputFileName,
                    bytes = new FileInfo(path).Length, sourceDocumentSavedByMsmcp = false,
                    reviewExport = true });
            }
            finally
            {
                try { if (File.Exists(temporary)) File.Delete(temporary); }
                catch (IOException) { /* orphaned partial export requires local cleanup */ }
            }
        });
}
