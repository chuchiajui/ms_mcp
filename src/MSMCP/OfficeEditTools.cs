using System.ComponentModel;
using System.Text.Json;
using System.Text.RegularExpressions;
using System.Windows.Forms;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Optional, locally approved edits to already-open Office files.
/// No Save/SaveAs call is available. Changes remain in Office's open document
/// and can be saved or discarded by the user in the Office UI.
/// </summary>
[McpServerToolType]
public static class OfficeEditTools
{
    private sealed record EditRequest(
        string Application, int DocumentIndex, string ExpectedName,
        string Selection, string Address, int Index1, int Index2,
        string ExpectedValue, string ReplacementValue);

    private sealed record EditSnapshot(EditRequest Request, string DocumentPath,
        string Before, string After);

    // This is a single-step, in-process undo facility (not a durable transaction log).
    // Reads and writes of this field occur only in the serialized Office STA executor.
    private static EditSnapshot? _lastEdit;

    [McpServerTool, Description(
        "OPTIONAL WRITE. Modify one cell in a previously opened, locally allowlisted Excel workbook. " +
        "Requires MSMCP_ENABLE_WRITES=1, expected previous formula/text, and an explicit Windows confirmation dialog. " +
        "Leaves the workbook UNSAVED. No arbitrary macro or command execution.")]
    public static string OfficeSetExcelCell(
        int documentIndex, string expectedDocumentName, string worksheetName,
        string cellAddress, string expectedFormula, string replacementFormula)
    {
        if (string.IsNullOrWhiteSpace(cellAddress) || !Regex.IsMatch(cellAddress, @"^\$?[A-Z]{1,3}\$?[1-9]\d{0,6}$",
            RegexOptions.IgnoreCase, TimeSpan.FromSeconds(1)))
            return Error("invalid_selection", "Provide a single Excel A1 cell reference.");
        if (string.IsNullOrWhiteSpace(worksheetName))
            return Error("invalid_selection", "Worksheet name is required.");

        return Perform(new EditRequest("excel", documentIndex,
            expectedDocumentName, worksheetName, cellAddress, 0, 0,
            expectedFormula, replacementFormula));
    }

    [McpServerTool, Description(
        "OPTIONAL WRITE. Replace text within one Word paragraph while preserving its paragraph mark. " +
        "Requires MSMCP_ENABLE_WRITES=1, exact expected text and explicit local confirmation. " +
        "May change inline formatting. Leaves document UNSAVED.")]
    public static string OfficeReplaceWordParagraph(
        int documentIndex, string expectedDocumentName, int paragraphIndex,
        string expectedText, string replacementText)
    {
        if (paragraphIndex < 1 || paragraphIndex > 10000)
            return Error("invalid_selection", "Paragraph index must be 1–10000.");
        if (replacementText is null || replacementText.Contains('\r') || replacementText.Contains('\n'))
            return Error("invalid_content", "Paragraph replacement must be one line.");
        return Perform(new EditRequest("word", documentIndex,
            expectedDocumentName, "", "", paragraphIndex, 0,
            expectedText, replacementText));
    }

    [McpServerTool, Description(
        "OPTIONAL WRITE. Replace the text of a single PowerPoint shape on one slide. " +
        "Requires MSMCP_ENABLE_WRITES=1, exact expected text and explicit Windows confirmation. " +
        "May change text formatting. Leaves presentation UNSAVED.")]
    public static string OfficeReplacePowerPointShapeText(
        int documentIndex, string expectedDocumentName, int slideIndex,
        int shapeIndex, string expectedText, string replacementText)
    {
        if (slideIndex < 1 || slideIndex > 500 || shapeIndex < 1 || shapeIndex > 500)
            return Error("invalid_selection", "Slide and shape indices must be 1–500.");
        return Perform(new EditRequest("powerpoint", documentIndex,
            expectedDocumentName, "", "", slideIndex, shapeIndex,
            expectedText, replacementText));
    }

    [McpServerTool, Description(
        "OPTIONAL WRITE. Restore the single most recent MSMCP edit, but only if its target " +
        "still contains MSMCP's written value. Requires MSMCP_ENABLE_WRITES=1 and " +
        "explicit local Windows confirmation. Does not save the document.")]
    public static string OfficeUndoLastEdit()
    {
        if (!WriteEnabled()) return Error("write_disabled", "Set MSMCP_ENABLE_WRITES=1 on this MCP server.");
        try
        {
            return OfficeCom.RunInSta(ct =>
            {
                EditSnapshot? snapshot = _lastEdit;
                if (snapshot is null) return Error("nothing_to_undo", "No MSMCP edit is available in this session.");
                EditRequest request = snapshot.Request with
                {
                    ExpectedValue = snapshot.After,
                    ReplacementValue = snapshot.Before
                };
                string result = WithTarget(request, (target, path) =>
                {
                    if (!string.Equals(path, snapshot.DocumentPath, StringComparison.OrdinalIgnoreCase))
                        return Error("stale_document", "The document path changed; refusing undo.");
                    string actual = target.Read();
                    if (actual != snapshot.After)
                        return Error("edit_conflict", "Content changed after MSMCP edited it; refusing undo.");
                    if (!Confirm("Undo MSMCP edit", request, snapshot.After, snapshot.Before))
                        return Error("cancelled", "The user did not approve undo.");
                    ct.ThrowIfCancellationRequested();
                    target.Write(snapshot.Before);
                    string observed = target.Read();
                    if (observed != snapshot.Before)
                        return Error("verification_failed", "Undo read-back disagrees; inspect the document manually.");
                    _lastEdit = null;
                    return JsonSerializer.Serialize(new { status = "undone", saved = false, application = request.Application });
                });
                return result;
            }, TimeSpan.FromSeconds(90));
        }
        catch (Exception ex) { return Handle(ex); }
    }

    private static string Perform(EditRequest request)
    {
        if (!WriteEnabled()) return Error("write_disabled",
            "Writes are disabled by default. Configure MSMCP_ENABLE_WRITES=1 locally.");
        if (request.DocumentIndex < 1 || request.DocumentIndex > 100)
            return Error("invalid_index", "Document index must be 1–100.");
        if (string.IsNullOrWhiteSpace(request.ExpectedName))
            return Error("invalid_name", "Expected document name is required.");
        if (request.ExpectedValue is null || request.ReplacementValue is null)
            return Error("invalid_content", "Old and new content must not be null.");
        if (request.ExpectedValue.Length > 4000 || request.ReplacementValue.Length > 4000)
            return Error("content_too_large", "A single edit is limited to 4000 characters.");

        try
        {
            return OfficeCom.RunInSta(ct => WithTarget(request, (target, path) =>
            {
                string actual = target.Read();
                if (actual != request.ExpectedValue)
                    return Error("edit_conflict", "Expected content does not match the current document; no edit applied.");
                if (actual == request.ReplacementValue)
                    return JsonSerializer.Serialize(new { status = "unchanged", saved = false });

                if (!Confirm("Approve MSMCP edit", request, actual, request.ReplacementValue))
                    return Error("cancelled", "The user did not approve the edit.");

                ct.ThrowIfCancellationRequested();
                target.Write(request.ReplacementValue);
                string observed = target.Read();
                if (observed != request.ReplacementValue)
                {
                    // A best-effort rollback, not a transactional guarantee.
                    try { target.Write(actual); } catch { /* require manual inspection */ }
                    return Error("verification_failed", "Read-back disagrees; attempted to restore previous value. Inspect Office.");
                }

                _lastEdit = new EditSnapshot(request, path, actual, observed);
                return JsonSerializer.Serialize(new
                {
                    status = "applied", application = request.Application,
                    saved = false, undoAvailable = true
                });
            }), TimeSpan.FromSeconds(90));
        }
        catch (Exception ex) { return Handle(ex); }
    }

    private static bool WriteEnabled() =>
        string.Equals(Environment.GetEnvironmentVariable("MSMCP_ENABLE_WRITES"),
            "1", StringComparison.Ordinal);

    private static bool Confirm(string caption, EditRequest request, string before, string after)
    {
        // This must be a local user action, not an MCP client's automatic "yes".
        // No document mutation is attempted if the dialog is declined.
        string details = request.Application + " / " + request.ExpectedName + "\n" +
            "Target: " + (request.Selection.Length > 0 ? request.Selection + (request.Address.Length > 0 ? "!" + request.Address : "") :
                request.Index1 + (request.Index2 > 0 ? " / " + request.Index2 : "")) + "\n\n" +
            "Before:\n" + Abbreviate(before) + "\n\nAfter:\n" + Abbreviate(after) +
            "\n\nApply to OPEN document? The file will NOT be saved automatically.";
        return MessageBox.Show(details, caption, MessageBoxButtons.YesNo,
            MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
    }

    private static string Abbreviate(string value) =>
        value.Length <= 500 ? value : value[..500] + "…";

    private static string WithTarget(EditRequest request,
        Func<EditTarget, string, string> action)
    {
        if (!DocumentAccessPolicy.HasAllowlist)
            return Error("scope_required", "Configure MSMCP_ALLOWED_FILES before editing.");
        string progId = request.Application switch
        {
            "word" => "Word.Application",
            "excel" => "Excel.Application",
            "powerpoint" => "PowerPoint.Application",
            _ => throw new ArgumentException("Invalid Office application.")
        };
        object? instance = OfficeCom.Attach(progId);
        if (instance is null) return Error("not_running", "Office is not accessible in this desktop session.");
        object? document = null;
        try
        {
            dynamic app = instance;
            int count = request.Application switch
            {
                "word" => (int)app.Documents.Count,
                "excel" => (int)app.Workbooks.Count,
                _ => (int)app.Presentations.Count
            };
            if (request.DocumentIndex < 1 || request.DocumentIndex > Math.Min(count, 100))
                return Error("stale_index", "Document index no longer exists.");
            document = request.Application switch
            {
                "word" => (object)app.Documents.Item(request.DocumentIndex),
                "excel" => (object)app.Workbooks.Item(request.DocumentIndex),
                _ => (object)app.Presentations.Item(request.DocumentIndex)
            };
            dynamic doc = document;
            if ((string)doc.Name != request.ExpectedName)
                return Error("stale_document", "Document name changed.");
            string fullName = (string)doc.FullName;
            if (!DocumentAccessPolicy.IsAllowed(fullName))
                return Error("document_not_allowed", "Document path is not in MSMCP_ALLOWED_FILES.");

            using EditTarget target = ResolveTarget(doc, request);
            return action(target, fullName);
        }
        finally { OfficeCom.Release(document); OfficeCom.Release(instance); }
    }

    private static EditTarget ResolveTarget(dynamic doc, EditRequest request)
    {
        object? container = null;
        object? transient = null;
        object? handle = null;
        try
        {
            switch (request.Application)
            {
                case "excel":
                    container = doc.Worksheets.Item(request.Selection);
                    dynamic sheet = container;
                    handle = sheet.Range[request.Address];
                    return new EditTarget(handle, "excel");

                case "word":
                    if (request.Index1 > (int)doc.Paragraphs.Count)
                        throw new ArgumentException("Paragraph index no longer exists.");
                    container = doc.Paragraphs.Item(request.Index1);
                    dynamic paragraph = container;
                    transient = paragraph.Range;
                    dynamic paraRange = transient;
                    handle = paraRange.Duplicate;
                    dynamic span = handle;
                    int start = (int)span.Start;
                    int end = (int)span.End;
                    if (end > start) span.End = end - 1; // exclude paragraph mark
                    return new EditTarget(handle, "word");

                case "powerpoint":
                    if (request.Index1 > (int)doc.Slides.Count)
                        throw new ArgumentException("Slide index no longer exists.");
                    container = doc.Slides.Item(request.Index1);
                    dynamic slide = container;
                    if (request.Index2 > (int)slide.Shapes.Count)
                        throw new ArgumentException("Shape index no longer exists.");
                    transient = slide.Shapes.Item(request.Index2);
                    dynamic shape = transient;
                    if ((int)shape.HasTextFrame == 0)
                        throw new ArgumentException("Shape has no text frame.");
                    handle = shape.TextFrame.TextRange;
                    return new EditTarget(handle, "powerpoint");

                default: throw new ArgumentException("Unsupported Office application.");
            }
        }
        catch
        {
            OfficeCom.Release(handle);
            throw;
        }
        finally
        {
            OfficeCom.Release(transient);
            OfficeCom.Release(container);
        }
    }

    private sealed class EditTarget(object handle, string application) : IDisposable
    {
        private readonly object _handle = handle;
        private readonly string _app = application;
        public string Read()
        {
            dynamic value = _handle;
            return Convert.ToString(_app == "excel" ? value.Formula : value.Text,
                System.Globalization.CultureInfo.InvariantCulture) ?? "";
        }
        public void Write(string replacement)
        {
            dynamic value = _handle;
            if (_app == "excel") value.Formula = replacement;
            else value.Text = replacement;
        }
        public void Dispose() => OfficeCom.Release(_handle);
    }

    private static string Handle(Exception ex) => ex switch
    {
        TimeoutException => Error("timeout", "Office request timed out. If a dialog is still visible, close it. Never assume the edit failed; inspect Office."),
        OperationCanceledException => Error("cancelled", "Operation expired before mutation."),
        ArgumentException => Error("invalid_selection", "The specified Office object is invalid or no longer available."),
        PlatformNotSupportedException => Error("unsupported_platform", "Requires interactive Windows desktop Office."),
        _ => Error("office_operation_failed", "Office rejected the operation. Inspect the open file; do not assume changes were saved.")
    };

    private static string Error(string code, string message) =>
        JsonSerializer.Serialize(new { error = new { code, message } });
}
