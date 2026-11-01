using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

[McpServerToolType]
public static class OfficeTools
{
    private static readonly Dictionary<string, string> ProgIds =
        new(StringComparer.OrdinalIgnoreCase)
        {
            ["word"] = "Word.Application",
            ["excel"] = "Excel.Application",
            ["powerpoint"] = "PowerPoint.Application"
        };

    [McpServerTool, Description(
        "Check whether Word, Excel and PowerPoint are running in the current Windows desktop session. Read-only.")]
    public static string OfficeListApplications() =>
        Execute(() =>
        {
            var applications = ProgIds.Select(pair =>
            {
                object? instance = OfficeCom.Attach(pair.Value);
                try { return new { application = pair.Key, running = instance is not null }; }
                finally { OfficeCom.Release(instance); }
            }).ToArray();
            return JsonSerializer.Serialize(new { applications });
        });

    [McpServerTool, Description(
        "List document names and 1-based indices from an already-running Office application. Valid application: word, excel, powerpoint. No files are opened or modified.")]
    public static string OfficeListDocuments(string application) =>
        Execute(() =>
        {
            var (key, progId) = Resolve(application);
            if (!DocumentAccessPolicy.HasAllowlist)
                return Error("scope_required", "Set MSMCP_ALLOWED_FILES to absolute local file paths before listing or reading documents.");

            object? instance = OfficeCom.Attach(progId);
            if (instance is null)
                return Error("not_running", key + " is not available in the current desktop session.");

            try
            {
                dynamic app = instance;
                int count = key switch
                {
                    "word" => (int)app.Documents.Count,
                    "excel" => (int)app.Workbooks.Count,
                    _ => (int)app.Presentations.Count
                };

                var documents = new List<object>();
                for (int i = 1; i <= Math.Min(count, 100); i++)
                {
                    object? document = null;
                    try
                    {
                        document = GetDocument(app, key, i);
                        dynamic doc = document;
                        string fullName = (string)doc.FullName;
                        if (DocumentAccessPolicy.IsAllowed(fullName))
                            documents.Add(new { index = i, name = (string)doc.Name });
                    }
                    finally { OfficeCom.Release(document); }
                }

                return JsonSerializer.Serialize(new
                {
                    application = key, permittedCount = documents.Count,
                    scanTruncated = count > 100, documents
                });
            }
            finally { OfficeCom.Release(instance); }
        });

    [McpServerTool, Description(
        "Read a limited preview of one already-open Office document. First call OfficeListDocuments. Supply its 1-based index and exact expected document name to prevent reading the wrong document after a window change. Never saves or edits.")]
    public static string OfficeReadDocument(
        string application, int documentIndex, string expectedDocumentName, int maxItems = 10) =>
        Execute(() =>
        {
            var (key, progId) = Resolve(application);
            if (documentIndex < 1)
                return Error("invalid_index", "documentIndex must be >= 1.");
            if (string.IsNullOrWhiteSpace(expectedDocumentName))
                return Error("missing_name", "expectedDocumentName is required.");

            if (!DocumentAccessPolicy.HasAllowlist)
                return Error("scope_required", "Set MSMCP_ALLOWED_FILES to absolute local file paths before listing or reading documents.");
            if (documentIndex > 100)
                return Error("index_limit", "Document index exceeds the v0.1 limit of 100.");

            int limit = Math.Clamp(maxItems, 1, 20);
            object? instance = OfficeCom.Attach(progId);
            if (instance is null)
                return Error("not_running", key + " is not available in the current desktop session.");

            try
            {
                dynamic app = instance;
                int count = key switch
                {
                    "word" => (int)app.Documents.Count,
                    "excel" => (int)app.Workbooks.Count,
                    _ => (int)app.Presentations.Count
                };
                if (documentIndex > count)
                    return Error("stale_index", "The document index no longer exists; list documents again.");

                object? document = null;
                try
                {
                    document = GetDocument(app, key, documentIndex);
                    dynamic doc = document;
                    string name = (string)doc.Name;
                    if (!string.Equals(name, expectedDocumentName, StringComparison.Ordinal))
                        return Error("stale_document", "The document at this index has changed; list documents again.");
                    string fullName = (string)doc.FullName;
                    if (!DocumentAccessPolicy.IsAllowed(fullName))
                        return Error("document_not_allowed", "This saved local file is not in MSMCP_ALLOWED_FILES.");

                    object preview = key switch
                    {
                        "word" => ReadWord(doc, limit),
                        "excel" => ReadExcel(doc, limit),
                        _ => ReadPowerPoint(doc, limit)
                    };

                    return JsonSerializer.Serialize(new
                    {
                        application = key, index = documentIndex, name,
                        preview, readOnly = true
                    });
                }
                finally { OfficeCom.Release(document); }
            }
            finally { OfficeCom.Release(instance); }
        });

    private static object GetDocument(dynamic app, string key, int index) =>
        key switch
        {
            "word" => (object)app.Documents.Item(index),
            "excel" => (object)app.Workbooks.Item(index),
            _ => (object)app.Presentations.Item(index)
        };

    private static object ReadWord(dynamic doc, int limit)
    {
        int total = (int)doc.Paragraphs.Count;
        var paragraphs = new List<object>();
        for (int i = 1; i <= Math.Min(total, limit); i++)
        {
            object? paragraph = null;
            try
            {
                paragraph = doc.Paragraphs.Item(i);
                dynamic p = paragraph;
                paragraphs.Add(new
                {
                    index = i,
                    text = Clip(Convert.ToString(p.Range.Text), 500)
                });
            }
            finally { OfficeCom.Release(paragraph); }
        }
        return new { paragraphCount = total, paragraphs, truncated = total > limit };
    }

    private static object ReadExcel(dynamic book, int limit)
    {
        int total = (int)book.Worksheets.Count;
        var sheets = new List<object>();
        for (int i = 1; i <= Math.Min(total, limit); i++)
        {
            object? worksheet = null;
            object? used = null;
            try
            {
                worksheet = book.Worksheets.Item(i);
                dynamic sheet = worksheet;
                used = sheet.UsedRange;
                dynamic range = used;
                int rowCount = (int)range.Rows.Count;
                int columnCount = (int)range.Columns.Count;
                var preview = new List<List<string>>();
                for (int row = 1; row <= Math.Min(rowCount, 5); row++)
                {
                    var cells = new List<string>();
                    for (int col = 1; col <= Math.Min(columnCount, 6); col++)
                    {
                        object? cell = null;
                        try
                        {
                            cell = range.Cells.Item(row, col);
                            dynamic c = cell;
                            cells.Add(Clip(Convert.ToString(c.Text), 120));
                        }
                        finally { OfficeCom.Release(cell); }
                    }
                    preview.Add(cells);
                }
                sheets.Add(new
                {
                    index = i, name = (string)sheet.Name,
                    rowsInUsedRange = rowCount, columnsInUsedRange = columnCount,
                    topLeftPreview = preview
                });
            }
            finally
            {
                OfficeCom.Release(used);
                OfficeCom.Release(worksheet);
            }
        }
        return new { worksheetCount = total, sheets, truncated = total > limit };
    }

    private static object ReadPowerPoint(dynamic presentation, int limit)
    {
        int total = (int)presentation.Slides.Count;
        var slides = new List<object>();
        for (int i = 1; i <= Math.Min(total, limit); i++)
        {
            object? slide = null;
            try
            {
                slide = presentation.Slides.Item(i);
                dynamic s = slide;
                int shapes = (int)s.Shapes.Count;
                var texts = new List<string>();
                for (int j = 1; j <= Math.Min(shapes, 30); j++)
                {
                    object? shape = null;
                    try
                    {
                        shape = s.Shapes.Item(j);
                        dynamic sh = shape;
                        if ((int)sh.HasTextFrame != 0 && (int)sh.TextFrame.HasText != 0)
                        {
                            string text = Clip(Convert.ToString(sh.TextFrame.TextRange.Text), 300);
                            if (!string.IsNullOrWhiteSpace(text)) texts.Add(text);
                        }
                    }
                    finally { OfficeCom.Release(shape); }
                }
                slides.Add(new { index = i, shapeCount = shapes, texts });
            }
            finally { OfficeCom.Release(slide); }
        }
        return new { slideCount = total, slides, truncated = total > limit };
    }

    private static (string Key, string ProgId) Resolve(string application)
    {
        string key = (application ?? "").Trim().ToLowerInvariant();
        if (!ProgIds.TryGetValue(key, out string? progId))
            throw new ArgumentException("application must be word, excel or powerpoint.");
        return (key, progId);
    }

    private static string Clip(string? text, int max) =>
        (text ?? "").Length <= max ? text ?? "" : text![..max] + "…";

    private static string Error(string code, string message) =>
        JsonSerializer.Serialize(new { error = new { code, message } });

    private static string Execute(Func<string> action)
    {
        try { return OfficeCom.RunInSta(action); }
        catch (TimeoutException) { return Error("timeout", "Office is busy or unresponsive; no changes were requested."); }
        catch (PlatformNotSupportedException) { return Error("unsupported_platform", "This desktop COM backend requires Windows."); }
        catch (Exception ex)
        {
            // Avoid leaking absolute paths, Office content or COM details to clients.
            return Error("office_read_failed", ex is ArgumentException
                ? "Invalid application argument. Use word, excel or powerpoint."
                : "Could not read the Office document. Check desktop permissions and try again.");
        }
    }
}
