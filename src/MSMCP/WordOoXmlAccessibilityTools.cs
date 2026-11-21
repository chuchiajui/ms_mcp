using System.ComponentModel;
using System.IO.Compression;
using System.Text.Json;
using System.Xml;
using System.Xml.Linq;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Read-only OOXML accessibility analysis of SAVED DOCX parts, not Word's
/// proprietary full Accessibility Checker or live screen-reader certification.
/// </summary>
[McpServerToolType]
public static class WordOoXmlAccessibilityTools
{
    private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
    private static readonly XNamespace WP = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing";
    private static readonly XNamespace DC = "http://purl.org/dc/elements/1.1/";

    private static string? SavedFile(int documentIndex, string expectedDocumentName,
        out string? error)
    {
        string result = WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (!(bool)d.Saved)
                return WordContext.Error("unsaved_changes", "This audit examines only an on-disk DOCX. Save a disposable copy first.");
            return JsonSerializer.Serialize(new { path = (string)d.FullName });
        });
        using var parsed = JsonDocument.Parse(result);
        if (parsed.RootElement.TryGetProperty("error", out _))
        {
            error = result;
            return null;
        }
        error = null;
        return parsed.RootElement.GetProperty("path").GetString();
    }

    private static XDocument LoadXml(ZipArchiveEntry entry)
    {
        if (entry.Length > 8_000_000)
            throw new InvalidDataException("XML part exceeds safe maximum.");
        using var stream = entry.Open();
        using var reader = XmlReader.Create(stream, new XmlReaderSettings
        {
            DtdProcessing = DtdProcessing.Prohibit,
            XmlResolver = null,
            MaxCharactersInDocument = 9_000_000,
            MaxCharactersFromEntities = 0,
            IgnoreProcessingInstructions = true
        });
        return XDocument.Load(reader, LoadOptions.None);
    }

    private static string Content(XElement node, int max = 100)
    {
        string value = string.Concat(node.Descendants(W + "t").Select(x => (string?)x ?? ""));
        value = value.Trim();
        return WordContext.Short(value, max);
    }

    private static object Analyze(string path, bool landmarksOnly, int maxResults)
    {
        if (string.IsNullOrWhiteSpace(path) ||
            !path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
            !DocumentAccessPolicy.IsAllowed(path))
            return new { error = new { code = "source_denied", message = "Saved DOCX allowlist required." } };
        var file = new FileInfo(path);
        if (!file.Exists || file.Length is < 1 or > 50_000_000 ||
            (file.Attributes & FileAttributes.ReparsePoint) != 0)
            return new { error = new { code = "invalid_package", message = "DOCX must be local and <=50MB." } };

        using var source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
        using var archive = new ZipArchive(source, ZipArchiveMode.Read, leaveOpen: true);
        if (archive.Entries.Count > 2500)
            throw new InvalidDataException("Archive has too many parts.");
        var issueList = new List<object>();
        var landmarks = new List<object>();
        int paragraphs = 0, tables = 0, images = 0, hyperlinks = 0, headings = 0, issues = 0;
        int? previousHeading = null;
        void Issue(string code, string part, string location)
        {
            issues++;
            if (issueList.Count < maxResults)
                issueList.Add(new { code, part, location });
        }
        void Landmark(string role, string part, string location, string name, int? level = null)
        {
            if (landmarks.Count < maxResults)
                landmarks.Add(new { role, part, location, name, level });
        }

        var contentTypes = archive.GetEntry("[Content_Types].xml");
        if (contentTypes is null || archive.GetEntry("word/document.xml") is null)
            throw new InvalidDataException("Missing OOXML package core.");
        var eligibleParts = archive.Entries.Where(e =>
            e.FullName == "word/document.xml" ||
            (e.FullName.StartsWith("word/header", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal)) ||
            (e.FullName.StartsWith("word/footer", StringComparison.Ordinal) && e.FullName.EndsWith(".xml", StringComparison.Ordinal)))
            .Take(60).ToList();

        foreach (ZipArchiveEntry part in eligibleParts)
        {
            XDocument xml = LoadXml(part);
            var body = xml.Root ?? throw new InvalidDataException("Missing root XML.");
            if (part.FullName.StartsWith("word/header", StringComparison.Ordinal))
                Landmark("header", part.FullName, "story", "Document header");
            if (part.FullName.StartsWith("word/footer", StringComparison.Ordinal))
                Landmark("footer", part.FullName, "story", "Document footer");

            foreach (var p in body.Descendants(W + "p"))
            {
                paragraphs++;
                if (paragraphs > 100000)
                    throw new InvalidDataException("Too many Word paragraphs.");
                string? style = p.Element(W + "pPr")?.Element(W + "pStyle")?.Attribute(W + "val")?.Value;
                if (!string.IsNullOrWhiteSpace(style) &&
                    style.StartsWith("Heading", StringComparison.OrdinalIgnoreCase) &&
                    int.TryParse(style["Heading".Length..], out int level) && level is >= 1 and <= 9)
                {
                    headings++;
                    if (previousHeading.HasValue && level > previousHeading.Value + 1)
                        Issue("skipped_heading_level", part.FullName, "paragraph " + paragraphs);
                    previousHeading = level;
                    string label = Content(p);
                    if (label.Length == 0)
                        Issue("empty_heading", part.FullName, "paragraph " + paragraphs);
                    Landmark("heading", part.FullName, "paragraph " + paragraphs, label, level);
                }
            }

            foreach (var t in body.Descendants(W + "tbl"))
            {
                tables++;
                if (tables > 3000) throw new InvalidDataException("Too many tables.");
                var firstRow = t.Elements(W + "tr").FirstOrDefault();
                bool designated = firstRow?.Element(W + "trPr")?
                    .Element(W + "tblHeader") is not null;
                if (!designated)
                    Issue("table_without_designated_header", part.FullName, "table " + tables);
                Landmark("table", part.FullName, "table " + tables,
                    Content(firstRow ?? t, 80));
            }

            foreach (var image in body.Descendants(WP + "docPr"))
            {
                images++;
                if (images > 10000) throw new InvalidDataException("Too many images.");
                string? description = (string?)image.Attribute("descr");
                string? title = (string?)image.Attribute("title");
                if (string.IsNullOrWhiteSpace(description) &&
                    string.IsNullOrWhiteSpace(title))
                    Issue("picture_without_alt_text", part.FullName, "image " + images);
            }

            foreach (var link in body.Descendants(W + "hyperlink"))
            {
                hyperlinks++;
                if (hyperlinks > 10000) throw new InvalidDataException("Too many links.");
                if (Content(link, 100).Length == 0)
                    Issue("empty_hyperlink_text", part.FullName, "link " + hyperlinks);
            }
        }

        ZipArchiveEntry? core = archive.GetEntry("docProps/core.xml");
        if (core is not null)
        {
            string title = (string?)LoadXml(core).Root?.Element(DC + "title") ?? "";
            if (string.IsNullOrWhiteSpace(title))
                Issue("missing_document_title", "docProps/core.xml", "title");
        }
        else Issue("missing_document_properties", "docProps/core.xml", "core");
        return new {
            status = landmarksOnly ? "structural_landmarks_only" : "partial_ooxml_accessibility_audit",
            source = "saved_docx_only", paragraphs, headings, tables, images, hyperlinks,
            issueCount = issues, issues = landmarksOnly ? Array.Empty<object>() : issueList.ToArray(),
            landmarks = landmarksOnly ? landmarks.ToArray() : Array.Empty<object>(),
            truncated = issues > maxResults || landmarks.Count >= maxResults,
            note = "Static OOXML analysis is not Microsoft Word's complete Accessibility Checker and does not prove NVDA/Narrator compatibility or inspect unsaved edits."
        };
    }

    [McpServerTool, Description("Audit bounded saved-DOCX alt text, headings, tables, links and title; read-only, not full Word Accessibility Checker.")]
    public static string WordAuditSavedDocxAccessibility(int documentIndex,
        string expectedDocumentName, int maxResults = 50)
    {
        if (maxResults is < 1 or > 100)
            return WordContext.Error("invalid_limit", "Use maxResults 1–100.");
        string? path = SavedFile(documentIndex, expectedDocumentName, out var error);
        if (error is not null) return error;
        try { return JsonSerializer.Serialize(Analyze(path!, false, maxResults)); }
        catch (Exception e) when (e is IOException or InvalidDataException or XmlException
                                  or UnauthorizedAccessException or ArgumentException)
        {
            return WordContext.Error("accessibility_audit_failed", "Cannot safely inspect DOCX OOXML; no changes made.");
        }
    }

    [McpServerTool, Description("Read ordered saved-DOCX header/footer, heading and table structural landmarks; not ARIA or screen-reader certification.")]
    public static string WordListSavedDocxLandmarks(int documentIndex,
        string expectedDocumentName, int maxResults = 100)
    {
        if (maxResults is < 1 or > 150)
            return WordContext.Error("invalid_limit", "Use maxResults 1–150.");
        string? path = SavedFile(documentIndex, expectedDocumentName, out var error);
        if (error is not null) return error;
        try { return JsonSerializer.Serialize(Analyze(path!, true, maxResults)); }
        catch (Exception e) when (e is IOException or InvalidDataException or XmlException
                                  or UnauthorizedAccessException or ArgumentException)
        {
            return WordContext.Error("landmark_audit_failed", "Cannot safely inspect DOCX OOXML; no changes made.");
        }
    }
}
