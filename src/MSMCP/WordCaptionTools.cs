using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

[McpServerToolType]
public static class WordCaptionTools
{
    [McpServerTool, Description(
        "Insert a native Word caption above or below an existing table. " +
        "Requires a pre-existing caption label, exact table range and native approval.")]
    public static string WordInsertTableCaption(int documentIndex, string expectedDocumentName,
        int tableIndex, int expectedTableStart, string captionLabel,
        string title, bool above = false) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (tableIndex is < 1 or > 10000 || tableIndex > (int)d.Tables.Count ||
                expectedTableStart < 0 || string.IsNullOrWhiteSpace(captionLabel) ||
                captionLabel.Length > 50 || title is null || title.Length > 200 ||
                title.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0)
                return WordContext.Error("invalid_caption", "Specify an existing table and short title.");
            object? table = null, range = null, labels = null, label = null, app = null;
            try
            {
                table = d.Tables.Item(tableIndex);
                range = ((dynamic)table).Range;
                dynamic r = range;
                app = d.Application;
                labels = ((dynamic)app).CaptionLabels;
                label = ((dynamic)labels).Item(captionLabel);
                if (!string.Equals((string)((dynamic)label).Name,
                    captionLabel, StringComparison.OrdinalIgnoreCase))
                    return WordContext.Error("invalid_label", "Caption label is not available in Word.");
                int originalEnd = (int)r.End, fieldCount = (int)d.Fields.Count;
                string originalText = WordContext.Short((string)r.Text, 10000);
                bool Matches() => (int)r.Start == expectedTableStart &&
                    (int)r.End == originalEnd &&
                    WordContext.Short((string)r.Text, 10000) == originalText &&
                    (int)d.Fields.Count == fieldCount;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Table identity or fields changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Insert Word table caption",
                    "table " + tableIndex, "Existing table without requested caption",
                    captionLabel + " [sequence] " + title))
                    return WordContext.Error("cancelled", "User declined caption insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Table or document changed during confirmation.");
                r.InsertCaption(Label: captionLabel, Title: " " + title,
                    Position: above ? 0 : 1);
                return JsonSerializer.Serialize(new {
                    status = (int)d.Fields.Count > fieldCount ? "applied" : "invoked_unverified",
                    saved = false, automaticRollback = false,
                    note = "Check caption text/numbering/position in Word before saving." });
            }
            finally
            {
                OfficeCom.Release(label); OfficeCom.Release(labels);
                OfficeCom.Release(app); OfficeCom.Release(range); OfficeCom.Release(table);
            }
        });
}
