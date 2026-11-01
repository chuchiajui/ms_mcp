using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Four content-control insertions and two bounded metadata/lock edits.
/// Insertions never replace anchor text: the new control is added to a
/// collapsed Word range. All mutations require local Windows confirmation.
/// </summary>
[McpServerToolType]
public static class WordFormBatchTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description("Insert an empty Word rich-text content control immediately before/after exact text, without replacing it. Requires expected content-control count.")]
    public static string WordInsertRichTextControl(int documentIndex, string expectedDocumentName,
        int anchorStart, string expectedAnchorText, string placement,
        int expectedControlCount, string title, string tag) =>
        Insert(documentIndex, expectedDocumentName, anchorStart,
            expectedAnchorText, placement, expectedControlCount, title, tag,
            controlType: 0, firstChoice: null, secondChoice: null);

    [McpServerTool, Description("Insert an empty Word plain-text content control immediately before/after exact text, without replacing it. Requires expected content-control count.")]
    public static string WordInsertPlainTextControl(int documentIndex, string expectedDocumentName,
        int anchorStart, string expectedAnchorText, string placement,
        int expectedControlCount, string title, string tag) =>
        Insert(documentIndex, expectedDocumentName, anchorStart,
            expectedAnchorText, placement, expectedControlCount, title, tag,
            controlType: 1, firstChoice: null, secondChoice: null);

    [McpServerTool, Description("Insert an empty Word date-picker content control immediately before/after exact text. Requires expected content-control count and explicit local approval.")]
    public static string WordInsertDateControl(int documentIndex, string expectedDocumentName,
        int anchorStart, string expectedAnchorText, string placement,
        int expectedControlCount, string title, string tag) =>
        Insert(documentIndex, expectedDocumentName, anchorStart,
            expectedAnchorText, placement, expectedControlCount, title, tag,
            controlType: 6, firstChoice: null, secondChoice: null);

    [McpServerTool, Description("Insert a Word dropdown content control with two explicit nonempty options immediately before/after exact text. Requires expected content-control count and local approval.")]
    public static string WordInsertDropdownControl(int documentIndex, string expectedDocumentName,
        int anchorStart, string expectedAnchorText, string placement, int expectedControlCount,
        string title, string tag, string firstChoice, string secondChoice) =>
        Insert(documentIndex, expectedDocumentName, anchorStart,
            expectedAnchorText, placement, expectedControlCount, title, tag,
            controlType: 4, firstChoice, secondChoice);

    private static bool ValidLabel(string? text, bool allowEmpty = false) =>
        text is not null && text.Length <= 100 &&
        (allowEmpty || !string.IsNullOrWhiteSpace(text)) &&
        text.IndexOfAny(new[] { '\r', '\n', '\a' }) < 0;

    private static string Insert(int documentIndex, string name,
        int anchorStart, string expectedAnchorText, string placement,
        int expectedCount, string title, string tag, int controlType,
        string? firstChoice, string? secondChoice) =>
        WordContext.Write(documentIndex, name, (ct, d) =>
        {
            if (anchorStart < 0 || string.IsNullOrEmpty(expectedAnchorText) ||
                expectedAnchorText.Length > 2000 ||
                expectedAnchorText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                placement is not ("before" or "after") ||
                expectedCount is < 0 or > 5000 ||
                !ValidLabel(title) || !ValidLabel(tag, allowEmpty: true) ||
                (controlType == 4 &&
                    (!ValidLabel(firstChoice) || !ValidLabel(secondChoice) ||
                     string.Equals(firstChoice, secondChoice, StringComparison.Ordinal))))
                return WordContext.Error("invalid_control", "Invalid anchor, placement, count or control labels; dropdown requires two distinct choices.");

            object? content = null, anchor = null, insertion = null, control = null;
            object? dropdown = null, firstEntry = null, secondEntry = null;
            try
            {
                content = d.Content;
                int documentEnd = (int)((dynamic)content).End;
                if (expectedAnchorText.Length >= documentEnd - anchorStart)
                    return WordContext.Error("invalid_anchor", "The anchor extends past the final document mark.");
                anchor = d.Range(anchorStart, anchorStart + expectedAnchorText.Length);
                dynamic a = anchor;
                int point = placement == "before" ? anchorStart : anchorStart + expectedAnchorText.Length;
                if (point >= documentEnd - 1)
                    return WordContext.Error("invalid_anchor", "Cannot insert at the document's protected final paragraph mark.");
                bool Matches() => (int)a.Start == anchorStart &&
                    (int)a.End == anchorStart + expectedAnchorText.Length &&
                    (string)a.Text == expectedAnchorText &&
                    (int)d.ContentControls.Count == expectedCount &&
                    (int)((dynamic)content).End == documentEnd;
                if (!Matches()) return WordContext.Error("edit_conflict", "Anchor text or control count changed.");
                insertion = d.Range(point, point);
                // wdInTable=12; insertion in table, other content controls, and a
                // tracked-change session need independent fixtures before support.
                if ((bool)((dynamic)insertion).Information(12))
                    return WordContext.Error("table_control_unsupported", "Inserting controls into tables is unsupported.");

                string path = (string)d.FullName;
                if (!WordContext.Approve("Insert Word content control",
                    $"{title}, type {controlType}, {placement} anchor at {point}",
                    $"{expectedCount} existing controls; anchor {expectedAnchorText}",
                    $"Create control; tag={tag}; options={firstChoice ?? "-"} / {secondChoice ?? "-"}"))
                    return WordContext.Error("cancelled", "User declined control insertion.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, name, path))
                    return WordContext.Error("scope_changed", "Document identity or write permission changed.");
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Anchor or control count changed during confirmation.");
                control = d.ContentControls.Add(controlType, insertion);
                dynamic c = control;
                c.Title = title;
                c.Tag = tag;
                if (controlType == 4)
                {
                    dropdown = c.DropdownListEntries;
                    dynamic entries = dropdown;
                    firstEntry = entries.Add(firstChoice);
                    secondEntry = entries.Add(secondChoice);
                }
                bool verified = (int)d.ContentControls.Count == expectedCount + 1 &&
                    (int)c.Type == controlType &&
                    (string)c.Title == title && (string)c.Tag == tag;
                return Json(new
                {
                    status = verified ? "applied" : "verification_failed",
                    controlType, controlId = (string)c.ID,
                    title, tag, count = (int)d.ContentControls.Count,
                    savedByMsmcp = false, automaticRollback = false,
                    note = "Inspect control placeholder, selection and neighboring text in Word."
                });
            }
            finally
            {
                OfficeCom.Release(secondEntry); OfficeCom.Release(firstEntry);
                OfficeCom.Release(dropdown); OfficeCom.Release(control);
                OfficeCom.Release(insertion); OfficeCom.Release(anchor); OfficeCom.Release(content);
            }
        });

    [McpServerTool, Description("Set a Word content control's Title or Tag, after checking its ID, type, existing value and exact expected text. Requires local approval.")]
    public static string WordSetContentControlTitleTag(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedControlId, int expectedControlType,
        string expectedText, string property, string expectedValue, string newValue) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (controlIndex < 1 || controlIndex > (int)d.ContentControls.Count ||
                string.IsNullOrWhiteSpace(expectedControlId) ||
                expectedControlType is < 0 or > 9 ||
                expectedText is null || expectedText.Length > 5000 ||
                property is not ("title" or "tag") ||
                !ValidLabel(expectedValue, allowEmpty: true) ||
                !ValidLabel(newValue, allowEmpty: property == "tag"))
                return WordContext.Error("invalid_control_metadata", "Invalid content control identity or title/tag.");

            object? control = null, range = null;
            try
            {
                control = d.ContentControls.Item(controlIndex);
                dynamic c = control;
                range = c.Range;
                dynamic r = range;
                string Read()
                {
                    if ((string)c.ID != expectedControlId || (int)c.Type != expectedControlType ||
                        (string)r.Text != expectedText || (bool)c.LockContentControl)
                        return "[control identity, text or lock changed]";
                    return property == "title" ? (string)c.Title : (string)c.Tag;
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word content control " + property,
                    $"control {controlIndex}, ID {expectedControlId}",
                    expectedValue, newValue, Read,
                    () => { if (property == "title") c.Title = newValue; else c.Tag = newValue; });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(control); }
        });

    [McpServerTool, Description("Set Word content-control LockContents or LockContentControl state, with exact ID, type and previous state checks. Local confirmation required.")]
    public static string WordSetContentControlLocks(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedControlId, int expectedControlType,
        string expectedText, string property, bool expectedLocked, bool newLocked) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (controlIndex < 1 || controlIndex > (int)d.ContentControls.Count ||
                string.IsNullOrWhiteSpace(expectedControlId) ||
                expectedControlType is < 0 or > 9 || expectedText is null ||
                expectedText.Length > 5000 ||
                property is not ("LockContents" or "LockContentControl"))
                return WordContext.Error("invalid_control_lock", "Invalid content control identity or lock property.");
            object? control = null, range = null;
            try
            {
                control = d.ContentControls.Item(controlIndex);
                dynamic c = control;
                range = c.Range;
                dynamic r = range;
                string Read()
                {
                    if ((string)c.ID != expectedControlId || (int)c.Type != expectedControlType ||
                        (string)r.Text != expectedText)
                        return "[control identity or text changed]";
                    bool locked = property == "LockContents" ?
                        (bool)c.LockContents : (bool)c.LockContentControl;
                    return locked ? "true" : "false";
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName, (string)d.FullName,
                    "Set Word content control " + property,
                    $"control {controlIndex}, ID {expectedControlId}",
                    expectedLocked ? "true" : "false", newLocked ? "true" : "false",
                    Read,
                    () => { if (property == "LockContents") c.LockContents = newLocked;
                        else c.LockContentControl = newLocked; });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(control); }
        });
}
