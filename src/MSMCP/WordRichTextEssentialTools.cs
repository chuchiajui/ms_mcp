using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Duplicate a bounded formatted span inside the same allowlisted Word DOCX.
/// Uses Word Range.FormattedText directly, not the global clipboard.
/// </summary>
[McpServerToolType]
public static class WordRichTextEssentialTools
{
    [McpServerTool, Description(
        "Copy and paste a bounded Word text span WITH character formatting into " +
        "a second location in the SAME document, without using the clipboard. " +
        "Only plain paragraph text without fields, tables, inline shapes or paragraph " +
        "marks. Requires exact source and destination anchors plus native confirmation.")]
    public static string WordDuplicateFormattedText(
        int documentIndex, string expectedDocumentName,
        int sourceStart, string expectedSourceText, int insertAt,
        string expectedLeftText, string expectedRightText) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sourceStart < 0 || insertAt < 0 ||
                string.IsNullOrEmpty(expectedSourceText) || expectedSourceText.Length > 2000 ||
                expectedSourceText.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                expectedLeftText is null || expectedRightText is null ||
                expectedLeftText.Length > 80 || expectedRightText.Length > 80 ||
                expectedLeftText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                expectedRightText.IndexOfAny(new[] { '\r', '\a' }) >= 0 ||
                (insertAt >= sourceStart && insertAt <= sourceStart + expectedSourceText.Length))
                return WordContext.Error("invalid_rich_text",
                    "Use a bounded range and a destination outside that source span.");
            object? source = null, target = null, content = null, formatted = null;
            try
            {
                content = d.Content;
                int end = (int)((dynamic)content).End;
                if (sourceStart + expectedSourceText.Length >= end ||
                    insertAt < expectedLeftText.Length ||
                    insertAt + expectedRightText.Length >= end)
                    return WordContext.Error("invalid_range", "Text positions must be inside the Word main body.");
                source = d.Range(sourceStart, sourceStart + expectedSourceText.Length);
                target = d.Range(insertAt, insertAt);
                dynamic src = source, dst = target;
                int originalParagraphs = (int)d.Paragraphs.Count;
                bool Matches()
                {
                    object? left = null, right = null;
                    try
                    {
                        left = d.Range(insertAt - expectedLeftText.Length, insertAt);
                        right = d.Range(insertAt, insertAt + expectedRightText.Length);
                        return (int)src.Start == sourceStart &&
                            (int)src.End == sourceStart + expectedSourceText.Length &&
                            (string)src.Text == expectedSourceText &&
                            (int)src.Fields.Count == 0 &&
                            (int)src.Tables.Count == 0 &&
                            (int)src.InlineShapes.Count == 0 &&
                            (int)dst.Start == insertAt && (int)dst.End == insertAt &&
                            (int)dst.Tables.Count == 0 &&
                            (string)((dynamic)left).Text == expectedLeftText &&
                            (string)((dynamic)right).Text == expectedRightText &&
                            (int)d.Paragraphs.Count == originalParagraphs;
                    }
                    catch { return false; }
                    finally { OfficeCom.Release(left); OfficeCom.Release(right); }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Formatted source or destination anchors changed, or range contains embedded objects.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Copy formatted Word text (same document)",
                    "source " + sourceStart + " → destination " + insertAt,
                    expectedSourceText,
                    "Duplicate text and character formatting; document will not be saved"))
                    return WordContext.Error("cancelled", "User declined formatted copy.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed", "Text or document changed during confirmation.");

                int originalEnd = (int)((dynamic)content).End;
                try
                {
                    formatted = src.FormattedText;
                    dst.FormattedText = formatted;
                    object? verify = null;
                    try
                    {
                        verify = d.Range(insertAt, insertAt + expectedSourceText.Length);
                        bool verified = (string)((dynamic)verify).Text == expectedSourceText &&
                            (int)((dynamic)content).End == originalEnd + expectedSourceText.Length;
                        return JsonSerializer.Serialize(new {
                            status = verified ? "applied" : "verification_failed",
                            saved = false, automaticRollback = false,
                            note = "Inspect inline formatting and neighboring text in Word; clipboard was not changed." });
                    }
                    finally { OfficeCom.Release(verify); }
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Formatted insertion failed or may be partially applied. Inspect Word before retrying.");
                }
            }
            finally
            {
                OfficeCom.Release(formatted); OfficeCom.Release(target);
                OfficeCom.Release(source); OfficeCom.Release(content);
            }
        });
}
