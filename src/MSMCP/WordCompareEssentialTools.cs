using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Word's own comparison engine. It creates a new unsaved comparison window;
/// neither original document is modified or automatically saved.
/// </summary>
[McpServerToolType]
public static class WordCompareEssentialTools
{
    [McpServerTool, Description(
        "Compare TWO already-open, saved, exactly allowlisted local DOCX files " +
        "using Word's native tracked-revisions engine. Creates a NEW UNSAVED " +
        "comparison document; the originals remain unchanged. Requires both " +
        "exact names, indexes, local approval and fresh post-consent checks. " +
        "The comparison result must be reviewed and saved manually in Word.")]
    public static string WordCompareOpenDocuments(int documentIndex,
        string expectedDocumentName, int revisedDocumentIndex,
        string expectedRevisedDocumentName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, original) =>
        {
            if (revisedDocumentIndex is < 1 or > 100 ||
                revisedDocumentIndex == documentIndex ||
                string.IsNullOrWhiteSpace(expectedRevisedDocumentName))
                return WordContext.Error("invalid_comparison",
                    "Specify two different, already-open Word documents and exact names.");

            object? app = null, documents = null, revised = null, compared = null;
            try
            {
                app = original.Application;
                documents = ((dynamic)app).Documents;
                dynamic collection = documents;
                int countBefore = (int)collection.Count;
                if (revisedDocumentIndex > countBefore)
                    return WordContext.Error("stale_index", "Second Word document is not open.");
                revised = collection.Item(revisedDocumentIndex);
                dynamic second = revised;
                string originalPath = (string)original.FullName;
                string revisedPath = (string)second.FullName;
                bool Matches()
                {
                    try
                    {
                        return (int)collection.Count == countBefore &&
                            (string)original.Name == expectedDocumentName &&
                            (string)second.Name == expectedRevisedDocumentName &&
                            (string)original.FullName == originalPath &&
                            (string)second.FullName == revisedPath &&
                            (bool)original.Saved && (bool)second.Saved &&
                            string.Equals(Path.GetExtension(originalPath), ".docx",
                                StringComparison.OrdinalIgnoreCase) &&
                            string.Equals(Path.GetExtension(revisedPath), ".docx",
                                StringComparison.OrdinalIgnoreCase) &&
                            !string.Equals(Path.GetFullPath(originalPath),
                                Path.GetFullPath(revisedPath), StringComparison.OrdinalIgnoreCase) &&
                            DocumentAccessPolicy.IsAllowed(originalPath) &&
                            DocumentAccessPolicy.IsAllowed(revisedPath) &&
                            File.Exists(originalPath) && File.Exists(revisedPath);
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Both files must be saved, distinct, open, and on the exact document allowlist.");
                if (!WordContext.Approve("COMPARE two Word documents",
                    expectedDocumentName + " vs " + expectedRevisedDocumentName,
                    "Two saved local files",
                    "Create a NEW unsaved Word comparison with tracked changes; originals stay unchanged"))
                    return WordContext.Error("cancelled", "Local user declined Word comparison.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(original, expectedDocumentName, originalPath) ||
                    !Matches())
                    return WordContext.Error("scope_changed",
                        "File identity, write opt-in, or comparison scope changed during approval.");
                try
                {
                    // wdCompareDestinationNew = 2. Never select "Original" or
                    // "Revised" as the comparison destination.
                    compared = ((dynamic)app).CompareDocuments(
                        OriginalDocument: original, RevisedDocument: second,
                        Destination: 2);
                    dynamic result = compared;
                    return JsonSerializer.Serialize(new {
                        status = (int)collection.Count > countBefore
                            ? "created_unverified" : "invoked_unverified",
                        comparisonName = WordContext.Short((string)result.Name, 140),
                        documentsBefore = countBefore,
                        documentsAfter = (int)collection.Count,
                        saved = false, originalFilesSavedByMsmcp = false,
                        note = "The comparison is a NEW unsaved Word window and outside the saved-document allowlist. Inspect and save it manually; list indices may change."
                    });
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Word comparison could have opened an unsaved result. Inspect open documents before retrying.");
                }
            }
            finally
            {
                // Releasing a COM wrapper is NOT closing the new comparison.
                OfficeCom.Release(compared); OfficeCom.Release(revised);
                OfficeCom.Release(documents); OfficeCom.Release(app);
            }
        });
}
