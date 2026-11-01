using System.ComponentModel;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Explicitly reviewed accept/reject for Word Track Changes.
/// Never alters revision history without a local Yes/No confirmation.
/// </summary>
[McpServerToolType]
public static class WordRevisionEssentialTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);
    private static string Hash(string value) =>
        Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(value)));

    private static string? Snapshot(dynamic doc)
    {
        int count = (int)doc.Revisions.Count;
        if (count > 200) return null;
        var parts = new StringBuilder();
        parts.Append(count).Append(':');
        for (int i = 1; i <= count; i++)
        {
            object? revision = null, range = null;
            try
            {
                revision = doc.Revisions.Item(i);
                dynamic rev = revision;
                range = rev.Range;
                dynamic r = range;
                string revisionText = (string)r.Text;
                // Never hash a truncated revision: edits beyond the preview
                // would evade the compare-and-set permission gate.
                if (revisionText.Length > 3000) return null;
                parts.Append((int)r.Start).Append(',').Append((int)r.End).Append(',')
                     .Append((int)rev.Type).Append(',')
                     .Append(Convert.ToString(rev.Author)).Append(',')
                     .Append(Convert.ToString(rev.Date)).Append(',')
                     .Append(revisionText).Append(';');
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(revision); }
        }
        return Hash(parts.ToString());
    }

    [McpServerTool, Description(
        "Read an exact SHA-256 revision snapshot before accepting/rejecting changes. " +
        "Includes revision count and an identifier of every revision; read-only.")]
    public static string WordRevisionSnapshot(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            int count = (int)d.Revisions.Count;
            if (count > 200)
                return WordContext.Error("too_many_revisions", "Revision tools are limited to 200 pending revisions.");
            string? hash = Snapshot((object)d);
            if (hash is null)
                return WordContext.Error("revision_snapshot_unavailable",
                    "A revision text range exceeds 3000 characters; bulk review is refused.");
            return Json(new { revisionCount = count, revisionHash = hash,
                note = "Hash includes revision type, author, timestamp and bounded text; it is not a persistent revision ID." });
        });

    [McpServerTool, Description(
        "Accept one Word tracked revision with a matching complete revision snapshot, " +
        "index, type and exact text; explicit native consent. No automatic save.")]
    public static string WordAcceptSelectedRevision(int documentIndex, string expectedDocumentName,
        int revisionIndex, int expectedRevisionType, string expectedRevisionText,
        int expectedRevisionCount, string expectedRevisionHash) =>
        Act(documentIndex, expectedDocumentName, false, true, revisionIndex,
            expectedRevisionType, expectedRevisionText, expectedRevisionCount, expectedRevisionHash);

    [McpServerTool, Description(
        "Reject one Word tracked revision with a matching complete revision snapshot, " +
        "index, type and exact text; explicit native consent. No automatic save.")]
    public static string WordRejectSelectedRevision(int documentIndex, string expectedDocumentName,
        int revisionIndex, int expectedRevisionType, string expectedRevisionText,
        int expectedRevisionCount, string expectedRevisionHash) =>
        Act(documentIndex, expectedDocumentName, false, false, revisionIndex,
            expectedRevisionType, expectedRevisionText, expectedRevisionCount, expectedRevisionHash);

    [McpServerTool, Description(
        "Accept ALL tracked Word revisions (maximum 200) after exact snapshot comparison " +
        "and native confirmation. This is destructive and may change document structure.")]
    public static string WordAcceptAllRevisions(int documentIndex, string expectedDocumentName,
        int expectedRevisionCount, string expectedRevisionHash) =>
        Act(documentIndex, expectedDocumentName, true, true, 0, 0, "",
            expectedRevisionCount, expectedRevisionHash);

    [McpServerTool, Description(
        "Reject ALL tracked Word revisions (maximum 200) after exact snapshot comparison " +
        "and native confirmation. This is destructive and may change document structure.")]
    public static string WordRejectAllRevisions(int documentIndex, string expectedDocumentName,
        int expectedRevisionCount, string expectedRevisionHash) =>
        Act(documentIndex, expectedDocumentName, true, false, 0, 0, "",
            expectedRevisionCount, expectedRevisionHash);

    private static string Act(int documentIndex, string expectedName, bool all, bool accept,
        int revisionIndex, int expectedType, string expectedText,
        int expectedCount, string expectedHash) =>
        WordContext.Write(documentIndex, expectedName, (ct, doc) =>
            Execute(ct, (object)doc, expectedName, all, accept, revisionIndex,
                expectedType, expectedText, expectedCount, expectedHash));

    private static string Execute(CancellationToken ct, dynamic d, string expectedName,
        bool all, bool accept, int index, int expectedType, string expectedText,
        int expectedCount, string expectedHash)
    {
        if (expectedCount is < 1 or > 200 || expectedHash is null ||
            expectedHash.Length != 64 || !expectedHash.All(c =>
                c is >= '0' and <= '9' or >= 'A' and <= 'F') ||
            (!all && (index < 1 || index > expectedCount ||
                expectedText is null || expectedText.Length > 3000)))
            return WordContext.Error("invalid_revision",
                "Use the exact current WordRevisionSnapshot (1-200 changes).");

        object? selected = null, range = null;
        try
        {
            // Document.AcceptAllRevisions / RejectAllRevisions may touch
            // header/footer and other stories not fully represented by the
            // main document revision snapshot. Fail closed for multi-story
            // documents rather than accepting unseen changes.
            if (all && (int)d.StoryRanges.Count != 1)
                return WordContext.Error("unsupported_multistory_review",
                    "Bulk revision decisions require a single-story Word document.");
            if ((int)d.Revisions.Count != expectedCount ||
                !string.Equals(Snapshot(d), expectedHash, StringComparison.Ordinal))
                return WordContext.Error("edit_conflict", "Tracked revisions changed since inspection.");

            bool MatchesSelected()
            {
                if (all) return true;
                try
                {
                    OfficeCom.Release(range);
                    OfficeCom.Release(selected);
                    range = null;
                    selected = null;
                    selected = d.Revisions.Item(index);
                    dynamic rev = selected;
                    range = rev.Range;
                    return (int)rev.Type == expectedType &&
                        WordContext.CleanText((string)((dynamic)range).Text, 3000) == expectedText;
                }
                catch { return false; }
            }

            if (!MatchesSelected())
                return WordContext.Error("edit_conflict", "Revision type or selected text differs.");
            string path = (string)d.FullName;
            string verb = accept ? "ACCEPT" : "REJECT";
            if (!WordContext.Approve(verb + (all ? " ALL Word revisions" : " one Word revision"),
                all ? "all " + expectedCount + " revisions" : "revision index " + index,
                "Snapshot " + expectedHash[..16] +
                    (all ? "" : ", existing text: " + WordContext.Short(expectedText, 250)),
                "Permanently apply " + verb + " to tracked changes (not saved yet)"))
                return WordContext.Error("cancelled", "Local user declined tracked-change operation.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, expectedName, path) ||
                (int)d.Revisions.Count != expectedCount ||
                Snapshot(d) != expectedHash || !MatchesSelected())
                return WordContext.Error("scope_changed", "Revision or document changed during approval.");

            if (all)
            {
                if (accept) d.AcceptAllRevisions();
                else d.RejectAllRevisions();
            }
            else
            {
                dynamic rev = selected!;
                if (accept) rev.Accept();
                else rev.Reject();
            }

            int after = (int)d.Revisions.Count;
            return Json(new {
                status = all ? (after == 0 ? "applied" : "verification_failed") :
                    (after < expectedCount ? "applied" : "verification_failed"),
                previousRevisionCount = expectedCount, revisionCount = after,
                accepted = accept, all, saved = false, automaticRollback = false,
                note = "Inspect affected text and formatting in Word; tracked revisions are not automatically restorable."
            });
        }
        catch
        {
            return WordContext.Error("revision_operation_failed",
                "Word could not complete the revision action; inspect document state before retrying.");
        }
        finally { OfficeCom.Release(range); OfficeCom.Release(selected); }
    }
}
