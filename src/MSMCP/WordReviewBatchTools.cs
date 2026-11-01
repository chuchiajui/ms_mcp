using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Explicit review metadata and single-comment deletion. Never accepts/rejects
/// revisions in bulk and never changes comment author identity.
/// </summary>
[McpServerToolType]
public static class WordReviewBatchTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);

    [McpServerTool, Description("Inspect a bounded page of reviewer names, initials and timestamps from Word comments/revisions for an explicitly allowlisted document. May contain personal information.")]
    public static string WordInspectReviewerInfo(int documentIndex, string expectedDocumentName,
        string source = "comments", int startIndex = 1, int pageSize = 10) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (source is not ("comments" or "revisions") ||
                startIndex < 1 || startIndex > 100000 || pageSize is < 1 or > 20)
                return WordContext.Error("invalid_review_source", "Use comments or revisions; startIndex >=1 and pageSize 1–20.");
            object? collection = null;
            try
            {
                collection = source == "comments" ? (object)d.Comments : (object)d.Revisions;
                dynamic items = collection;
                int count = (int)items.Count;
                if (startIndex > count + 1)
                    return WordContext.Error("invalid_index", "Reviewer information index out of range.");
                int last = Math.Min(count, startIndex + pageSize - 1);
                var data = new List<object>();
                for (int i = startIndex; i <= last; i++)
                {
                    object? item = null;
                    try
                    {
                        item = items.Item(i);
                        dynamic value = item;
                        string author = WordContext.Short(Convert.ToString(value.Author), 160);
                        string? initials = null;
                        if (source == "comments")
                        {
                            try { initials = WordContext.Short(Convert.ToString(value.Initial), 30); }
                            catch { initials = null; }
                        }
                        DateTime? date = null;
                        try { date = (DateTime)value.Date; }
                        catch { /* unavailable for a particular review item */ }
                        data.Add(new { index = i, author, initials, date });
                    }
                    finally { OfficeCom.Release(item); }
                }
                return Json(new
                {
                    source, total = count, items = data,
                    nextIndex = last < count ? last + 1 : (int?)null,
                    privacy = "Author names and review timestamps can be personal data; do not publish without permission."
                });
            }
            finally { OfficeCom.Release(collection); }
        });

    [McpServerTool, Description("Delete exactly one Word comment after comparing author, exact comment body, anchor range and comment collection count; local approval required. Does not erase document text.")]
    public static string WordDeleteComment(int documentIndex, string expectedDocumentName,
        int commentIndex, string expectedAuthor, string expectedCommentText,
        int expectedAnchorStart, int expectedAnchorEnd, string expectedAnchorText,
        int expectedCommentCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (commentIndex < 1 || commentIndex > (int)d.Comments.Count ||
                expectedCommentCount != (int)d.Comments.Count ||
                expectedCommentCount is < 1 or > 10000 ||
                string.IsNullOrWhiteSpace(expectedAuthor) ||
                expectedCommentText is null || expectedCommentText.Length > 5000 ||
                expectedAnchorText is null || expectedAnchorText.Length > 5000 ||
                expectedAnchorStart < 0 || expectedAnchorEnd < expectedAnchorStart)
                return WordContext.Error("invalid_comment", "Invalid review comment index, author, anchor or original count.");

            object? comment = null, body = null, anchor = null, replies = null;
            try
            {
                comment = d.Comments.Item(commentIndex);
                dynamic c = comment;
                body = c.Range;
                anchor = c.Scope;
                dynamic b = body;
                dynamic a = anchor;
                bool Matches()
                {
                    try
                    {
                        return (int)d.Comments.Count == expectedCommentCount &&
                            string.Equals((string)c.Author, expectedAuthor, StringComparison.Ordinal) &&
                            string.Equals(WordContext.CleanText((string)b.Text, 5000),
                                expectedCommentText, StringComparison.Ordinal) &&
                            (int)a.Start == expectedAnchorStart &&
                            (int)a.End == expectedAnchorEnd &&
                            string.Equals((string)a.Text, expectedAnchorText, StringComparison.Ordinal);
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Comment author, text, anchor or count changed.");
                replies = c.Replies;
                dynamic thread = replies;
                if ((int)thread.Count != 0)
                    return WordContext.Error("threaded_comment_unsupported",
                        "Comments containing replies cannot be deleted by this tool.");

                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Delete Word review comment",
                    $"comment {commentIndex} by {expectedAuthor}",
                    expectedCommentText + "\nAnchor: " + expectedAnchorText,
                    "Delete this comment only; preserve the document text"))
                    return WordContext.Error("cancelled", "User declined deleting the comment.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Document identity or write permission changed.");
                if (!Matches() || (int)thread.Count != 0)
                    return WordContext.Error("edit_conflict",
                        "Comment or reply thread changed during confirmation.");

                // Official Word Comment.DeleteRecursively removes replies too.
                // Refuse threaded comments with replies rather than deleting
                // additional review history without explicit authorization.
                c.DeleteRecursively();
                bool countReduced = (int)d.Comments.Count == expectedCommentCount - 1;
                object? remainingAnchor = null;
                try
                {
                    remainingAnchor = d.Range(expectedAnchorStart, expectedAnchorEnd);
                    bool textKept = string.Equals((string)((dynamic)remainingAnchor).Text,
                        expectedAnchorText, StringComparison.Ordinal);
                    return Json(new
                    {
                        status = countReduced && textKept ? "applied" : "verification_failed",
                        commentIndex, commentCount = (int)d.Comments.Count,
                        countReduced, textKept,
                        savedByMsmcp = false, automaticRollback = false,
                        note = "Deleting comments is not guaranteed to be undoable. Review Word before saving."
                    });
                }
                finally { OfficeCom.Release(remainingAnchor); }
            }
            finally
            {
                OfficeCom.Release(replies);
                OfficeCom.Release(anchor);
                OfficeCom.Release(body);
                OfficeCom.Release(comment);
            }
        });
}
