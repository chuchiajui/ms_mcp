using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Replace a bounded existing native Word OMath expression, then ask Word
/// to rebuild it. The operation can normalize expression syntax.
/// </summary>
[McpServerToolType]
public static class WordEquationEditTools
{
    [McpServerTool, Description(
        "Replace the linear text of an EXISTING native Word OMath expression " +
        "and rebuild professional display. Requires exact equation index, " +
        "start/end/text, current equation count and native consent. Does not " +
        "save; formula may be normalized and must be reviewed in Word.")]
    public static string WordReplaceEquationExpression(
        int documentIndex, string expectedDocumentName, int equationIndex,
        int expectedStart, int expectedEnd, string expectedExpression,
        int expectedEquationCount, string newExpression) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (equationIndex is < 1 or > 500 ||
                expectedEquationCount is < 1 or > 500 ||
                equationIndex > expectedEquationCount ||
                expectedStart < 0 || expectedEnd <= expectedStart ||
                string.IsNullOrWhiteSpace(expectedExpression) ||
                expectedExpression.Length > 2000 ||
                string.IsNullOrWhiteSpace(newExpression) ||
                newExpression.Length > 2000 ||
                expectedExpression.IndexOfAny(new[] { '\r', '\a', '\0' }) >= 0 ||
                newExpression.IndexOfAny(new[] { '\r', '\a', '\0' }) >= 0)
                return WordContext.Error("invalid_equation",
                    "Specify an existing 1–2000-character native equation and exact range.");
            object? math = null, range = null;
            try
            {
                if ((int)d.OMaths.Count != expectedEquationCount)
                    return WordContext.Error("edit_conflict", "Equation count differs.");
                math = d.OMaths.Item(equationIndex);
                dynamic m = math;
                range = m.Range;
                dynamic r = range;
                bool Matches()
                {
                    try
                    {
                        return (int)d.OMaths.Count == expectedEquationCount &&
                            (int)r.Start == expectedStart &&
                            (int)r.End == expectedEnd &&
                            (string)r.Text == expectedExpression &&
                            (int)r.Tables.Count == 0;
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Equation count, text or range changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("REPLACE Word native equation",
                    "equation " + equationIndex + ", start " + expectedStart,
                    expectedExpression, newExpression +
                    " (Word may normalize the math and change its layout)"))
                    return WordContext.Error("cancelled", "User declined equation replacement.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) ||
                    !Matches())
                    return WordContext.Error("scope_changed",
                        "Document or equation changed during permission dialog.");
                try
                {
                    m.Linearize();
                    object? linear = null;
                    try
                    {
                        linear = m.Range;
                        ((dynamic)linear).Text = newExpression;
                    }
                    finally { OfficeCom.Release(linear); }
                    m.BuildUp();
                    return JsonSerializer.Serialize(new {
                        status = "invoked_unverified", equationIndex,
                        saved = false, automaticRollback = false,
                        note = "Word may normalize the new OMath expression. Verify math, alignment and existing numbering in Word before saving."
                    });
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Equation text/display may have changed before the error. Inspect Word before retrying.");
                }
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(math); }
        });
}
