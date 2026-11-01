using System.Text.Json;
using System.Windows.Forms;

namespace MSMCP;

/// <summary>
/// All Word calls use the same serialized Office COM STA as existing Office
/// tools. No Office process, file or window is created by this class.
/// </summary>
internal static class WordContext
{
    public static string Read(int documentIndex, string expectedName, Func<dynamic, string> operation) =>
        Invoke(documentIndex, expectedName, false, (_, document) => operation(document));

    public static string Write(int documentIndex, string expectedName,
        Func<CancellationToken, dynamic, string> operation) =>
        Invoke(documentIndex, expectedName, true, operation);

    private static string Invoke(int index, string name, bool write,
        Func<CancellationToken, dynamic, string> operation)
    {
        if (index is < 1 or > 100 || string.IsNullOrWhiteSpace(name))
            return Error("invalid_target", "Use a 1-based document index (1–100) and its exact name.");
        if (write && !WriteEnabled())
            return Error("write_disabled", "Editing is disabled unless MSMCP_ENABLE_WRITES=1.");
        if (!DocumentAccessPolicy.HasAllowlist)
            return Error("scope_required", "Configure MSMCP_ALLOWED_FILES before accessing Word documents.");
        try
        {
            return OfficeCom.RunInSta(ct =>
            {
                object? application = OfficeCom.Attach("Word.Application");
                if (application is null) return Error("not_running", "Word is not accessible in this Windows desktop session.");
                object? document = null;
                try
                {
                    dynamic app = application;
                    if (index > (int)app.Documents.Count)
                        return Error("stale_index", "Word document index no longer exists.");
                    document = app.Documents.Item(index);
                    dynamic doc = document;
                    if (!string.Equals((string)doc.Name, name, StringComparison.Ordinal))
                        return Error("stale_document", "Word document name changed; list again.");
                    string fullName = (string)doc.FullName;
                    if (!DocumentAccessPolicy.IsAllowed(fullName))
                        return Error("document_not_allowed", "This document is not in MSMCP_ALLOWED_FILES.");
                    // v1 Word write prototype deliberately excludes macro-enabled
                    // and legacy formats until they have their own test fixtures.
                    if (write && !string.Equals(Path.GetExtension(fullName), ".docx",
                        StringComparison.OrdinalIgnoreCase))
                        return Error("unsupported_write_format", "Word editing is limited to saved .docx test files; macro-enabled/legacy formats are not supported.");
                    if (write && ((bool)doc.ReadOnly || (int)doc.ProtectionType != -1))
                        return Error("document_protected", "Word document is read-only or protected.");
                    return operation(ct, doc);
                }
                finally
                {
                    OfficeCom.Release(document);
                    OfficeCom.Release(application);
                }
            }, TimeSpan.FromSeconds(write ? 90 : 20));
        }
        catch (TimeoutException)
        {
            return Error("timeout", "Word did not respond. A COM request may still be active; inspect Word before retrying.");
        }
        catch (OperationCanceledException)
        {
            return Error("cancelled", "The operation expired before applying a change.");
        }
        catch (ArgumentException)
        {
            return Error("invalid_selection", "Invalid document object or parameter.");
        }
        catch (Exception)
        {
            return Error("word_operation_failed", "Word could not complete this operation. Inspect the document manually.");
        }
    }

    internal static bool WriteEnabled() =>
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_WRITES") == "1";

    // Re-validate the exact object after the local Yes/No dialog. A user may
    // have changed, renamed, moved, protected or closed the file meanwhile.
    internal static bool IsWritableTarget(dynamic document, string expectedName, string initialPath)
    {
        if (!WriteEnabled() || !DocumentAccessPolicy.HasAllowlist)
            return false;
        try
        {
            string name = (string)document.Name;
            string path = (string)document.FullName;
            return string.Equals(name, expectedName, StringComparison.Ordinal) &&
                string.Equals(Path.GetFullPath(path), Path.GetFullPath(initialPath),
                    StringComparison.OrdinalIgnoreCase) &&
                string.Equals(Path.GetExtension(path), ".docx",
                    StringComparison.OrdinalIgnoreCase) &&
                DocumentAccessPolicy.IsAllowed(path) &&
                !(bool)document.ReadOnly &&
                (int)document.ProtectionType == -1;
        }
        catch
        {
            return false;
        }
    }

    internal static bool Approve(string action, string target, string before, string after)
    {
        string summary =
            "MSMCP requests permission to modify an OPEN Word document.\n\n" +
            "Action: " + Short(action, 100) + "\n" +
            "Target: " + Short(target, 250) + "\n\n" +
            "Before:\n" + Short(before, 900) + "\n\nAfter:\n" +
            Short(after, 900) + "\n\n" +
            "Only the action described above is requested. Normal edit tools do not auto-save; " +
            "explicit Save/Save As/file operations may write to disk. Confirm this action?";
        return MessageBox.Show(summary, "MSMCP – Approve Word change",
            MessageBoxButtons.YesNo, MessageBoxIcon.Warning,
            MessageBoxDefaultButton.Button2) == DialogResult.Yes;
    }

    internal static string Apply(CancellationToken ct, dynamic document,
        string expectedDocumentName, string originalFullPath,
        string action, string target, string expected, string next,
        Func<string> read, Action write)
    {
        if (expected.Length > 20000 || next.Length > 20000)
            return Error("too_large", "This single operation is limited to 20,000 characters.");
        string before = read();
        if (!string.Equals(before, expected, StringComparison.Ordinal))
            return Error("edit_conflict", "Current Word content/setting differs from expected value.");
        if (before == next)
            return JsonSerializer.Serialize(new { status = "unchanged", saved = false });
        if (!Approve(action, target, before, next))
            return Error("cancelled", "User declined the local Windows confirmation.");
        ct.ThrowIfCancellationRequested();
        if (!IsWritableTarget(document, expectedDocumentName, originalFullPath))
            return Error("scope_changed", "File identity, permission or write opt-in changed during confirmation.");
        if (read() != expected)
            return Error("edit_conflict", "Word changed during confirmation; nothing was written.");
        write();
        string observed = read();
        if (observed != next)
            return Error("verification_failed", "Read-back did not match. Inspect Word; automatic rollback is not guaranteed.");
        return JsonSerializer.Serialize(new { status = "applied", saved = false, verified = true,
            undo = "Use Word's own Undo immediately if necessary. No durable MSMCP rollback record for this tool." });
    }

    internal static string Error(string code, string message) =>
        JsonSerializer.Serialize(new { error = new { code, message } });

    internal static string Short(string? text, int max) =>
        (text ?? "").Length <= max ? text ?? "" : text![..max] + "…";

    internal static string CleanText(string? text, int max = 2000) =>
        Short((text ?? "").TrimEnd('\r', '\a'), max);
}
