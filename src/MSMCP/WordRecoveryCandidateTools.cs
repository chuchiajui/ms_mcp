using System.ComponentModel;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Explicit, narrow AutoRecover candidate workflows. No automatic recovery
/// directory scanning, hidden file deletion or overwrites. Actual conversion
/// of an ASD/WBK remains Word's responsibility in the interactive desktop.
/// </summary>
[McpServerToolType]
public static class WordRecoveryCandidateTools
{
    private static bool Enabled() =>
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_WRITES") == "1" &&
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") == "1" &&
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_RECOVERY_IO") == "1";

    private static bool RecoveryPath(string? value, bool isDestination, out string path)
    {
        path = "";
        if (string.IsNullOrWhiteSpace(value) || !Path.IsPathFullyQualified(value) ||
            value.StartsWith(@"\\", StringComparison.Ordinal)) return false;
        try
        {
            path = Path.GetFullPath(value);
            string ext = Path.GetExtension(path);
            if (!ext.Equals(".asd", StringComparison.OrdinalIgnoreCase) &&
                !ext.Equals(".wbk", StringComparison.OrdinalIgnoreCase) &&
                !ext.Equals(".docx", StringComparison.OrdinalIgnoreCase)) return false;
            string? allowed = Environment.GetEnvironmentVariable(
                isDestination ? "MSMCP_ALLOWED_NEW_FILES" : "MSMCP_ALLOWED_RECOVERY_FILES");
            if (string.IsNullOrWhiteSpace(allowed) || !DocumentAccessPolicy.IsAllowed(path))
                return false;
            // An out parameter cannot be captured by a lambda (CS1628).
            string approvedCandidate = path;
            bool present = allowed.Split('|', StringSplitOptions.RemoveEmptyEntries)
                .Select(v => v.Trim()).Any(v => Path.IsPathFullyQualified(v) &&
                    string.Equals(Path.GetFullPath(v), approvedCandidate, StringComparison.OrdinalIgnoreCase));
            if (!present) return false;
            string? parent = Path.GetDirectoryName(path);
            if (string.IsNullOrWhiteSpace(parent) || !Directory.Exists(parent) ||
                (new DirectoryInfo(parent).Attributes & FileAttributes.ReparsePoint) != 0)
                return false;
            if (isDestination) return !File.Exists(path);
            var file = new FileInfo(path);
            return file.Exists && file.Length is > 0 and <= 50_000_000 &&
                (file.Attributes & FileAttributes.ReparsePoint) == 0;
        }
        catch { return false; }
    }

    [McpServerTool, Description(
        "Preserve one explicitly allowlisted Word ASD/WBK recovery candidate to a new " +
        "non-overwriting file, with consent and SHA-256 verification.")]
    public static string WordPreserveAutoRecoverCandidate(string recoveryFullPath,
        string destinationFullPath)
    {
        if (!Enabled())
            return WordContext.Error("recovery_disabled",
                "Enable writes, file I/O and MSMCP_ENABLE_RECOVERY_IO=1.");
        if (!RecoveryPath(recoveryFullPath, false, out string original) ||
            !RecoveryPath(destinationFullPath, true, out string target) ||
            string.Equals(original, target, StringComparison.OrdinalIgnoreCase) ||
            !string.Equals(Path.GetExtension(original), Path.GetExtension(target),
                StringComparison.OrdinalIgnoreCase))
            return WordContext.Error("recovery_path_denied",
                "Recovery file must be explicitly allowlisted and output must be a new same-type approved file.");
        byte[] digest;
        long length;
        try
        {
            using var input = new FileStream(original, FileMode.Open,
                FileAccess.Read, FileShare.Read);
            digest = SHA256.HashData(input);
            length = input.Length;
        }
        catch (IOException) { return WordContext.Error("recovery_unavailable", "Cannot safely read recovery candidate."); }

        if (!WordContext.Approve("Preserve a Word AutoRecover candidate file",
            original + " -> " + target, "Recovery candidate is not modified",
            "Copy bytes into a new recovery file; no automatic conversion, deletion, Save or overwrite"))
            return WordContext.Error("cancelled", "Recovery copy declined.");
        if (!Enabled() || !RecoveryPath(original, false, out _) ||
            !RecoveryPath(target, true, out _))
            return WordContext.Error("scope_changed", "Recovery permission, source or destination changed.");
        bool created = false, completed = false;
        try
        {
            using (var source = new FileStream(original, FileMode.Open,
                FileAccess.Read, FileShare.Read))
            {
                if (!SHA256.HashData(source).SequenceEqual(digest) || source.Length != length)
                    return WordContext.Error("source_changed", "Candidate bytes changed during confirmation.");
                source.Position = 0;
                using (var output = new FileStream(target, FileMode.CreateNew,
                    FileAccess.Write, FileShare.None))
                {
                    created = true;
                    source.CopyTo(output);
                    output.Flush(flushToDisk: true);
                }
            }
            using (var copied = new FileStream(target, FileMode.Open,
                FileAccess.Read, FileShare.Read))
            {
                if (copied.Length != length || !SHA256.HashData(copied).SequenceEqual(digest))
                    return WordContext.Error("verification_failed",
                        "Recovery copy mismatch; failed destination will be removed.");
            }
            completed = true;
            return JsonSerializer.Serialize(new {
                status = "preserved_raw_candidate", original = original, copy = target,
                bytes = length, sha256 = Convert.ToHexString(digest),
                note = "Raw ASD/WBK/DOCX recovery candidate preserved. Open the COPY in Word to see whether the content can be recovered. No document repair is claimed."
            });
        }
        catch (Exception e) when (e is IOException or UnauthorizedAccessException or ArgumentException)
        {
            return WordContext.Error("recovery_copy_failed", "Could not preserve candidate; source untouched.");
        }
        finally
        {
            if (created && !completed) { try { File.Delete(target); } catch { /* inspect failed output manually */ } }
        }
    }

    [McpServerTool, Description(
        "Ask already-running desktop Word to open an exactly allowlisted ASD/WBK " +
        "candidate read-only after local approval; never saves or overwrites.")]
    public static string WordOpenApprovedRecoveryCandidate(string recoveryFullPath)
    {
        if (!Enabled())
            return WordContext.Error("recovery_disabled",
                "Enable writes, file I/O and MSMCP_ENABLE_RECOVERY_IO=1.");
        if (!RecoveryPath(recoveryFullPath, false, out string path))
            return WordContext.Error("recovery_path_denied",
                "An exact local recovery candidate must be permitted in both allowed file lists.");
        try
        {
            return OfficeCom.RunInSta(ct =>
            {
                object? app = OfficeCom.Attach("Word.Application");
                if (app is null)
                    return WordContext.Error("not_running", "Start Microsoft Word manually first.");
                object? docs = null, recovered = null;
                try
                {
                    docs = ((dynamic)app).Documents;
                    if (!RecoveryPath(path, false, out _))
                        return WordContext.Error("scope_changed", "Recovery file changed.");
                    long size = new FileInfo(path).Length;
                    DateTime timestamp = File.GetLastWriteTimeUtc(path);
                    if (!WordContext.Approve("Open local Word recovery candidate READ-ONLY",
                        path, "Recovered file is not open",
                        "Ask Word to open this file read-only; results may be damaged or require manual conversion"))
                        return WordContext.Error("cancelled", "Recovery opening declined.");
                    ct.ThrowIfCancellationRequested();
                    if (!Enabled() || !RecoveryPath(path, false, out _) ||
                        new FileInfo(path).Length != size || File.GetLastWriteTimeUtc(path) != timestamp)
                        return WordContext.Error("scope_changed", "Candidate was replaced during approval.");
                    recovered = ((dynamic)docs).Open(FileName: path,
                        ReadOnly: true, ConfirmConversions: false, AddToRecentFiles: false);
                    dynamic d = recovered;
                    return JsonSerializer.Serialize(new {
                        status = "opened_read_only_needs_inspection",
                        name = WordContext.Short(Convert.ToString(d.Name), 160),
                        path = path, readOnly = (bool)d.ReadOnly,
                        note = "Check whether Word recovered content. If usable, explicitly Save As a NEW approved DOCX; never overwrite the recovery candidate."
                    });
                }
                finally
                {
                    OfficeCom.Release(recovered);
                    OfficeCom.Release(docs);
                    OfficeCom.Release(app);
                }
            }, TimeSpan.FromSeconds(120));
        }
        catch (Exception)
        {
            return WordContext.Error("recovery_open_failed",
                "Word could not open this candidate or is still displaying a conversion dialog. Inspect Word manually.");
        }
    }
}
