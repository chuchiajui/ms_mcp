using System.ComponentModel;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Server;

namespace MSMCP;

[McpServerToolType]
public static class WordExportEssentialTools
{
    [McpServerTool, Description(
        "Export an allowlisted open Word document to a NEW XPS inside MSMCP_EXPORT_DIRECTORY. " +
        "Requires explicit native consent, no symlink/UNC directories, no destination overwrite. " +
        "Original DOCX is not saved.")]
    public static string WordExportXps(int documentIndex, string expectedDocumentName,
        string outputFileName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            string? root = Environment.GetEnvironmentVariable("MSMCP_EXPORT_DIRECTORY");
            if (string.IsNullOrWhiteSpace(root) || !Path.IsPathFullyQualified(root) ||
                root.StartsWith(@"\\", StringComparison.Ordinal) || !Directory.Exists(root))
                return WordContext.Error("export_directory_required", "Configure an existing local export directory.");
            if (string.IsNullOrWhiteSpace(outputFileName) ||
                !Regex.IsMatch(outputFileName, @"^[A-Za-z0-9][A-Za-z0-9_-]{0,63}\.xps$",
                    RegexOptions.IgnoreCase | RegexOptions.CultureInvariant,
                    TimeSpan.FromMilliseconds(250)))
                return WordContext.Error("invalid_filename", "Output must be a simple .xps file name.");
            string directory = Path.GetFullPath(root);
            if ((new DirectoryInfo(directory).Attributes & FileAttributes.ReparsePoint) != 0)
                return WordContext.Error("reparse_directory", "Symlink export folders are not supported.");
            string destination = Path.Combine(directory, outputFileName);
            if (File.Exists(destination) || Directory.Exists(destination))
                return WordContext.Error("output_conflict", "Destination already exists.");
            string originalPath = (string)d.FullName;
            if (!WordContext.Approve("Export Word document to XPS",
                expectedDocumentName, "No new XPS file", destination))
                return WordContext.Error("cancelled", "User declined export.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) ||
                Environment.GetEnvironmentVariable("MSMCP_EXPORT_DIRECTORY") != root ||
                File.Exists(destination))
                return WordContext.Error("scope_changed", "Document or output directory changed during approval.");
            string temp = Path.Combine(directory,
                ".msmcp-" + Guid.NewGuid().ToString("N") + ".xps");
            try
            {
                // wdExportFormatXPS = 18 (PDF = 17).
                d.ExportAsFixedFormat(temp, 18);
                if (!File.Exists(temp) || new FileInfo(temp).Length == 0)
                    return WordContext.Error("verification_failed", "Word did not write a nonempty XPS.");
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, originalPath))
                    return WordContext.Error("scope_changed", "Word changed during XPS export.");
                File.Move(temp, destination, overwrite: false);
                return JsonSerializer.Serialize(new {
                    status = "exported", outputFileName,
                    bytes = new FileInfo(destination).Length, sourceSavedByMsmcp = false,
                    note = "Review XPS appearance and any tracked changes before sharing." });
            }
            catch (IOException)
            {
                return WordContext.Error("output_conflict",
                    "Could not safely publish the new XPS (possibly existing destination).");
            }
            finally
            {
                try { if (File.Exists(temp)) File.Delete(temp); }
                catch (IOException) { }
            }
        });
}
