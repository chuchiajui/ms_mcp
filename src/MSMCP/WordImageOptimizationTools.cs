using System.ComponentModel;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO.Compression;
using System.Security.Cryptography;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Recompresses existing JPEG media in a new, strictly allowlisted DOCX copy.
/// Never mutates the original Word document. Preserves all XML and non-JPEG
/// parts verbatim. Declines encrypted, signed or excessively large packages.
/// </summary>
[McpServerToolType]
public static class WordImageOptimizationTools
{
    private static bool Enabled() =>
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_WRITES") == "1" &&
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") == "1" &&
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_IMAGE_REENCODE") == "1";

    private static bool AllowedOutput(string? value, out string destination)
    {
        destination = "";
        if (string.IsNullOrWhiteSpace(value) || !Path.IsPathFullyQualified(value) ||
            value.StartsWith(@"\\", StringComparison.Ordinal)) return false;
        try
        {
            destination = Path.GetFullPath(value);
            if (!destination.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                !DocumentAccessPolicy.IsAllowed(destination) || File.Exists(destination))
                return false;
            string? allowlist = Environment.GetEnvironmentVariable("MSMCP_ALLOWED_NEW_FILES");
            string? parent = Path.GetDirectoryName(destination);
            if (string.IsNullOrWhiteSpace(allowlist) || string.IsNullOrWhiteSpace(parent) ||
                !Directory.Exists(parent) ||
                (new DirectoryInfo(parent).Attributes & FileAttributes.ReparsePoint) != 0)
                return false;
            // An out parameter cannot be captured by a lambda (CS1628).
            string approvedDestination = destination;
            return allowlist.Split('|', StringSplitOptions.RemoveEmptyEntries)
                .Select(s => s.Trim()).Any(s => Path.IsPathFullyQualified(s) &&
                    string.Equals(Path.GetFullPath(s), approvedDestination, StringComparison.OrdinalIgnoreCase));
        }
        catch { return false; }
    }

    private static byte[]? ReencodeJpeg(byte[] source, long quality)
    {
        try
        {
            using var input = new MemoryStream(source, writable: false);
            using var image = Image.FromStream(input, useEmbeddedColorManagement: false, validateImageData: true);
            if (image.Width <= 0 || image.Height <= 0 ||
                image.Width > 6000 || image.Height > 6000 ||
                (long)image.Width * image.Height > 20_000_000)
                return null;
            ImageCodecInfo? codec = ImageCodecInfo.GetImageEncoders()
                .FirstOrDefault(c => c.MimeType == "image/jpeg");
            if (codec is null) return null;
            using var output = new MemoryStream();
            using var parameters = new EncoderParameters(1);
            parameters.Param[0] = new EncoderParameter(System.Drawing.Imaging.Encoder.Quality, quality);
            image.Save(output, codec, parameters);
            return output.Length < source.Length ? output.ToArray() : null;
        }
        catch (Exception e) when (e is ArgumentException or OutOfMemoryException
                                  or System.Runtime.InteropServices.ExternalException)
        {
            return null; // retain original JPEG data when decoder cannot read it
        }
    }

    private static string ValidateSource(int documentIndex, string expectedDocumentName)
    {
        return WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (!(bool)d.Saved)
                return WordContext.Error("unsaved_changes",
                    "Save or discard unsaved Word edits before optimizing an on-disk DOCX copy.");
            string path = (string)d.FullName;
            if (!path.EndsWith(".docx", StringComparison.OrdinalIgnoreCase) ||
                path.StartsWith(@"\\", StringComparison.Ordinal))
                return WordContext.Error("invalid_source", "Only a saved, local DOCX can be optimized.");
            return JsonSerializer.Serialize(new { status = "verified", path });
        });
    }

    [McpServerTool, Description(
        "Optimize embedded JPEG media into a NEW approved DOCX, preserving original " +
        "and all other package parts. Explicit file I/O and image opt-ins; no overwrite.")]
    public static string WordOptimizeEmbeddedJpegsToNewDocx(
        int documentIndex, string expectedDocumentName,
        string outputFullPath, int jpegQuality = 72)
    {
        if (!Enabled())
            return WordContext.Error("image_io_disabled",
                "Enable writes, file I/O and MSMCP_ENABLE_IMAGE_REENCODE=1.");
        if (jpegQuality is < 45 or > 90 || !AllowedOutput(outputFullPath, out string target))
            return WordContext.Error("invalid_output",
                "Quality 45–90 and a new exact DOCX path in both output allowlists are required.");
        string current = ValidateSource(documentIndex, expectedDocumentName);
        using var check = JsonDocument.Parse(current);
        if (check.RootElement.TryGetProperty("error", out _)) return current;
        string sourcePath = check.RootElement.GetProperty("path").GetString() ?? "";
        if (string.Equals(sourcePath, target, StringComparison.OrdinalIgnoreCase))
            return WordContext.Error("same_file", "Input and output must be different paths.");

        byte[] originalHash;
        long originalSize;
        try
        {
            var file = new FileInfo(sourcePath);
            if (!file.Exists || file.Length is < 1 or > 50_000_000 ||
                (file.Attributes & FileAttributes.ReparsePoint) != 0)
                return WordContext.Error("invalid_source", "Source must be a non-link DOCX <=50MB.");
            using var stream = new FileStream(sourcePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            originalHash = SHA256.HashData(stream);
            originalSize = file.Length;
        }
        catch (IOException) { return WordContext.Error("source_unavailable", "Cannot read source DOCX."); }

        if (!WordContext.Approve("Recompress existing JPEG pictures to a NEW DOCX",
            sourcePath + " -> " + target,
            "Existing DOCX stays unchanged; JPEG image quality is currently original",
            "Create a new DOCX with JPEG quality " + jpegQuality +
            ". This is lossy, can remove JPEG metadata, and will not process PNG/other images"))
            return WordContext.Error("cancelled", "User declined JPEG optimization.");
        if (!Enabled() || !AllowedOutput(target, out _) ||
            !string.Equals(ValidateSource(documentIndex, expectedDocumentName),
                current, StringComparison.Ordinal))
            return WordContext.Error("scope_changed", "Word source or file permissions changed during approval.");

        bool created = false, completed = false;
        int inspected = 0, optimized = 0;
        long before = 0, after = 0;
        try
        {
            using var input = new FileStream(sourcePath, FileMode.Open,
                FileAccess.Read, FileShare.ReadWrite);
            if (!SHA256.HashData(input).SequenceEqual(originalHash))
                return WordContext.Error("source_changed", "DOCX bytes changed after approval.");
            input.Position = 0;
            using var original = new ZipArchive(input, ZipArchiveMode.Read, leaveOpen: true);
            if (original.Entries.Count is < 1 or > 2500 ||
                original.Entries.Any(e => e.FullName.StartsWith("_xmlsignatures/",
                    StringComparison.OrdinalIgnoreCase)))
                return WordContext.Error("unsupported_package",
                    "Refuse signed/empty/overly complex DOCX packages.");
            long uncompressed = 0;
            foreach (var entry in original.Entries)
            {
                uncompressed += entry.Length;
                if (uncompressed > 120_000_000)
                    return WordContext.Error("package_too_large", "Package exceeds 120MB uncompressed.");
            }
            using (var output = new FileStream(target, FileMode.CreateNew,
                FileAccess.Write, FileShare.None))
            {
                created = true;
                using var next = new ZipArchive(output, ZipArchiveMode.Create, leaveOpen: true);
                foreach (var entry in original.Entries)
                {
                    if (entry.FullName.EndsWith("/", StringComparison.Ordinal))
                    {
                        next.CreateEntry(entry.FullName);
                        continue;
                    }
                    var outEntry = next.CreateEntry(entry.FullName, CompressionLevel.Optimal);
                    outEntry.LastWriteTime = entry.LastWriteTime;
                    using var originalEntry = entry.Open();
                    using var outStream = outEntry.Open();
                    bool jpeg = entry.FullName.StartsWith("word/media/",
                        StringComparison.OrdinalIgnoreCase) &&
                        (entry.FullName.EndsWith(".jpeg", StringComparison.OrdinalIgnoreCase) ||
                         entry.FullName.EndsWith(".jpg", StringComparison.OrdinalIgnoreCase));
                    if (jpeg && entry.Length is > 0 and <= 8_000_000)
                    {
                        inspected++;
                        using var buffer = new MemoryStream();
                        originalEntry.CopyTo(buffer);
                        byte[] originalBytes = buffer.ToArray();
                        byte[]? smaller = ReencodeJpeg(originalBytes, jpegQuality);
                        byte[] selected = smaller ?? originalBytes;
                        outStream.Write(selected);
                        before += originalBytes.LongLength;
                        after += selected.LongLength;
                        if (smaller is not null) optimized++;
                    }
                    else
                    {
                        originalEntry.CopyTo(outStream);
                    }
                }
            }
            using (var verifyInput = new FileStream(sourcePath, FileMode.Open,
                FileAccess.Read, FileShare.ReadWrite))
            {
                if (!SHA256.HashData(verifyInput).SequenceEqual(originalHash))
                    return WordContext.Error("source_changed",
                        "Source DOCX changed during optimization; generated output will be removed.");
            }
            using (var result = ZipFile.OpenRead(target))
            {
                if (result.GetEntry("word/document.xml") is null ||
                    result.GetEntry("[Content_Types].xml") is null)
                    return WordContext.Error("invalid_output_package",
                        "Output is missing mandatory DOCX package parts.");
            }
            completed = true;
            return JsonSerializer.Serialize(new { status = "new_docx_created_unverified",
                sourceDocument = expectedDocumentName, outputFullPath = target,
                sourceBytes = originalSize, outputBytes = new FileInfo(target).Length,
                jpegImagesInspected = inspected, jpegImagesReencoded = optimized,
                jpegPayloadBytesBefore = before, jpegPayloadBytesAfter = after,
                originalModified = false, saved = true,
                note = "Open resulting copy in Word and verify page layout, graphics, signatures and media. PNG and non-JPEG images are unchanged." });
        }
        catch (Exception e) when (e is IOException or InvalidDataException or UnauthorizedAccessException
                                  or NotSupportedException or ArgumentException)
        {
            return WordContext.Error("image_optimization_failed",
                "Could not create valid optimized DOCX; input document remains unchanged.");
        }
        finally
        {
            if (created && !completed) { try { File.Delete(target); } catch { /* user must inspect failed output */ } }
        }
    }
}
