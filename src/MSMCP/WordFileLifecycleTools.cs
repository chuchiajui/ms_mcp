using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Explicitly consented Word document lifecycle actions. These are deliberately
/// separate from WordContext (which only accepts already-open, saved files).
/// All operations run on the serialized Office STA; Office is never launched.
/// </summary>
[McpServerToolType]
public static class WordFileLifecycleTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);
    private static bool Enabled() =>
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_WRITES") == "1" &&
        Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") == "1";

    private static bool OrdinaryDocxPath(string? value, out string path)
    {
        path = "";
        if (string.IsNullOrWhiteSpace(value) || !Path.IsPathFullyQualified(value) ||
            value.StartsWith(@"\\", StringComparison.Ordinal))
            return false;
        try
        {
            path = Path.GetFullPath(value);
            if (!string.Equals(Path.GetExtension(path), ".docx", StringComparison.OrdinalIgnoreCase))
                return false;
            string? directory = Path.GetDirectoryName(path);
            if (string.IsNullOrWhiteSpace(directory) || !Directory.Exists(directory))
                return false;
            var info = new DirectoryInfo(directory);
            return (info.Attributes & FileAttributes.ReparsePoint) == 0;
        }
        catch { return false; }
    }

    private static bool AllowedNewPath(string? value, out string path)
    {
        if (!OrdinaryDocxPath(value, out path) || !DocumentAccessPolicy.IsAllowed(path))
            return false;
        string? configured = Environment.GetEnvironmentVariable("MSMCP_ALLOWED_NEW_FILES");
        if (string.IsNullOrWhiteSpace(configured)) return false;
        string normalized = path;
        return configured.Split('|', StringSplitOptions.RemoveEmptyEntries)
            .Select(x => x.Trim())
            .Any(x => OrdinaryDocxPath(x, out string permitted) &&
                string.Equals(permitted, normalized, StringComparison.OrdinalIgnoreCase));
    }

    private static bool AllowedExistingPath(string? value, out string path)
    {
        if (!OrdinaryDocxPath(value, out path) || !DocumentAccessPolicy.IsAllowed(path) ||
            !File.Exists(path))
            return false;
        try
        {
            var info = new FileInfo(path);
            return info.Length is > 0 and <= 50_000_000 &&
                (info.Attributes & FileAttributes.ReparsePoint) == 0;
        }
        catch { return false; }
    }

    private static bool AlreadyOpen(dynamic documents, string path)
    {
        int count = (int)documents.Count;
        for (int i = 1; i <= count; i++)
        {
            object? item = null;
            try
            {
                item = documents.Item(i);
                if (string.Equals((string)((dynamic)item).FullName, path,
                    StringComparison.OrdinalIgnoreCase)) return true;
            }
            finally { OfficeCom.Release(item); }
        }
        return false;
    }

    [McpServerTool, Description(
        "Open an existing exactly allowlisted local DOCX in an already-running Word instance. " +
        "Requires MSMCP_ENABLE_WRITES=1 and MSMCP_ENABLE_FILE_IO=1, native approval. " +
        "Does not open cloud/network/macro documents, launch Word or save anything.")]
    public static string WordOpenDocument(string fullPath) =>
        Run((ct, app) =>
        {
            if (!AllowedExistingPath(fullPath, out string path))
                return WordContext.Error("document_not_allowed",
                    "Only an existing local .docx in MSMCP_ALLOWED_FILES can be opened.");
            object? docs = null, opened = null;
            try
            {
                docs = app.Documents;
                dynamic collection = docs;
                if (AlreadyOpen(collection, path))
                    return WordContext.Error("already_open", "Document is already open in Word.");
                var info = new FileInfo(path);
                long bytes = info.Length;
                DateTime written = info.LastWriteTimeUtc;
                if (!WordContext.Approve("Open Word DOCX", path, "Not opened by MSMCP",
                    "Open the file for editing in the existing Word application"))
                    return WordContext.Error("cancelled", "Local user declined opening the file.");
                ct.ThrowIfCancellationRequested();
                if (!Enabled() || !AllowedExistingPath(path, out _) ||
                    AlreadyOpen(collection, path) ||
                    new FileInfo(path).Length != bytes ||
                    File.GetLastWriteTimeUtc(path) != written)
                    return WordContext.Error("scope_changed", "File or authorization changed during consent.");
                opened = collection.Open(FileName: path, ConfirmConversions: false,
                    ReadOnly: false, AddToRecentFiles: false);
                dynamic doc = opened;
                return Json(new { status = "applied",
                    name = (string)doc.Name, path = (string)doc.FullName,
                    readOnly = (bool)doc.ReadOnly,
                    note = "Call OfficeListDocuments again to obtain a fresh document index." });
            }
            finally { OfficeCom.Release(opened); OfficeCom.Release(docs); }
        });

    [McpServerTool, Description(
        "Create a NEW local DOCX with optional plain text, without overwriting an existing file. " +
        "Target must appear in BOTH MSMCP_ALLOWED_FILES and MSMCP_ALLOWED_NEW_FILES. " +
        "Requires two file/write opt-ins and native approval; uses temporary save, no-overwrite move " +
        "and reopens in already-running Word. Do not use for confidential data until accepted.")]
    public static string WordCreateDocument(string fullPath, string initialText = "") =>
        Run((ct, app) =>
        {
            if (initialText is null || initialText.Length > 10000 ||
                initialText.IndexOfAny(new[] { '\0', '\a', '\f' }) >= 0)
                return WordContext.Error("invalid_text",
                    "Initial text must be plain text of at most 10,000 characters.");
            if (!AllowedNewPath(fullPath, out string path) || File.Exists(path) ||
                Directory.Exists(path))
                return WordContext.Error("new_path_not_allowed",
                    "Target must be a new .docx explicitly allowlisted for creation; refusing overwrite.");
            object? docs = null, created = null, content = null, reopened = null;
            bool createdOpen = false;
            string temporary = Path.Combine(Path.GetDirectoryName(path)!,
                ".msmcp-" + Guid.NewGuid().ToString("N") + ".docx");
            bool published = false;
            try
            {
                docs = app.Documents;
                dynamic collection = docs;
                if (AlreadyOpen(collection, path))
                    return WordContext.Error("already_open", "The target document is already open.");
                if (!WordContext.Approve("Create new Word DOCX", path,
                    "No file exists", "Create a new .docx with " + initialText.Length +
                    " initial text characters; the new file will be saved on disk"))
                    return WordContext.Error("cancelled", "Local user declined document creation.");
                ct.ThrowIfCancellationRequested();
                if (!Enabled() || !AllowedNewPath(path, out _) ||
                    File.Exists(path) || Directory.Exists(path) || AlreadyOpen(collection, path))
                    return WordContext.Error("scope_changed",
                        "Creation target or permission changed during confirmation.");
                created = collection.Add();
                createdOpen = true;
                dynamic doc = created;
                if (initialText.Length > 0)
                {
                    content = doc.Content;
                    ((dynamic)content).Text = initialText.Replace("\r\n", "\r").Replace("\n", "\r");
                }
                doc.SaveAs2(FileName: temporary, FileFormat: 16, AddToRecentFiles: false);
                doc.Close(SaveChanges: 0);
                createdOpen = false;
                OfficeCom.Release(created);
                created = null;
                // File.Move without overwrite prevents replacing another document.
                File.Move(temporary, path, overwrite: false);
                published = true;
                reopened = collection.Open(FileName: path, ConfirmConversions: false,
                    ReadOnly: false, AddToRecentFiles: false);
                dynamic result = reopened;
                return Json(new { status = "applied",
                    name = (string)result.Name, path = (string)result.FullName,
                    saved = (bool)result.Saved,
                    note = "New file created; list documents again for its current index." });
            }
            catch
            {
                if (published)
                    return Json(new { status = "partial_failure", fileCreated = true,
                        path, note = "DOCX exists on disk but may not have reopened. Inspect Word." });
                return WordContext.Error("create_failed",
                    "Word could not create this DOCX; inspect the temporary directory.");
            }
            finally
            {
                if (createdOpen && created is not null)
                {
                    try { ((dynamic)created).Close(SaveChanges: 0); } catch { }
                }
                if (File.Exists(temporary))
                {
                    try { File.Delete(temporary); } catch { }
                }
                OfficeCom.Release(content);
                OfficeCom.Release(reopened);
                OfficeCom.Release(created);
                OfficeCom.Release(docs);
            }
        });

    [McpServerTool, Description(
        "Close an already-open, saved, allowlisted DOCX WITHOUT saving or discarding " +
        "unsaved edits. Requires the document to have no pending changes and native approval.")]
    public static string WordCloseSavedDocument(int documentIndex, string expectedDocumentName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (!(bool)doc.Saved)
                return WordContext.Error("unsaved_changes",
                    "Save or discard changes manually in Word before closing.");
            string path = (string)doc.FullName;
            if (!WordContext.Approve("Close saved Word document", path,
                "Saved document is open", "Close without modifying its disk contents"))
                return WordContext.Error("cancelled", "User declined closing.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(doc, expectedDocumentName, path) ||
                !(bool)doc.Saved)
                return WordContext.Error("scope_changed",
                    "Document changed or is no longer saved.");
            doc.Close(SaveChanges: 0);
            return Json(new { status = "invoked", saved = true,
                note = "Close was invoked. List documents to verify." });
        });

    [McpServerTool, Description(
        "Make a no-overwrite copy of an already-saved, allowlisted DOCX to a new " +
        "explicitly allowlisted target path. Only copies saved disk bytes, NOT unsaved " +
        "Word changes. Requires MSMCP_ENABLE_FILE_IO=1 and native approval.")]
    public static string WordCopySavedDocument(int documentIndex, string expectedDocumentName,
        string newPath) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1")
                return WordContext.Error("file_io_disabled",
                    "Set MSMCP_ENABLE_FILE_IO=1 to create a new file.");
            if (!(bool)doc.Saved || !AllowedExistingPath((string)doc.FullName, out string source) ||
                !AllowedNewPath(newPath, out string destination) || File.Exists(destination) ||
                Directory.Exists(destination) ||
                string.Equals(source, destination, StringComparison.OrdinalIgnoreCase))
                return WordContext.Error("invalid_copy",
                    "Source must be saved; target must be an unused allowlisted new DOCX path.");
            var old = new FileInfo(source);
            long size = old.Length;
            DateTime modified = old.LastWriteTimeUtc;
            if (!WordContext.Approve("Copy saved Word document", source,
                source + " (" + size + " bytes)",
                "Create new copy: " + destination + " (no overwrite)"))
                return WordContext.Error("cancelled", "User declined copy.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(doc, expectedDocumentName, source) ||
                Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1" ||
                !(bool)doc.Saved || !AllowedNewPath(destination, out _) ||
                File.Exists(destination) || Directory.Exists(destination) ||
                new FileInfo(source).Length != size ||
                File.GetLastWriteTimeUtc(source) != modified)
                return WordContext.Error("scope_changed", "File or permission changed.");
            File.Copy(source, destination, overwrite: false);
            return Json(new { status = File.Exists(destination) &&
                new FileInfo(destination).Length == size ? "applied" : "verification_failed",
                source, destination, saved = true,
                note = "The new copy is not automatically opened." });
        });

    [McpServerTool, Description(
        "Save an already-open DOCX (including its unsaved edits) AS a new, explicitly " +
        "allowlisted .docx without overwriting any file. Word is redirected to the new " +
        "document path. Requires native approval, both file/write opt-ins and new-target " +
        "allowlists. If the publication/reopen step fails, inspect Word and temp files.")]
    public static string WordSaveAsNewDocx(int documentIndex, string expectedDocumentName,
        bool expectedSaved, string newPath) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, doc) =>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1")
                return WordContext.Error("file_io_disabled",
                    "Save As requires MSMCP_ENABLE_FILE_IO=1.");
            string originalPath = (string)doc.FullName;
            if (!AllowedNewPath(newPath, out string destination) ||
                File.Exists(destination) || Directory.Exists(destination) ||
                string.Equals(originalPath, destination, StringComparison.OrdinalIgnoreCase) ||
                (bool)doc.Saved != expectedSaved)
                return WordContext.Error("invalid_saveas",
                    "Use an unused, exactly allowlisted new DOCX path and correct prior Saved state.");
            string temporary = Path.Combine(Path.GetDirectoryName(destination)!,
                ".msmcp-saveas-" + Guid.NewGuid().ToString("N") + ".docx");
            bool Matches()
            {
                try
                {
                    return WordContext.IsWritableTarget(doc, expectedDocumentName, originalPath) &&
                        Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") == "1" &&
                        AllowedNewPath(destination, out _) &&
                        !File.Exists(destination) && !Directory.Exists(destination) &&
                        (bool)doc.Saved == expectedSaved &&
                        string.Equals((string)doc.FullName, originalPath,
                            StringComparison.OrdinalIgnoreCase);
                }
                catch { return false; }
            }
            if (!Matches())
                return WordContext.Error("edit_conflict", "Document or output permission changed.");
            if (!WordContext.Approve("Save Word document AS new DOCX",
                originalPath, "Current Word document: " +
                    (expectedSaved ? "saved" : "has unsaved edits"),
                "Write new file: " + destination +
                    "; keep original disk file unchanged; reopen new file"))
                return WordContext.Error("cancelled", "User declined Save As.");
            ct.ThrowIfCancellationRequested();
            if (!Matches())
                return WordContext.Error("scope_changed",
                    "Source, Saved state or destination changed during approval.");

            object? app = null, docs = null, reopened = null;
            bool published = false;
            try
            {
                app = doc.Application;
                docs = ((dynamic)app).Documents;
                doc.SaveAs2(FileName: temporary, FileFormat: 16,
                    AddToRecentFiles: false);
                doc.Close(SaveChanges: 0);
                File.Move(temporary, destination, overwrite: false);
                published = true;
                reopened = ((dynamic)docs).Open(FileName: destination,
                    ConfirmConversions: false, ReadOnly: false,
                    AddToRecentFiles: false);
                return Json(new {
                    status = "applied", saved = (bool)((dynamic)reopened).Saved,
                    originalPath, newPath = (string)((dynamic)reopened).FullName,
                    note = "Original disk file was not overwritten; list Word documents for a new index."
                });
            }
            catch
            {
                return Json(new {
                    status = "partial_failure", originalPath,
                    requestedDestination = destination,
                    outputPublished = published,
                    possibleTemporaryFile = File.Exists(temporary) ? temporary : (string?)null,
                    saved = published,
                    note = "Word may have changed the active document identity. Inspect Word and disk files before retrying."
                });
            }
            finally
            {
                // Never remove a failed temp file: it may contain the only
                // copy of unsaved edits if Word SaveAs2 completed before failure.
                OfficeCom.Release(reopened);
                OfficeCom.Release(docs);
                OfficeCom.Release(app);
            }
        });

    private static string Run(Func<CancellationToken, dynamic, string> op)
    {
        if (!Enabled())
            return WordContext.Error("file_io_disabled",
                "Set BOTH MSMCP_ENABLE_WRITES=1 and MSMCP_ENABLE_FILE_IO=1 for document lifecycle changes.");
        try
        {
            return OfficeCom.RunInSta(ct =>
            {
                object? application = OfficeCom.Attach("Word.Application");
                if (application is null)
                    return WordContext.Error("not_running",
                        "Open desktop Word manually before calling this tool.");
                try { return op(ct, (object)application); }
                finally { OfficeCom.Release(application); }
            }, TimeSpan.FromSeconds(120));
        }
        catch (TimeoutException)
        {
            return WordContext.Error("timeout",
                "Office may still be processing a file operation. Inspect Word before retrying.");
        }
        catch (OperationCanceledException)
        {
            return WordContext.Error("cancelled", "Operation expired before modification.");
        }
        catch (Exception)
        {
            return WordContext.Error("file_operation_failed",
                "Word could not finish the file operation; inspect Word and the target path.");
        }
    }
}
