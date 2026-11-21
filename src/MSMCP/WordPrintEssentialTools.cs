using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Print actions never write document files. Physical printing is separately
/// opt-in and always checks the printer name after local confirmation.
/// </summary>
[McpServerToolType]
public static class WordPrintEssentialTools
{
    [McpServerTool, Description(
        "Enter Microsoft Word's native print preview for an allowlisted document. " +
        "Requires local approval and checks Word's active file identity; does not print.")]
    public static string WordShowPrintPreview(int documentIndex, string expectedDocumentName) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            string path = (string)d.FullName;
            if (!WordContext.Approve("Show Word print preview", path,
                "Word document is open", "Switch the Word UI to print preview (no pages printed)"))
                return WordContext.Error("cancelled", "User declined print preview.");
            ct.ThrowIfCancellationRequested();
            if (!WordContext.IsWritableTarget(d, expectedDocumentName, path))
                return WordContext.Error("scope_changed", "Document permission or identity changed.");
            d.PrintPreview();
            return JsonSerializer.Serialize(new { status = "invoked",
                printed = false, saved = false,
                note = "Preview is shown in Word; MSMCP does not inspect the rendered pages." });
        });

    [McpServerTool, Description(
        "Print ONE copy of the complete Word document to the existing active printer. " +
        "Requires MSMCP_ENABLE_PRINTING=1, MSMCP_ENABLE_WRITES=1, exact active printer " +
        "name and local Yes/No approval. No background print or print-to-file.")]
    public static string WordPrintOneCopy(int documentIndex, string expectedDocumentName,
        string expectedPrinterName, bool expectedSaved) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_PRINTING") != "1")
                return WordContext.Error("printing_disabled",
                    "Printing requires a separate MSMCP_ENABLE_PRINTING=1 opt-in.");
            if (string.IsNullOrWhiteSpace(expectedPrinterName) || expectedPrinterName.Length > 200)
                return WordContext.Error("invalid_printer", "Supply the exact current Word active printer name.");
            object? app = null;
            try
            {
                app = d.Application;
                dynamic word = app;
                bool Matches() =>
                    string.Equals((string)word.ActivePrinter, expectedPrinterName,
                        StringComparison.Ordinal) &&
                    (bool)d.Saved == expectedSaved;
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Active printer or saved state does not match expected values.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("PRINT 1 physical copy of Word document",
                    path + " → " + expectedPrinterName,
                    "No new print job",
                    "Submit exactly one copy of the complete document to the printer; cannot be undone"))
                    return WordContext.Error("cancelled", "Local user declined printing.");
                ct.ThrowIfCancellationRequested();
                if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_PRINTING") != "1" ||
                    !WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches())
                    return WordContext.Error("scope_changed",
                        "Printer, document state or printing permission changed during approval.");
                d.PrintOut(Background: false, Copies: 1, PrintToFile: false);
                return JsonSerializer.Serialize(new {
                    status = "submitted_unverified", copies = 1,
                    printer = expectedPrinterName, saved = expectedSaved,
                    note = "PrintOut returned without an exception. Physical print/spooler completion cannot be verified by MSMCP."
                });
            }
            finally { OfficeCom.Release(app); }
        });
}
