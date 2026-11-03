using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Native Word gaps: exact document scopes, no implicit save; UI hand-offs are not verified edits.</summary>
[McpServerToolType]
public static class WordCompletionNativeTools
{
    private static string Json(object value) => JsonSerializer.Serialize(value);

    [McpServerTool, Description("Inspect Word AutoRecover settings, without enumerating or opening recovery files.")]
    public static string WordInspectAutoRecoverConfiguration(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            object? options = null;
            try
            {
                options = d.Application.Options;
                dynamic o = options;
                string path = Convert.ToString(o.DefaultFilePath(5)) ?? "";
                int interval = (int)o.SaveInterval;
                return Json(new { enabled = interval > 0, intervalMinutes = interval,
                    recoveryPathConfigured = !string.IsNullOrWhiteSpace(path),
                    recoveryPath = Environment.GetEnvironmentVariable("MSMCP_ENABLE_RECOVERY_PATH_DISCLOSURE") == "1"
                        ? path : null, status = "settings_only",
                    note = "No recovery files accessed. Recover via File > Info > Manage Document in desktop Word." });
            }
            finally { OfficeCom.Release(options); }
        });

    [McpServerTool, Description("Check bounded text using Word CheckGrammar; Boolean only, no Editor suggestions.")]
    public static string WordCheckGrammarText(int documentIndex, string expectedDocumentName, string text) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (string.IsNullOrWhiteSpace(text) || text.Length > 1200 ||
                text.IndexOfAny(new[] { '\r', '\a', '\0' }) >= 0)
                return WordContext.Error("invalid_text", "Use 1–1200 characters without control marks.");
            object? app = null;
            try {
                app = d.Application;
                return Json(new { grammarPassed = (bool)((dynamic)app).CheckGrammar(text),
                    suggestionsAvailableViaThisTool = false,
                    note = "Word COM has a Boolean grammar check, not the Microsoft Editor suggestion list." });
            }
            finally { OfficeCom.Release(app); }
        });

    [McpServerTool, Description("Inspect bounded signer and certificate validation metadata of an allowlisted DOCX.")]
    public static string WordInspectDigitalSignatures(int documentIndex, string expectedDocumentName,
        int startIndex = 1, int maxItems = 10) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startIndex is < 1 or > 1000 || maxItems is < 1 or > 20)
                return WordContext.Error("invalid_page", "startIndex 1–1000; maxItems 1–20.");
            object? signatures = null;
            try {
                signatures = d.Signatures;
                dynamic all = signatures;
                int count = (int)all.Count;
                var items = new List<object>();
                for (int i = startIndex; i <= Math.Min(count, startIndex + maxItems - 1); i++) {
                    object? signature = null;
                    try {
                        signature = all.Item(i);
                        dynamic s = signature;
                        items.Add(new { index = i,
                            signer = WordContext.Short(Convert.ToString(s.Signer), 120),
                            issuer = WordContext.Short(Convert.ToString(s.Issuer), 120),
                            isValid = (bool)s.IsValid,
                            expired = (bool)s.IsCertificateExpired,
                            revoked = (bool)s.IsCertificateRevoked });
                    }
                    finally { OfficeCom.Release(signature); }
                }
                return Json(new { total = count, signatures = items,
                    note = "Certificate names may be personal. Word validity does not replace chain-of-trust validation." });
            }
            finally { OfficeCom.Release(signatures); }
        });

    [McpServerTool, Description("Native Word certificate picker and explicit signature commit; separate signature and disk opt-ins.")]
    public static string WordSignWithCertificatePicker(int documentIndex, string expectedDocumentName,
        int expectedSignatureCount) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (expectedSignatureCount is < 0 or > 100 ||
                Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1" ||
                Environment.GetEnvironmentVariable("MSMCP_ENABLE_SIGNATURE_IO") != "1")
                return WordContext.Error("signature_io_disabled",
                    "Enable MSMCP_ENABLE_FILE_IO=1 and MSMCP_ENABLE_SIGNATURE_IO=1, supply exact prior count.");
            object? signatures = null, signature = null;
            try {
                string originalPath = (string)d.FullName;
                signatures = d.Signatures;
                dynamic all = signatures;
                bool Matches() => WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) &&
                    (bool)d.Saved && File.Exists(originalPath) &&
                    (int)all.Count == expectedSignatureCount;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Signatures or saved file identity changed.");
                if (!WordContext.Approve("SIGN and COMMIT cryptographic signature to existing DOCX",
                    originalPath, "Saved DOCX with " + expectedSignatureCount + " signatures",
                    "Choose a certificate, then write a digital signature to this file; cannot be automatically undone"))
                    return WordContext.Error("cancelled", "User declined digital signing.");
                ct.ThrowIfCancellationRequested();
                if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_SIGNATURE_IO") != "1" ||
                    Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1" || !Matches())
                    return WordContext.Error("scope_changed", "Signing state or opt-in changed during consent.");
                try {
                    // Word displays the certificate chooser; this must not select a certificate for the user.
                    signature = all.Add();
                    if (signature is null)
                        return WordContext.Error("cancelled", "No certificate selected.");
                    dynamic s = signature;
                    if (!(bool)s.IsValid || (bool)s.IsCertificateExpired || (bool)s.IsCertificateRevoked) {
                        try { s.Delete(); } catch { /* Manual inspection is required. */ }
                        return WordContext.Error("invalid_certificate", "Certificate invalid, expired or revoked.");
                    }
                    if (!string.Equals(originalPath, (string)d.FullName, StringComparison.OrdinalIgnoreCase) ||
                        !DocumentAccessPolicy.IsAllowed((string)d.FullName) ||
                        Environment.GetEnvironmentVariable("MSMCP_ENABLE_SIGNATURE_IO") != "1" ||
                        Environment.GetEnvironmentVariable("MSMCP_ENABLE_FILE_IO") != "1")
                        return WordContext.Error("scope_changed", "Document or signing opt-in changed in chooser.");
                    ct.ThrowIfCancellationRequested();
                    all.Commit();
                    return Json(new { status = (int)all.Count > expectedSignatureCount
                            ? "committed_needs_word_verification" : "commit_unverified",
                        savedToDisk = true, note = "Verify signed file and certificate trust in Word. No automatic rollback." });
                }
                catch {
                    return WordContext.Error("partial_failure",
                        "Signing may have modified the file or pending signature list. Inspect Word before retrying.");
                }
            }
            finally { OfficeCom.Release(signature); OfficeCom.Release(signatures); }
        });

    [McpServerTool, Description("Open Word's native compress-pictures UI for an exact inline picture; user completes the dialog.")]
    public static string WordOpenPictureCompressionDialog(int documentIndex, string expectedDocumentName,
        int pictureIndex, int expectedStart, int expectedEnd) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_NATIVE_UI") != "1")
                return WordContext.Error("native_ui_disabled", "Enable MSMCP_ENABLE_NATIVE_UI=1 locally.");
            if (pictureIndex is < 1 or > 10000 || expectedStart < 0 || expectedEnd <= expectedStart ||
                pictureIndex > (int)d.InlineShapes.Count)
                return WordContext.Error("invalid_picture", "Supply valid picture index/range.");
            object? picture = null, range = null, app = null, bars = null;
            try {
                picture = d.InlineShapes.Item(pictureIndex);
                dynamic image = picture;
                range = image.Range;
                dynamic r = range;
                bool Matches() => (int)image.Type == 3 && (int)r.Start == expectedStart &&
                    (int)r.End == expectedEnd;
                if (!Matches())
                    return WordContext.Error("edit_conflict", "Expected embedded picture is not at this range.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Open native Compress Pictures dialog",
                    expectedDocumentName + " image #" + pictureIndex,
                    "Existing inline picture", "Word dialog can discard image data; user must choose settings"))
                    return WordContext.Error("cancelled", "User declined native image dialog.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, expectedDocumentName, path) || !Matches() ||
                    Environment.GetEnvironmentVariable("MSMCP_ENABLE_NATIVE_UI") != "1")
                    return WordContext.Error("scope_changed", "Picture, document or UI opt-in changed.");
                d.Activate();
                r.Select();
                app = d.Application;
                bars = ((dynamic)app).CommandBars;
                ((dynamic)bars).ExecuteMso("PicturesCompress");
                return Json(new { status = "ui_invoked_not_verified", saved = false,
                    note = "User must select compression options in Word. This is not programmatic compression." });
            }
            finally {
                OfficeCom.Release(bars); OfficeCom.Release(app);
                OfficeCom.Release(range); OfficeCom.Release(picture);
            }
        });

    [McpServerTool, Description("Open built-in Word Accessibility Checker UI; no machine-readable checker results.")]
    public static string WordOpenAccessibilityChecker(int documentIndex, string expectedDocumentName) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_NATIVE_UI") != "1")
                return WordContext.Error("native_ui_disabled", "Enable MSMCP_ENABLE_NATIVE_UI=1 locally.");
            object? app = null, bars = null;
            try {
                d.Activate();
                app = d.Application;
                bars = ((dynamic)app).CommandBars;
                ((dynamic)bars).ExecuteMso("AccessibilityChecker");
                return Json(new { status = "ui_invoked_not_verified",
                    note = "Review Accessibility Checker in Word. COM returns no complete accessibility issue list." });
            }
            finally { OfficeCom.Release(bars); OfficeCom.Release(app); }
        });

    [McpServerTool, Description("Read Word outline headings and bookmark count used by assistive-technology navigation.")]
    public static string WordInspectScreenReaderNavigation(int documentIndex, string expectedDocumentName,
        int startParagraph = 1, int maxParagraphs = 200) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (startParagraph is < 1 or > 100000 || maxParagraphs is < 1 or > 300)
                return WordContext.Error("invalid_page", "startParagraph 1–100000; maxParagraphs 1–300.");
            object? paragraphs = null, bookmarks = null;
            try {
                paragraphs = d.Paragraphs;
                bookmarks = d.Bookmarks;
                dynamic all = paragraphs;
                int count = (int)all.Count;
                var headings = new List<object>();
                var gaps = new List<int>();
                int? lastLevel = null;
                for (int i = startParagraph; i <= Math.Min(count, startParagraph + maxParagraphs - 1); i++) {
                    object? p = null, range = null;
                    try {
                        p = all.Item(i);
                        dynamic para = p;
                        int level = (int)para.OutlineLevel;
                        if (level is < 1 or > 9) continue;
                        range = para.Range;
                        dynamic r = range;
                        if (lastLevel.HasValue && level > lastLevel.Value + 1) gaps.Add(i);
                        headings.Add(new { paragraphIndex = i, level, start = (int)r.Start,
                            text = WordContext.CleanText((string)r.Text, 150) });
                        lastLevel = level;
                    }
                    finally { OfficeCom.Release(range); OfficeCom.Release(p); }
                }
                return Json(new { totalParagraphs = count, bookmarkCount = (int)((dynamic)bookmarks).Count,
                    headings, skippedHeadingLevels = gaps, status = "navigation_outline_only",
                    note = "Word headings/bookmarks are navigable, not HTML ARIA landmarks; additional story ranges and screen-reader checks remain required." });
            }
            finally { OfficeCom.Release(bookmarks); OfficeCom.Release(paragraphs); }
        });

    [McpServerTool, Description("Validate bounded content-control structure and XML-mapping flags, not XSD or business rules.")]
    public static string WordValidateContentControlStructure(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedControlId) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (controlIndex is < 1 or > 5000 || string.IsNullOrWhiteSpace(expectedControlId) ||
                expectedControlId.Length > 100 || controlIndex > (int)d.ContentControls.Count)
                return WordContext.Error("invalid_control", "Provide exact current control ID and index.");
            object? control = null, range = null, mapping = null, entries = null;
            try {
                control = d.ContentControls.Item(controlIndex);
                dynamic c = control;
                string id = Convert.ToString(c.ID) ?? "";
                if (!string.Equals(id, expectedControlId, StringComparison.Ordinal))
                    return WordContext.Error("stale_control", "Control ID differs from expected ID.");
                range = c.Range;
                mapping = c.XMLMapping;
                int type = (int)c.Type;
                bool mapped = (bool)((dynamic)mapping).IsMapped;
                var issues = new List<string>();
                string content = Convert.ToString(((dynamic)range).Text) ?? "";
                if (content.Length > 30000) issues.Add("content_exceeds_validation_limit");
                if (type is 3 or 4) {
                    entries = c.DropdownListEntries;
                    int count = (int)((dynamic)entries).Count;
                    if (count == 0) issues.Add("dropdown_has_no_choices");
                    if (count > 100) issues.Add("dropdown_exceeds_validation_limit");
                }
                if (mapped && (bool)c.Temporary)
                    issues.Add("temporary_xml_mapped_control_requires_review");
                return Json(new { controlIndex, controlId = id, type, mapped,
                    lockContents = (bool)c.LockContents,
                    lockControl = (bool)c.LockContentControl,
                    start = (int)((dynamic)range).Start, end = (int)((dynamic)range).End,
                    structuralIssues = issues, status = "structural_validation_only",
                    note = "Not complete XSD/business-rule or cross-document data validation." });
            }
            finally {
                OfficeCom.Release(entries); OfficeCom.Release(mapping);
                OfficeCom.Release(range); OfficeCom.Release(control);
            }
        });
}
