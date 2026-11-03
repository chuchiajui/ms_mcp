using System.ComponentModel;
using System.Text;
using System.Text.Json;
using System.Windows.Forms;
using System.Xml;
using System.Xml.Linq;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// A bounded Presentation MathML import using the format Word accepts on the
/// Windows clipboard. Clipboard side effects are explicit and independently
/// opt-in; no network or external MathML resources are loaded.
/// </summary>
[McpServerToolType]
public static class WordMathMlImportTools
{
    private const string MathNamespace = "http://www.w3.org/1998/Math/MathML";
    private static readonly HashSet<string> AllowedElements = new(StringComparer.Ordinal)
    {
        "math", "mrow", "mi", "mn", "mo", "mtext", "mfrac", "msqrt", "mroot",
        "msub", "msup", "msubsup", "munder", "mover", "munderover", "mfenced",
        "mtable", "mtr", "mtd", "mspace", "menclose", "mpadded", "mphantom", "ms"
    };

    private static bool IsSafeMathMl(string? source, out string reason)
    {
        reason = "MathML must be a bounded Presentation MathML XML document.";
        if (string.IsNullOrWhiteSpace(source) || source.Length > 6000)
            return false;
        try
        {
            var settings = new XmlReaderSettings
            {
                DtdProcessing = DtdProcessing.Prohibit,
                XmlResolver = null,
                MaxCharactersInDocument = 7500,
                MaxCharactersFromEntities = 0,
                IgnoreProcessingInstructions = true
            };
            using var input = new StringReader(source);
            using var xml = XmlReader.Create(input, settings);
            XDocument document = XDocument.Load(xml, LoadOptions.None);
            XElement? root = document.Root;
            if (root is null || root.Name != XName.Get("math", MathNamespace))
                return false;
            var nodes = root.DescendantsAndSelf().ToList();
            if (nodes.Count > 180) return false;
            foreach (XElement node in nodes)
            {
                if (node.Name.NamespaceName != MathNamespace ||
                    !AllowedElements.Contains(node.Name.LocalName) ||
                    node.Attributes().Count() > 12)
                    return false;
                foreach (XAttribute attribute in node.Attributes())
                {
                    if (attribute.IsNamespaceDeclaration) continue;
                    if (!string.IsNullOrEmpty(attribute.Name.NamespaceName) ||
                        attribute.Value.Length > 120 ||
                        attribute.Name.LocalName is "href" or "src" or "style" ||
                        attribute.Value.Contains("://", StringComparison.Ordinal))
                        return false;
                }
            }
            reason = "";
            return true;
        }
        catch (XmlException) { return false; }
        catch (ArgumentException) { return false; }
    }

    [McpServerTool, Description(
        "Import limited Presentation MathML to native Word equations via clipboard; " +
        "requires explicit clipboard opt-in, exact text anchors and native approval.")]
    public static string WordImportMathMlFromClipboard(
        int documentIndex, string expectedDocumentName, int position,
        string expectedLeftText, string expectedRightText, string mathMl) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_CLIPBOARD_IO") != "1")
                return WordContext.Error("clipboard_io_disabled",
                    "MathML import requires separate local MSMCP_ENABLE_CLIPBOARD_IO=1 opt-in.");
            if (!IsSafeMathMl(mathMl, out string reason))
                return WordContext.Error("invalid_mathml", reason);
            if (position < 0 || expectedLeftText is null || expectedRightText is null ||
                expectedLeftText.Length > 80 || expectedRightText.Length > 80 ||
                expectedLeftText.Length + expectedRightText.Length == 0 ||
                expectedLeftText.IndexOfAny(new[] { '\r', '\n', '\a', '\0' }) >= 0 ||
                expectedRightText.IndexOfAny(new[] { '\r', '\n', '\a', '\0' }) >= 0)
                return WordContext.Error("invalid_position", "Provide exact bounded adjacent text and a body position.");

            object? body = null, insertion = null;
            try
            {
                body = d.Content;
                int bodyStart = (int)((dynamic)body).Start;
                int bodyEnd = (int)((dynamic)body).End;
                if (position < bodyStart + expectedLeftText.Length ||
                    position + expectedRightText.Length >= bodyEnd)
                    return WordContext.Error("invalid_range", "MathML insertion must lie within the Word body.");
                insertion = d.Range(position, position);
                dynamic r = insertion;
                int beforeEquations = (int)d.OMaths.Count;
                bool Matches()
                {
                    object? leftRange = null, rightRange = null;
                    try
                    {
                        leftRange = d.Range(position - expectedLeftText.Length, position);
                        rightRange = d.Range(position, position + expectedRightText.Length);
                        return (int)r.Start == position && (int)r.End == position &&
                            (int)r.Tables.Count == 0 &&
                            (string)((dynamic)leftRange).Text == expectedLeftText &&
                            (string)((dynamic)rightRange).Text == expectedRightText &&
                            (int)d.OMaths.Count == beforeEquations;
                    }
                    catch { return false; }
                    finally { OfficeCom.Release(rightRange); OfficeCom.Release(leftRange); }
                }

                if (!Matches()) return WordContext.Error("edit_conflict", "MathML insertion context changed.");
                string originalPath = (string)d.FullName;
                if (!WordContext.Approve("Import MathML with Word's native clipboard importer",
                    expectedDocumentName + " offset " + position,
                    "No inserted equation; existing clipboard will be temporarily accessed",
                    "Paste a native Word equation; restore clipboard if possible; no document save"))
                    return WordContext.Error("cancelled", "User declined MathML import.");
                ct.ThrowIfCancellationRequested();
                if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_CLIPBOARD_IO") != "1" ||
                    !WordContext.IsWritableTarget(d, expectedDocumentName, originalPath) || !Matches())
                    return WordContext.Error("scope_changed", "Word target or permission changed.");

                IDataObject? prior = null;
                bool hadSnapshot = false, pasted = false, clipboardRestored = false;
                string? failure = null;
                int afterEquations = beforeEquations;
                try
                {
                    // The only external state accessed is the current user's clipboard;
                    // its contents are never serialized, logged or sent to the MCP client.
                    prior = Clipboard.GetDataObject();
                    hadSnapshot = true;
                    var payload = new DataObject();
                    byte[] utf16 = Encoding.Unicode.GetBytes(mathMl + "\0");
                    payload.SetData("MathML", false, utf16);
                    payload.SetData("MathML Presentation", false, utf16);
                    payload.SetData(DataFormats.UnicodeText, mathMl);
                    Clipboard.SetDataObject(payload, true, 3, 100);
                    // Word Office Math importer consumes the MathML clipboard formats.
                    r.Paste();
                    pasted = true;
                    afterEquations = (int)d.OMaths.Count;
                }
                catch (Exception)
                {
                    failure = "MathML clipboard or Word paste failed. Inspect document before retry.";
                }
                finally
                {
                    if (hadSnapshot)
                    {
                        try
                        {
                            if (prior is null) Clipboard.Clear();
                            else Clipboard.SetDataObject(prior, true, 3, 100);
                            clipboardRestored = true;
                        }
                        catch (Exception)
                        {
                            clipboardRestored = false;
                        }
                    }
                }

                if (!clipboardRestored)
                    return WordContext.Error("clipboard_restore_failed",
                        "Clipboard could not be restored; Word might also have changed. Inspect both before retry.");
                if (failure is not null)
                    return WordContext.Error("partial_failure", failure);
                if (!pasted || afterEquations <= beforeEquations)
                    return WordContext.Error("verification_failed",
                        "No additional native Word OMath found. Paste might have inserted text; inspect before retry.");
                return JsonSerializer.Serialize(new
                {
                    status = "native_equation_present_unverified",
                    mathCountBefore = beforeEquations, mathCountAfter = afterEquations,
                    clipboardRestored, saved = false,
                    note = "Check the imported formula and layout in Word. This tool supports a bounded Presentation MathML subset."
                });
            }
            finally { OfficeCom.Release(insertion); OfficeCom.Release(body); }
        });
}
