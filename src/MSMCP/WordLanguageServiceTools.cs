using System.ComponentModel;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Explicitly consented preview-only language services. No Word mutation,
/// document Save, arbitrary endpoint URL, automatic upload, or credential echo.
/// </summary>
[McpServerToolType]
public static class WordLanguageServiceTools
{
    private static bool Language(string? name) =>
        !string.IsNullOrWhiteSpace(name) &&
        Regex.IsMatch(name, @"\A[a-zA-Z]{2,3}(?:-[a-zA-Z]{2,8})?\z",
            RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100));

    private static bool SafeText(string? text) =>
        !string.IsNullOrWhiteSpace(text) && text.Length <= 1800 &&
        text.IndexOfAny(new[] { '\0', '\a', '\r', '\n' }) < 0;

    private static string VerifySelection(int documentIndex, string expectedDocumentName,
        int start, string expectedText) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (!SafeText(expectedText) || start < 0)
                return WordContext.Error("invalid_selection", "Use 1–1800 characters and a valid body offset.");
            object? body = null, range = null;
            try
            {
                body = d.Content;
                if (start < (int)((dynamic)body).Start ||
                    start + expectedText.Length >= (int)((dynamic)body).End)
                    return WordContext.Error("invalid_selection", "Text must be inside the body, excluding final paragraph mark.");
                range = d.Range(start, start + expectedText.Length);
                dynamic r = range;
                if ((int)r.Start != start || (int)r.End != start + expectedText.Length ||
                    (string)r.Text != expectedText || (int)r.Tables.Count > 0)
                    return WordContext.Error("edit_conflict", "Word selection changed or is inside a table.");
                return JsonSerializer.Serialize(new { status = "verified" });
            }
            finally { OfficeCom.Release(range); OfficeCom.Release(body); }
        });

    private static bool Verified(string result) =>
        result.Contains("\"status\":\"verified\"", StringComparison.Ordinal);

    [McpServerTool, Description(
        "Translate an exact Word text range via separately enabled Azure Translator " +
        "and local user approval. Preview only: never writes to Word.")]
    public static string WordAzureTranslateRange(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string fromLanguage, string toLanguage) 
    {
        if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_TRANSLATION_NETWORK") != "1")
            return WordContext.Error("network_disabled", "Set MSMCP_ENABLE_TRANSLATION_NETWORK=1 to opt into external translation.");
        if (!SafeText(expectedText) || !Language(toLanguage) ||
            !(Language(fromLanguage) || fromLanguage == "auto") ||
            string.Equals(fromLanguage, toLanguage, StringComparison.OrdinalIgnoreCase))
            return WordContext.Error("invalid_translation", "Provide bounded exact text and valid distinct language codes.");
        string? key = Environment.GetEnvironmentVariable("MSMCP_AZURE_TRANSLATOR_KEY");
        if (string.IsNullOrWhiteSpace(key) || key.Length > 1024)
            return WordContext.Error("provider_not_configured", "Set the Azure Translator API key in a local environment variable.");
        string source = VerifySelection(documentIndex, expectedDocumentName, start, expectedText);
        if (!Verified(source)) return source;
        if (!WordContext.Approve("SEND SELECTED TEXT TO AZURE TRANSLATOR (MAY COST MONEY)",
            expectedDocumentName + " at " + start,
            WordContext.Short(expectedText, 400),
            "Transmit only this text to Microsoft Azure Translator for a preview; no document changes"))
            return WordContext.Error("cancelled", "User declined the external translation request.");
        if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_TRANSLATION_NETWORK") != "1" ||
            !Verified(VerifySelection(documentIndex, expectedDocumentName, start, expectedText)))
            return WordContext.Error("scope_changed", "Word text or network permission changed during consent.");
        try
        {
            using var client = new HttpClient(new SocketsHttpHandler {
                UseProxy = false, AllowAutoRedirect = false, AutomaticDecompression = System.Net.DecompressionMethods.None
            }) { Timeout = TimeSpan.FromSeconds(12), MaxResponseContentBufferSize = 131072 };
            string route = "https://api.cognitive.microsofttranslator.com/translate?api-version=3.0" +
                "&to=" + Uri.EscapeDataString(toLanguage) +
                (fromLanguage == "auto" ? "" : "&from=" + Uri.EscapeDataString(fromLanguage));
            using var request = new HttpRequestMessage(HttpMethod.Post, route);
            request.Headers.TryAddWithoutValidation("Ocp-Apim-Subscription-Key", key);
            string? region = Environment.GetEnvironmentVariable("MSMCP_AZURE_TRANSLATOR_REGION");
            if (!string.IsNullOrWhiteSpace(region)) {
                if (!Regex.IsMatch(region, @"\A[a-z0-9-]{2,40}\z",
                    RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100)))
                    return WordContext.Error("invalid_region", "Azure region format invalid.");
                request.Headers.TryAddWithoutValidation("Ocp-Apim-Subscription-Region", region);
            }
            request.Content = new StringContent(JsonSerializer.Serialize(new[] {
                new { Text = expectedText }
            }), Encoding.UTF8, "application/json");
            using var response = client.Send(request, HttpCompletionOption.ResponseContentRead);
            if (!response.IsSuccessStatusCode)
                return WordContext.Error("provider_http_error",
                    "Azure Translator returned HTTP " + (int)response.StatusCode + ". No source text is included.");
            using var body = JsonDocument.Parse(response.Content.ReadAsStream());
            string? translated = body.RootElement[0].GetProperty("translations")[0]
                .GetProperty("text").GetString();
            if (string.IsNullOrWhiteSpace(translated) || translated.Length > 15000)
                return WordContext.Error("invalid_provider_response", "Translation response was empty or too large.");
            return JsonSerializer.Serialize(new { status = "preview_only", provider = "azure_translator_v3",
                from = fromLanguage, to = toLanguage, originalStart = start, translation = translated,
                saved = false, note = "Document has not been edited. Apply a separately consented exact edit if desired." });
        }
        catch (Exception e) when (e is HttpRequestException or TaskCanceledException or JsonException
                                  or InvalidOperationException or ArgumentException or IOException)
        {
            return WordContext.Error("translation_failed",
                "Translation failed; verify local network, key, region and service quota. No Word edit was attempted.");
        }
    }

    [McpServerTool, Description(
        "Get grammar corrections from a LOCAL LanguageTool server on loopback only. " +
        "Exact document selection, no cloud service or Word mutation.")]
    public static string WordLocalGrammarSuggestions(int documentIndex, string expectedDocumentName,
        int start, string expectedText, string language = "en-US", int maxItems = 15)
    {
        if (Environment.GetEnvironmentVariable("MSMCP_ENABLE_LOCAL_GRAMMAR") != "1")
            return WordContext.Error("grammar_disabled", "Set MSMCP_ENABLE_LOCAL_GRAMMAR=1 and run a local LanguageTool HTTP server.");
        if (!SafeText(expectedText) || !Language(language) || maxItems is < 1 or > 25)
            return WordContext.Error("invalid_grammar_request", "Text <=1800, valid language and 1–25 suggestions required.");
        string source = VerifySelection(documentIndex, expectedDocumentName, start, expectedText);
        if (!Verified(source)) return source;
        try
        {
            // Deliberately hardcoded loopback; forbid custom hosts, proxies and redirects.
            using var client = new HttpClient(new SocketsHttpHandler {
                UseProxy = false, AllowAutoRedirect = false, AutomaticDecompression = System.Net.DecompressionMethods.None
            }) { Timeout = TimeSpan.FromSeconds(10), MaxResponseContentBufferSize = 131072 };
            using var request = new HttpRequestMessage(HttpMethod.Post, "http://127.0.0.1:8081/v2/check");
            request.Content = new FormUrlEncodedContent(new Dictionary<string, string> {
                ["text"] = expectedText, ["language"] = language
            });
            using var response = client.Send(request, HttpCompletionOption.ResponseContentRead);
            if (!response.IsSuccessStatusCode)
                return WordContext.Error("grammar_provider_error",
                    "Local LanguageTool returned HTTP " + (int)response.StatusCode + ".");
            using var data = JsonDocument.Parse(response.Content.ReadAsStream());
            var results = new List<object>();
            int total = 0;
            foreach (var match in data.RootElement.GetProperty("matches").EnumerateArray())
            {
                total++;
                if (results.Count >= maxItems) continue;
                int offset = match.GetProperty("offset").GetInt32();
                int length = match.GetProperty("length").GetInt32();
                if (offset < 0 || length < 0 || offset + length > expectedText.Length)
                    continue;
                var alternatives = match.GetProperty("replacements").EnumerateArray()
                    .Take(5).Select(v => WordContext.Short(v.GetProperty("value").GetString(), 120)).ToArray();
                string message = WordContext.Short(match.GetProperty("message").GetString(), 200);
                string category = match.TryGetProperty("rule", out var rule) &&
                    rule.TryGetProperty("category", out var cat) &&
                    cat.TryGetProperty("id", out var id)
                    ? WordContext.Short(id.GetString(), 80) : "";
                results.Add(new { offset, length, documentStart = start + offset,
                    original = expectedText.Substring(offset, length),
                    message, category, alternatives });
            }
            return JsonSerializer.Serialize(new { status = "suggestions_only",
                provider = "locally_hosted_languagetool", language, total, suggestions = results,
                saved = false, note = "Suggestions are not Microsoft Editor; they were generated locally and no Word text was changed." });
        }
        catch (Exception e) when (e is HttpRequestException or TaskCanceledException or JsonException
                                  or InvalidOperationException or ArgumentException or IOException)
        {
            return WordContext.Error("grammar_provider_unavailable",
                "Start a local LanguageTool server on 127.0.0.1:8081 and retry. No cloud fallback is used.");
        }
    }
}
