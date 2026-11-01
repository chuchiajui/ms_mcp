using System.ComponentModel;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

[McpServerToolType]
public static class WordProofingEssentialTools
{
    [McpServerTool, Description("Read the existing spelling or grammar errors from an allowlisted Word document. No auto-correction.")]
    public static string WordInspectProofingErrors(int documentIndex, string expectedDocumentName,
        string kind = "spelling", int startIndex = 1, int maxItems = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (kind is not ("spelling" or "grammar") ||
                startIndex is < 1 or > 100000 || maxItems is < 1 or > 30)
                return WordContext.Error("invalid_proofing", "Use spelling or grammar, startIndex >=1, maxItems 1-30.");
            object? collection = null;
            try
            {
                collection = kind == "spelling" ? (object)d.SpellingErrors : (object)d.GrammaticalErrors;
                dynamic errors = collection;
                int count = (int)errors.Count;
                var entries = new List<object>();
                for (int i = startIndex; i <= Math.Min(count, startIndex + maxItems - 1); i++)
                {
                    object? range = null;
                    try
                    {
                        range = errors.Item(i);
                        dynamic r = range;
                        entries.Add(new { index = i, start = (int)r.Start,
                            end = (int)r.End,
                            text = WordContext.Short((string)r.Text, 150) });
                    }
                    finally { OfficeCom.Release(range); }
                }
                return JsonSerializer.Serialize(new { kind, total = count, entries,
                    note = "Results depend on Word dictionaries and current proofing options." });
            }
            finally { OfficeCom.Release(collection); }
        });

    [McpServerTool, Description("Read bounded spelling suggestions from Word's installed dictionary. No document changes.")]
    public static string WordSpellingSuggestions(int documentIndex, string expectedDocumentName,
        string word, int maxSuggestions = 10) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (string.IsNullOrWhiteSpace(word) || word.Length > 80 ||
                word.IndexOfAny(new[] { '\r', '\n', '\a' }) >= 0 ||
                maxSuggestions is < 1 or > 15)
                return WordContext.Error("invalid_word", "Supply a word and maxSuggestions 1-15.");
            object? app = null, suggestions = null;
            try
            {
                app = d.Application;
                suggestions = ((dynamic)app).GetSpellingSuggestions(word);
                dynamic entries = suggestions;
                var values = new List<string>();
                for (int i = 1; i <= Math.Min((int)entries.Count, maxSuggestions); i++)
                {
                    object? suggestion = null;
                    try
                    {
                        suggestion = entries.Item(i);
                        values.Add(WordContext.Short((string)((dynamic)suggestion).Name, 100));
                    }
                    finally { OfficeCom.Release(suggestion); }
                }
                return JsonSerializer.Serialize(new { word, suggestions = values });
            }
            finally { OfficeCom.Release(suggestions); OfficeCom.Release(app); }
        });
}
