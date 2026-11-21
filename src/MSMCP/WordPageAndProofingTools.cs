using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Page-layout and proofreading utilities that do not need cloud APIs.</summary>
[McpServerToolType]
public static class WordPageAndProofingTools
{
    [McpServerTool, Description(
        "Configure native Word line numbering on one section. Validates expected " +
        "old active/start/count/restart settings and reads them back. Local " +
        "confirmation is required and document remains unsaved.")]
    public static string WordConfigureSectionLineNumbering(
        int documentIndex, string expectedDocumentName, int sectionIndex,
        bool expectedActive, int expectedStart, int expectedCountBy,
        int expectedRestartMode, bool newActive, int newStart,
        int newCountBy, int newRestartMode) =>
        WordContext.Write(documentIndex, expectedDocumentName, (ct, d) =>
        {
            if (sectionIndex is < 1 or > 100 ||
                sectionIndex > (int)d.Sections.Count ||
                expectedStart is < 1 or > 10000 || newStart is < 1 or > 10000 ||
                expectedCountBy is < 1 or > 50 || newCountBy is < 1 or > 50 ||
                expectedRestartMode is < 0 or > 2 || newRestartMode is < 0 or > 2)
                return WordContext.Error("invalid_line_numbers",
                    "Use section 1–100, starting number 1–10000, count increment 1–50 and restart mode 0–2.");
            object? section = null, setup = null, numbering = null;
            try
            {
                section = d.Sections.Item(sectionIndex);
                setup = ((dynamic)section).PageSetup;
                numbering = ((dynamic)setup).LineNumbering;
                dynamic line = numbering;
                string F(bool active, int start, int count, int mode) =>
                    (active ? "1" : "0") + "|" +
                    start.ToString(CultureInfo.InvariantCulture) + "|" +
                    count.ToString(CultureInfo.InvariantCulture) + "|" +
                    mode.ToString(CultureInfo.InvariantCulture);
                string Read() => F((bool)line.Active, (int)line.StartingNumber,
                    (int)line.CountBy, (int)line.RestartMode);
                void Write()
                {
                    line.Active = newActive;
                    line.StartingNumber = newStart;
                    line.CountBy = newCountBy;
                    line.RestartMode = newRestartMode;
                }
                return WordContext.Apply(ct, (object)d, expectedDocumentName,
                    (string)d.FullName, "Configure Word section line numbering",
                    "section " + sectionIndex,
                    F(expectedActive, expectedStart, expectedCountBy, expectedRestartMode),
                    F(newActive, newStart, newCountBy, newRestartMode), Read, Write);
            }
            finally
            {
                OfficeCom.Release(numbering); OfficeCom.Release(setup);
                OfficeCom.Release(section);
            }
        });

    [McpServerTool, Description(
        "Read cached native Word readability statistics from the document's main " +
        "story without running grammar correction, translating or changing text. " +
        "Some statistics may be unavailable until Word performs proofing.")]
    public static string WordReadabilityStatistics(
        int documentIndex, string expectedDocumentName, int maxItems = 20) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (maxItems is < 1 or > 30)
                return WordContext.Error("invalid_limit", "maxItems must be 1–30.");
            object? content = null, stats = null;
            try
            {
                content = d.Content;
                stats = ((dynamic)content).ReadabilityStatistics;
                dynamic collection = stats;
                int count = (int)collection.Count;
                var result = new List<object>();
                for (int i = 1; i <= Math.Min(count, maxItems); i++)
                {
                    object? item = null;
                    try
                    {
                        item = collection.Item(i);
                        dynamic stat = item;
                        result.Add(new {
                            index = i,
                            label = WordContext.Short(Convert.ToString(stat.Name), 100),
                            value = Convert.ToString(stat.Value, CultureInfo.InvariantCulture)
                        });
                    }
                    finally { OfficeCom.Release(item); }
                }
                return JsonSerializer.Serialize(new {
                    availableCount = count, items = result,
                    note = "Values come from native Word. Some language models and dictionaries do not expose every score."
                });
            }
            catch
            {
                return WordContext.Error("statistics_unavailable",
                    "Word has no available readability statistics; no grammar operation was invoked.");
            }
            finally { OfficeCom.Release(stats); OfficeCom.Release(content); }
        });
}
