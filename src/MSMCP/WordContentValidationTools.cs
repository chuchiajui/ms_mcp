using System.ComponentModel;
using System.Globalization;
using System.Text.Json;
using System.Text.RegularExpressions;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>
/// Deterministic content-control value rules, not Microsoft Word XSD validation
/// or arbitrary user-supplied code. Does not change XML or document content.
/// </summary>
[McpServerToolType]
public static class WordContentValidationTools
{
    private static readonly string[] Rules =
    {
        "any", "integer", "decimal", "email", "iso_date", "alphanumeric"
    };

    [McpServerTool, Description(
        "Validate one exact Word content-control value against typed required, length " +
        "and predefined format rules; no arbitrary regex or external schema.")]
    public static string WordValidateContentControlValue(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, bool required = false, int minimumLength = 0,
        int maximumLength = 500, string rule = "any") =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (controlIndex is < 1 or > 5000 || controlIndex > (int)d.ContentControls.Count ||
                string.IsNullOrWhiteSpace(expectedControlId) || expectedControlId.Length > 100 ||
                minimumLength is < 0 or > 500 || maximumLength < minimumLength ||
                maximumLength > 500 || !Rules.Contains(rule, StringComparer.Ordinal))
                return WordContext.Error("invalid_validation_request",
                    "Supply exact control ID, length bounds <=500, and predefined validation rule.");

            object? control = null, range = null, entries = null, mapping = null;
            try
            {
                control = d.ContentControls.Item(controlIndex);
                dynamic cc = control;
                string actualId = Convert.ToString(cc.ID) ?? "";
                if (!string.Equals(actualId, expectedControlId, StringComparison.Ordinal))
                    return WordContext.Error("stale_control", "Content-control ID changed.");

                range = cc.Range;
                mapping = cc.XMLMapping;
                dynamic r = range;
                int type = (int)cc.Type;
                string text = (string)r.Text;
                bool placeholder = (bool)cc.ShowingPlaceholderText;
                if (text.Length > 10000)
                    return WordContext.Error("content_too_large", "Control exceeds 10,000 characters.");
                string normalized = text.Trim(' ', '\r', '\n', '\t', '\a');
                var issues = new List<string>();
                bool empty = placeholder || normalized.Length == 0;
                if (required && empty) issues.Add("required_value_missing");
                if (!empty && normalized.Length < minimumLength) issues.Add("below_minimum_length");
                if (!empty && normalized.Length > maximumLength) issues.Add("above_maximum_length");
                bool validFormat = true;
                if (!empty)
                {
                    validFormat = rule switch
                    {
                        "integer" => long.TryParse(normalized, NumberStyles.Integer,
                            CultureInfo.InvariantCulture, out _),
                        "decimal" => decimal.TryParse(normalized, NumberStyles.Number,
                            CultureInfo.InvariantCulture, out _),
                        "email" => normalized.Length <= 254 &&
                            Regex.IsMatch(normalized,
                                @"\A[A-Za-z0-9.!#$%&'*+/=?^_`{|}~-]+@[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?(?:\.[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?)+\z",
                                RegexOptions.CultureInvariant, TimeSpan.FromMilliseconds(100)),
                        "iso_date" => DateTime.TryParseExact(normalized, "yyyy-MM-dd",
                            CultureInfo.InvariantCulture, DateTimeStyles.None, out _),
                        "alphanumeric" => normalized.All(char.IsLetterOrDigit),
                        _ => true
                    };
                    if (!validFormat) issues.Add("format_rule_failed");
                }

                if (!empty && (type is 3 or 4))
                {
                    entries = cc.DropdownListEntries;
                    dynamic options = entries;
                    int count = (int)options.Count;
                    if (count > 100)
                        return WordContext.Error("options_too_large",
                            "Dropdown exceeds 100 choices; full validation not possible.");
                    bool present = false;
                    for (int i = 1; i <= count; i++)
                    {
                        object? option = null;
                        try
                        {
                            option = options.Item(i);
                            dynamic entry = option;
                            if (string.Equals(Convert.ToString(entry.Text), normalized,
                                StringComparison.Ordinal) ||
                                string.Equals(Convert.ToString(entry.Value), normalized,
                                StringComparison.Ordinal))
                                present = true;
                        }
                        finally { OfficeCom.Release(option); }
                    }
                    if (!present) issues.Add("value_not_in_dropdown_options");
                }
                return JsonSerializer.Serialize(new
                {
                    controlIndex, controlId = actualId,
                    title = WordContext.Short(Convert.ToString(cc.Title), 120),
                    tag = WordContext.Short(Convert.ToString(cc.Tag), 120),
                    type, start = (int)r.Start, end = (int)r.End,
                    required, minimumLength, maximumLength, rule, placeholder,
                    actualLength = empty ? 0 : normalized.Length,
                    mappedToXml = (bool)((dynamic)mapping).IsMapped,
                    valid = issues.Count == 0, issues,
                    status = "bounded_rule_validation_only",
                    note = "Checks text, selected dropdown values and explicit caller rules. Not an XSD, Office business rule or server-side data validator."
                });
            }
            finally
            {
                OfficeCom.Release(mapping);
                OfficeCom.Release(entries);
                OfficeCom.Release(range);
                OfficeCom.Release(control);
            }
        });
}
