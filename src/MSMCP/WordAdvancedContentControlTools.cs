using System.ComponentModel;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using ModelContextProtocol.Server;

namespace MSMCP;

/// <summary>Modern Word content controls with exact ID and option snapshot checks.
/// No mapped XML stores, no macros and no implicit Save.</summary>
[McpServerToolType]
public static class WordAdvancedContentControlTools
{
    private static string Json(object x) => JsonSerializer.Serialize(x);
    private static bool SafeText(string? v) =>
        v is not null && v.Length <= 120 &&
        v.IndexOfAny(new[] { '\r', '\n', '\a', '\0' }) < 0;
    private static string Hash(List<(string Text, string Value)> entries)
    {
        var sb = new StringBuilder();
        foreach (var entry in entries)
            sb.Append(entry.Text.Length).Append(':').Append(entry.Text)
              .Append(entry.Value.Length).Append(':').Append(entry.Value).Append('|');
        return Convert.ToHexString(SHA256.HashData(Encoding.UTF8.GetBytes(sb.ToString())));
    }

    // Obtain complete, bounded, exact snapshot; do not truncate option labels
    // before mutation. Refuse linked/mapped XML controls in mutation paths.
    private static List<(string Text, string Value)>? Options(dynamic entries)
    {
        int n = (int)entries.Count;
        if (n is < 0 or > 100) return null;
        var list = new List<(string Text, string Value)>();
        for (int i = 1; i <= n; i++)
        {
            object? item = null;
            try
            {
                item = entries.Item(i);
                dynamic e = item;
                string t = (string)e.Text, v = (string)e.Value;
                if (!SafeText(t) || !SafeText(v)) return null;
                list.Add((t, v));
            }
            finally { OfficeCom.Release(item); }
        }
        return list;
    }

    [McpServerTool, Description(
        "Read full, bounded Word dropdown/combo option labels and values plus " +
        "SHA-256 snapshot, exact control ID and starting position. No edits.")]
    public static string WordInspectContentControlOptions(
        int documentIndex, string expectedDocumentName, int controlIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (controlIndex is < 1 or > 5000 ||
                controlIndex > (int)d.ContentControls.Count)
                return WordContext.Error("invalid_control", "Select an existing control.");
            object? control = null, entries = null, range = null;
            try
            {
                control = d.ContentControls.Item(controlIndex);
                dynamic c = control;
                if ((int)c.Type is not (3 or 4))
                    return WordContext.Error("not_dropdown", "Only dropdown or combo content controls have options.");
                entries = c.DropdownListEntries;
                List<(string Text, string Value)>? values = Options((object)entries);
                if (values is null)
                    return WordContext.Error("options_too_large", "At most 100 options of <=120 characters each.");
                range = c.Range;
                return Json(new {
                    controlIndex, controlId = Convert.ToString(c.ID),
                    title = Convert.ToString(c.Title), type = (int)c.Type,
                    rangeStart = (int)((dynamic)range).Start,
                    optionCount = values.Count, optionSha256 = Hash(values),
                    options = values.Select((x,i) => new { index = i+1, text = x.Text, value = x.Value }).ToList(),
                    note = "Index and hash become stale if someone edits dropdown options." });
            }
            finally
            {
                OfficeCom.Release(range); OfficeCom.Release(entries); OfficeCom.Release(control);
            }
        });

    [McpServerTool, Description("Add a unique option to a Word dropdown, requiring exact control ID, old count/hash, consent and no XML mapping.")]
    public static string WordAddContentControlOption(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash,
        string newText, string newValue) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "add", 0, "", "", newText, newValue);

    [McpServerTool, Description("Rename one Word dropdown option by index, exact old text/value and full snapshot hash.")]
    public static string WordRenameContentControlOption(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash,
        int optionIndex, string expectedText, string expectedValue, string newText) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "rename", optionIndex,
            expectedText, expectedValue, newText, "");

    [McpServerTool, Description("Modify a Word dropdown option's programmatic Value with unchanged label and full option snapshot.")]
    public static string WordSetContentControlOptionValue(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash,
        int optionIndex, string expectedText, string expectedValue, string newValue) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "value", optionIndex,
            expectedText, expectedValue, "", newValue);

    [McpServerTool, Description("Remove one Word dropdown option by index and exact full option snapshot; cannot remove final option.")]
    public static string WordDeleteContentControlOption(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash,
        int optionIndex, string expectedText, string expectedValue) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "delete", optionIndex,
            expectedText, expectedValue, "", "");

    [McpServerTool, Description("Clear all dropdown options from a Word content control after full SHA-256 snapshot, local confirmation and scope check.")]
    public static string WordClearContentControlOptions(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "clear", 0, "", "", "", "");

    [McpServerTool, Description("Select one existing Word dropdown option, validating complete original option list and displayed text.")]
    public static string WordSelectContentControlOption(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash,
        int optionIndex, string expectedText, string expectedValue) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "select", optionIndex,
            expectedText, expectedValue, "", "");

    [McpServerTool, Description("Move one Word dropdown option up by one place with exact old option list hash and explicit approval.")]
    public static string WordMoveContentControlOptionUp(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash,
        int optionIndex, string expectedText, string expectedValue) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "up", optionIndex,
            expectedText, expectedValue, "", "");

    [McpServerTool, Description("Move one Word dropdown option down by one place with exact old option list hash and explicit approval.")]
    public static string WordMoveContentControlOptionDown(
        int documentIndex, string expectedDocumentName, int controlIndex,
        string expectedControlId, int expectedCount, string expectedHash,
        int optionIndex, string expectedText, string expectedValue) =>
        DropdownChange(documentIndex, expectedDocumentName, controlIndex,
            expectedControlId, expectedCount, expectedHash, "down", optionIndex,
            expectedText, expectedValue, "", "");

    private static string DropdownChange(int docIndex, string name, int controlIndex,
        string expectedId, int expectedCount, string expectedHash, string action,
        int entryIndex, string expectedText, string expectedValue,
        string nextText, string nextValue) =>
        WordContext.Write(docIndex, name, (ct,d) =>
        {
            if (controlIndex is < 1 or > 5000 ||
                controlIndex > (int)d.ContentControls.Count ||
                string.IsNullOrWhiteSpace(expectedId) || expectedId.Length > 100 ||
                expectedCount is < 0 or > 100 ||
                expectedHash is not { Length: 64 } ||
                !expectedHash.All(c => c is >= '0' and <= '9' or >= 'A' and <= 'F') ||
                !SafeText(expectedText) || !SafeText(expectedValue) ||
                !SafeText(nextText) || !SafeText(nextValue) ||
                (action == "add" && (expectedCount >= 100 ||
                    string.IsNullOrWhiteSpace(nextText))) ||
                (action is not ("add" or "clear") &&
                    (entryIndex < 1 || entryIndex > expectedCount)) ||
                (action == "delete" && expectedCount <= 1) ||
                (action == "clear" && expectedCount == 0) ||
                (action == "up" && entryIndex == 1) ||
                (action == "down" && entryIndex == expectedCount))
                return WordContext.Error("invalid_dropdown_change", "Inspect current options and supply exact snapshot.");
            object? control = null, entries = null, mapping = null, entry = null, range = null;
            try
            {
                control = d.ContentControls.Item(controlIndex);
                dynamic c = control;
                if ((int)c.Type is not (3 or 4))
                    return WordContext.Error("wrong_type", "Only Word dropdown/combo controls are supported.");
                mapping = c.XMLMapping;
                if ((bool)((dynamic)mapping).IsMapped)
                    return WordContext.Error("mapped_xml_unsupported",
                        "Dropdown controls bound to XML require separate data-store validation.");
                if ((bool)c.LockContentControl || (bool)c.LockContents)
                    return WordContext.Error("locked_control", "This control is locked.");
                entries = c.DropdownListEntries;
                dynamic options = entries;
                range = c.Range;
                int start = (int)((dynamic)range).Start;
                bool Matches()
                {
                    try
                    {
                        if ((int)c.Type is not (3 or 4) || Convert.ToString(c.ID) != expectedId ||
                            (int)((dynamic)range).Start != start ||
                            (bool)c.LockContentControl || (bool)c.LockContents ||
                            (bool)((dynamic)mapping).IsMapped)
                            return false;
                        List<(string Text, string Value)>? all = Options((object)options);
                        if (all is null || all.Count != expectedCount || Hash(all) != expectedHash)
                            return false;
                        if (action == "add")
                            return all.All(x => x.Text != nextText);
                        if (action == "clear") return true;
                        var old = all[entryIndex - 1];
                        if (old.Text != expectedText || old.Value != expectedValue)
                            return false;
                        return action != "rename" ||
                            all.Where((_,i) => i != entryIndex - 1).All(x => x.Text != nextText);
                    }
                    catch { return false; }
                }
                if (!Matches())
                    return WordContext.Error("edit_conflict",
                        "Control identity, XML mapping, option list or selected option changed.");
                string path = (string)d.FullName;
                if (!WordContext.Approve("Edit Word dropdown: " + action,
                    "control " + controlIndex + " (ID " + expectedId + ")",
                    expectedCount + " options, SHA256 " + expectedHash[..16],
                    action + " index " + entryIndex + ": " +
                    WordContext.Short(expectedText, 90) + " → " +
                    WordContext.Short(nextText, 90)))
                    return WordContext.Error("cancelled", "User declined the dropdown change.");
                ct.ThrowIfCancellationRequested();
                if (!WordContext.IsWritableTarget(d, name, path) || !Matches())
                    return WordContext.Error("scope_changed", "Control or document changed during approval.");
                try
                {
                    if (action is not ("add" or "clear"))
                        entry = options.Item(entryIndex);
                    dynamic e = entry!;
                    switch (action)
                    {
                        case "add":
                            entry = options.Add(nextText, nextValue);
                            break;
                        case "rename": e.Text = nextText; break;
                        case "value": e.Value = nextValue; break;
                        case "delete": e.Delete(); break;
                        case "clear": options.Clear(); break;
                        case "select": e.Select(); break;
                        case "up": e.MoveUp(); break;
                        case "down": e.MoveDown(); break;
                    }
                    List<(string Text, string Value)>? after = Options((object)options);
                    // Check the intended item/relative ordering, not only
                    // the collection Count, which cannot prove a rename/move.
                    bool correct = after is not null && (action switch
                    {
                        "add" => after.Count == expectedCount + 1 &&
                            after[^1].Text == nextText && after[^1].Value == nextValue,
                        "rename" => after.Count == expectedCount &&
                            after[entryIndex-1].Text == nextText &&
                            after[entryIndex-1].Value == expectedValue,
                        "value" => after.Count == expectedCount &&
                            after[entryIndex-1].Text == expectedText &&
                            after[entryIndex-1].Value == nextValue,
                        "delete" => after.Count == expectedCount - 1,
                        "clear" => after.Count == 0,
                        "select" => after.Count == expectedCount,
                        "up" => after.Count == expectedCount &&
                            after[entryIndex-2].Text == expectedText &&
                            after[entryIndex-2].Value == expectedValue,
                        "down" => after.Count == expectedCount &&
                            after[entryIndex].Text == expectedText &&
                            after[entryIndex].Value == expectedValue,
                        _ => false
                    });
                    return Json(new {
                        status = !correct ? "verification_failed" :
                            action == "select" ? "invoked_unverified" : "applied",
                        action, controlIndex, optionCount = after?.Count,
                        optionSha256 = after is null ? null : Hash(after),
                        saved = false, automaticRollback = false,
                        note = "Inspect displayed control selection and dropdown list in Word."
                    });
                }
                catch
                {
                    return WordContext.Error("partial_failure",
                        "Word may have changed the dropdown. Reinspect before retrying.");
                }
            }
            finally
            {
                OfficeCom.Release(entry); OfficeCom.Release(range);
                OfficeCom.Release(mapping); OfficeCom.Release(entries);
                OfficeCom.Release(control);
            }
        });

    [McpServerTool, Description("Read Word content control ID/type/title/appearance/color/date formats and XML-mapping status. No XML content exposed.")]
    public static string WordInspectAdvancedControlSettings(int documentIndex,
        string expectedDocumentName, int controlIndex) =>
        WordContext.Read(documentIndex, expectedDocumentName, d =>
        {
            if (controlIndex is < 1 or > 5000 || controlIndex > (int)d.ContentControls.Count)
                return WordContext.Error("invalid_control", "Control index out of range.");
            object? control = null, range = null, mapping = null;
            try
            {
                control = d.ContentControls.Item(controlIndex);
                dynamic c = control;
                range = c.Range;
                mapping = c.XMLMapping;
                int type = (int)c.Type;
                string? dateFormat = null; int? dateStorage = null, dateLocale = null;
                if (type == 6)
                {
                    dateFormat = (string)c.DateDisplayFormat;
                    dateStorage = (int)c.DateStorageFormat;
                    dateLocale = (int)c.DateDisplayLocale;
                }
                return Json(new {
                    controlIndex, id = Convert.ToString(c.ID), type,
                    title = Convert.ToString(c.Title), tag = Convert.ToString(c.Tag),
                    start = (int)((dynamic)range).Start,
                    appearance = (int)c.Appearance, color = (int)c.Color,
                    locked = (bool)c.LockContents || (bool)c.LockContentControl,
                    mapped = (bool)((dynamic)mapping).IsMapped,
                    dateFormat, dateStorage, dateLocale,
                    note = "XMLMapping.IsMapped reveals linkage status but does not extract custom XML data."
                });
            }
            finally { OfficeCom.Release(mapping); OfficeCom.Release(range); OfficeCom.Release(control); }
        });

    [McpServerTool, Description("Set Word content control display appearance (0=bounding box, 1=tags, 2=hidden), matching exact ID and old appearance.")]
    public static string WordSetContentControlAppearance(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedId, int expectedAppearance, int newAppearance) =>
        ChangeControl(documentIndex,expectedDocumentName,controlIndex,expectedId,
            "Appearance",expectedAppearance.ToString(CultureInfo.InvariantCulture),
            newAppearance.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description("Set Word content control WdColor integer (0–16777215), matching exact old RGB value and control ID.")]
    public static string WordSetContentControlColor(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedId, int expectedColor, int newColor) =>
        ChangeControl(documentIndex,expectedDocumentName,controlIndex,expectedId,
            "Color",expectedColor.ToString(CultureInfo.InvariantCulture),
            newColor.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description("Set Word date content control display format, with exact old format and native approval.")]
    public static string WordSetDateControlDisplayFormat(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedId, string expectedFormat, string newFormat) =>
        ChangeControl(documentIndex,expectedDocumentName,controlIndex,expectedId,
            "DateDisplayFormat",expectedFormat,newFormat);

    [McpServerTool, Description("Set Word date content control storage format enum 0–2, requiring exact previous value.")]
    public static string WordSetDateControlStorageFormat(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedId, int expectedValue, int newValue) =>
        ChangeControl(documentIndex,expectedDocumentName,controlIndex,expectedId,
            "DateStorageFormat",expectedValue.ToString(CultureInfo.InvariantCulture),
            newValue.ToString(CultureInfo.InvariantCulture));

    [McpServerTool, Description("Set Word date content control display locale as a Windows LCID, matching previous locale.")]
    public static string WordSetDateControlLocale(int documentIndex, string expectedDocumentName,
        int controlIndex, string expectedId, int expectedLocale, int newLocale) =>
        ChangeControl(documentIndex,expectedDocumentName,controlIndex,expectedId,
            "DateDisplayLocale",expectedLocale.ToString(CultureInfo.InvariantCulture),
            newLocale.ToString(CultureInfo.InvariantCulture));

    private static string ChangeControl(int docIndex, string name, int index,
        string expectedId, string prop, string expected, string next) =>
        WordContext.Write(docIndex,name,(ct,d)=>
        {
            if (index is < 1 or > 5000 || index > (int)d.ContentControls.Count ||
                string.IsNullOrWhiteSpace(expectedId) || expectedId.Length > 100 ||
                expected is null || next is null ||
                !ValidSetting(prop, expected) || !ValidSetting(prop,next))
                return WordContext.Error("invalid_control_setting","Inspect current control and supply exact old/new setting.");
            object? control = null, mapping = null;
            try
            {
                control = d.ContentControls.Item(index);
                dynamic c = control;
                mapping = c.XMLMapping;
                if ((bool)((dynamic)mapping).IsMapped)
                    return WordContext.Error("mapped_xml_unsupported","Changes to mapped content controls are unsupported.");
                if ((bool)c.LockContents || (bool)c.LockContentControl)
                    return WordContext.Error("locked_control","Control is locked.");
                if (prop.StartsWith("Date", StringComparison.Ordinal) && (int)c.Type != 6)
                    return WordContext.Error("wrong_type","Date settings require a Word Date content control.");
                string Read()
                {
                    if (Convert.ToString(c.ID)!=expectedId ||
                        (bool)c.LockContents || (bool)c.LockContentControl ||
                        (bool)((dynamic)mapping).IsMapped)
                        return "[control identity changed]";
                    return prop switch
                    {
                        "Appearance" => ((int)c.Appearance).ToString(CultureInfo.InvariantCulture),
                        "Color" => ((int)c.Color).ToString(CultureInfo.InvariantCulture),
                        "DateDisplayFormat" => (string)c.DateDisplayFormat,
                        "DateStorageFormat" => ((int)c.DateStorageFormat).ToString(CultureInfo.InvariantCulture),
                        "DateDisplayLocale" => ((int)c.DateDisplayLocale).ToString(CultureInfo.InvariantCulture),
                        _ => "[unsupported setting]"
                    };
                }
                void Write()
                {
                    switch(prop)
                    {
                        case "Appearance": c.Appearance=int.Parse(next,CultureInfo.InvariantCulture);break;
                        case "Color": c.Color=int.Parse(next,CultureInfo.InvariantCulture);break;
                        case "DateDisplayFormat": c.DateDisplayFormat=next;break;
                        case "DateStorageFormat": c.DateStorageFormat=int.Parse(next,CultureInfo.InvariantCulture);break;
                        case "DateDisplayLocale": c.DateDisplayLocale=int.Parse(next,CultureInfo.InvariantCulture);break;
                    }
                }
                return WordContext.Apply(ct,(object)d,name,(string)d.FullName,
                    "Change Word content control "+prop,
                    "control "+index+" (ID "+expectedId+")",expected,next,Read,Write);
            }
            finally { OfficeCom.Release(mapping);OfficeCom.Release(control); }
        });

    private static bool ValidSetting(string prop,string value)
    {
        if (prop=="DateDisplayFormat")
            return value.Length is >=1 and <=80 &&
                value.IndexOfAny(new[]{'\r','\n','\a','\0'})<0;
        if(!int.TryParse(value,NumberStyles.Integer,CultureInfo.InvariantCulture,out int n))
            return false;
        return prop switch
        {
            "Appearance" => n is >=0 and <=2,
            "Color" => n is >=0 and <=16777215,
            "DateStorageFormat" => n is >=0 and <=2,
            "DateDisplayLocale" => n is >=1 and <=65535,
            _ => false
        };
    }
}
