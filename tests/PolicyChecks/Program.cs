using MSMCP;

int assertions = 0;
void Check(bool condition, string description)
{
    if (!condition) throw new Exception("FAIL: " + description);
    assertions++;
}

string? original = Environment.GetEnvironmentVariable(DocumentAccessPolicy.EnvironmentVariable);
string folder = Path.Combine(Path.GetTempPath(), "MSMCP-policy-fixtures");
string allowed = Path.Combine(folder, "demo.xlsx");
string other = Path.Combine(folder, "demo.docx");
string sameNameOtherDirectory = Path.Combine(Path.GetTempPath(), "other", "demo.xlsx");

try
{
    Environment.SetEnvironmentVariable(DocumentAccessPolicy.EnvironmentVariable, null);
    Check(!DocumentAccessPolicy.HasAllowlist, "default deny when unset");
    Check(!DocumentAccessPolicy.IsAllowed(allowed), "unset configuration refuses file");

    Environment.SetEnvironmentVariable(DocumentAccessPolicy.EnvironmentVariable, allowed);
    Check(DocumentAccessPolicy.HasAllowlist, "configuration recognized");
    Check(DocumentAccessPolicy.IsAllowed(allowed), "exact local path allowed");
    Check(DocumentAccessPolicy.IsAllowed(allowed.ToUpperInvariant()), "Windows path comparison case insensitive");
    Check(DocumentAccessPolicy.IsAllowed(Path.Combine(folder, "sub", "..", "demo.xlsx")), "lexically equivalent path allowed");
    Check(!DocumentAccessPolicy.IsAllowed(other), "different extension rejected");
    Check(!DocumentAccessPolicy.IsAllowed(allowed + ".bak"), "suffix path rejected");
    Check(!DocumentAccessPolicy.IsAllowed(sameNameOtherDirectory), "same basename in another directory rejected");
    Check(!DocumentAccessPolicy.IsAllowed("demo.xlsx"), "unsaved/relative document rejected");
    Check(!DocumentAccessPolicy.IsAllowed("https://example.test/demo.xlsx"), "cloud URL rejected");
    Check(!DocumentAccessPolicy.IsAllowed(null), "null document rejected");

    Environment.SetEnvironmentVariable(DocumentAccessPolicy.EnvironmentVariable, allowed + "|" + other);
    Check(DocumentAccessPolicy.IsAllowed(allowed), "first entry allowed");
    Check(DocumentAccessPolicy.IsAllowed(other), "second entry allowed");
    Check(!DocumentAccessPolicy.IsAllowed(sameNameOtherDirectory), "other folders still blocked");

    Environment.SetEnvironmentVariable(DocumentAccessPolicy.EnvironmentVariable, "relative.xlsx");
    Check(!DocumentAccessPolicy.IsAllowed(allowed), "invalid configuration fails closed");
}
finally
{
    Environment.SetEnvironmentVariable(DocumentAccessPolicy.EnvironmentVariable, original);
}

Console.WriteLine($"PASS: {assertions} local document-policy assertions. No Office session was accessed.");
