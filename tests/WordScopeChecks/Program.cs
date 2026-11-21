using MSMCP;

sealed class FakeWordDocument
{
    public string Name { get; set; } = "test.docx";
    public string FullName { get; set; } = @"C:\MSMCP-Test\test.docx";
    public bool ReadOnly { get; set; }
    public int ProtectionType { get; set; } = -1; // Word wdNoProtection
}

static class Program
{
    public static void Main()
    {
        string? priorWrite = Environment.GetEnvironmentVariable("MSMCP_ENABLE_WRITES");
        string? priorAllow = Environment.GetEnvironmentVariable("MSMCP_ALLOWED_FILES");

        const string file = @"C:\MSMCP-Test\test.docx";
        const string other = @"C:\MSMCP-Test\other.docx";
        int assertions = 0;
        void Check(bool condition, string scenario)
        {
            if (!condition) throw new Exception("FAILED: " + scenario);
            assertions++;
        }

        try
        {
            var doc = new FakeWordDocument();
            Environment.SetEnvironmentVariable("MSMCP_ENABLE_WRITES", null);
            Environment.SetEnvironmentVariable("MSMCP_ALLOWED_FILES", file);
            Check(!WordContext.IsWritableTarget(doc, doc.Name, file), "write off by default");

            Environment.SetEnvironmentVariable("MSMCP_ENABLE_WRITES", "1");
            Check(WordContext.IsWritableTarget(doc, doc.Name, file), "exact saved .docx permitted");
            Check(!WordContext.IsWritableTarget(doc, "other.docx", file), "renamed document");
            Check(!WordContext.IsWritableTarget(doc, doc.Name, other), "different original path");

            doc.FullName = other;
            Check(!WordContext.IsWritableTarget(doc, doc.Name, file), "moved while confirming");
            doc.FullName = file;

            doc.ReadOnly = true;
            Check(!WordContext.IsWritableTarget(doc, doc.Name, file), "read-only state changed");
            doc.ReadOnly = false;

            doc.ProtectionType = 0;
            Check(!WordContext.IsWritableTarget(doc, doc.Name, file), "protection enabled");
            doc.ProtectionType = -1;

            Environment.SetEnvironmentVariable("MSMCP_ALLOWED_FILES", null);
            Check(!WordContext.IsWritableTarget(doc, doc.Name, file), "allowlist removed");
            Environment.SetEnvironmentVariable("MSMCP_ALLOWED_FILES", file);

            doc.FullName = @"C:\MSMCP-Test\test.docm";
            doc.Name = "test.docm";
            Check(!WordContext.IsWritableTarget(doc, doc.Name, doc.FullName),
                "macro-enabled format always rejected");

            doc.FullName = file;
            doc.Name = "test.docx";
            Environment.SetEnvironmentVariable("MSMCP_ENABLE_WRITES", "true");
            Check(!WordContext.IsWritableTarget(doc, doc.Name, file),
                "only exact opt-in value 1 enables writes");

            Console.WriteLine($"PASS: {assertions} Word post-consent scope checks (no Office launched).");
        }
        finally
        {
            Environment.SetEnvironmentVariable("MSMCP_ENABLE_WRITES", priorWrite);
            Environment.SetEnvironmentVariable("MSMCP_ALLOWED_FILES", priorAllow);
        }
    }
}
