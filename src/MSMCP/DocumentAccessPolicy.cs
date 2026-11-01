namespace MSMCP;

/// <summary>
/// Restricts document reads to saved, explicitly permitted local files.
/// By default no documents can be read.
/// </summary>
internal static class DocumentAccessPolicy
{
    internal const string EnvironmentVariable = "MSMCP_ALLOWED_FILES";

    // The vertical bar is invalid in Windows file names, so a delimited list
    // cannot be confused with a legitimate local file path.
    internal static bool HasAllowlist =>
        !string.IsNullOrWhiteSpace(Environment.GetEnvironmentVariable(EnvironmentVariable));

    internal static bool IsAllowed(string? fullName)
    {
        string? requested = Normalize(fullName);
        if (requested is null) return false;

        string? configuration = Environment.GetEnvironmentVariable(EnvironmentVariable);
        if (string.IsNullOrWhiteSpace(configuration)) return false;

        foreach (string entry in configuration.Split('|', StringSplitOptions.RemoveEmptyEntries))
        {
            string? permitted = Normalize(entry.Trim());
            if (permitted is not null &&
                string.Equals(permitted, requested, StringComparison.OrdinalIgnoreCase))
                return true;
        }

        return false;
    }

    private static string? Normalize(string? value)
    {
        if (string.IsNullOrWhiteSpace(value)) return null;
        try
        {
            // Unsaved Office documents and SharePoint/HTTP URLs are intentionally
            // not supported by the local-path allowlist.
            if (!Path.IsPathFullyQualified(value)) return null;
            return Path.GetFullPath(value).TrimEnd(
                Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        }
        catch (Exception ex) when (
            ex is ArgumentException or NotSupportedException or PathTooLongException)
        {
            return null;
        }
    }
}
