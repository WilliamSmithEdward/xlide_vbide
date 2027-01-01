namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Derives a fallback display name from a project identity string when no explicit display mapping
/// is present, stripping only synthetic unsaved COM identities (<c>&lt;vbaName&gt;#&lt;hexPtr&gt;</c>)
/// without truncating real workbook filenames that contain <c>#</c> (such as <c>Report #1.xlsm</c>) (#670).
/// </summary>
public static class ProjectDisplayName
{
    public static string FromIdentity(string projectId)
    {
        ArgumentNullException.ThrowIfNull(projectId);

        if (projectId.Contains('\\') || projectId.Contains('/'))
        {
            return Path.GetFileName(projectId);
        }

        return TryStripSyntheticComSuffix(projectId, out var projectName) ? projectName : projectId;
    }

    /// <summary>
    /// Matches <c>ProjectReader</c>'s synthetic unsaved identity format
    /// (<c>$"{name.ToLowerInvariant()}#{comIdentity:x}"</c>): a non-empty VBA identifier prefix
    /// (no spaces, dots, or path separators) followed by <c>#</c> and at least 4 ASCII hex digits.
    /// </summary>
    public static bool TryStripSyntheticComSuffix(string projectId, out string stripped)
    {
        stripped = projectId;
        var hash = projectId.IndexOf('#', StringComparison.Ordinal);

        if (hash <= 0 || hash != projectId.LastIndexOf('#'))
        {
            return false;
        }

        var suffix = projectId.AsSpan(hash + 1);

        // User-mode COM IUnknown pointers on 32-bit/64-bit Windows are >= 0x10000 (>= 5 hex digits);
        // requiring >= 4 hex digits and zero dots/spaces cleanly excludes filenames like "Book #1.xlsm"
        // or "Report #2".
        if (suffix.Length < 4)
        {
            return false;
        }

        foreach (var ch in suffix)
        {
            if (!Uri.IsHexDigit(ch))
            {
                return false;
            }
        }

        var prefix = projectId.AsSpan(0, hash);

        foreach (var ch in prefix)
        {
            if (char.IsWhiteSpace(ch) || ch == '.')
            {
                return false;
            }
        }

        stripped = projectId[..hash];
        return true;
    }
}
