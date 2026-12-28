namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Identifies host startup and personal macro/template projects (such as any file inside Excel's
/// <c>XLSTART</c> or alternate startup directory regardless of filename or extension, or Word's
/// <c>STARTUP</c> folder and <c>Normal.dotm</c>) so the Explorer display setting
/// (<c>explorer.personalWorkbookMode</c>) applies uniformly (#514, #566).
/// </summary>
public static class StartupProjectClassifier
{
    /// <summary>
    /// Returns <see langword="true"/> when a project belongs to a host startup folder or is a
    /// canonical personal/global startup project for <paramref name="hostName"/>.
    /// </summary>
    public static bool IsStartupProject(
        string? savedPath,
        string? displayName,
        string? hostName,
        IReadOnlyList<string>? hostStartupDirectories = null
    )
    {
        var path = string.IsNullOrWhiteSpace(savedPath) ? null : savedPath.Trim();

        if (path is not null && hostStartupDirectories is { Count: > 0 })
        {
            for (var i = 0; i < hostStartupDirectories.Count; i++)
            {
                if (IsInsideDirectory(path, hostStartupDirectories[i]))
                {
                    return true;
                }
            }
        }

        if (string.Equals(hostName, "excel", StringComparison.OrdinalIgnoreCase))
        {
            if (path is not null && HasDirectorySegment(path, "XLSTART"))
            {
                return true;
            }

            var leaf = LeafName(path ?? displayName);
            return string.Equals(leaf, "PERSONAL.XLSB", StringComparison.OrdinalIgnoreCase)
                || string.Equals(leaf, "PERSONAL.XLS", StringComparison.OrdinalIgnoreCase);
        }

        if (string.Equals(hostName, "word", StringComparison.OrdinalIgnoreCase))
        {
            if (path is not null && (HasDirectoryPair(path, "Word", "STARTUP") || HasOfficeStartupDirectory(path)))
            {
                return true;
            }

            var leaf = LeafName(path ?? displayName);
            return string.Equals(leaf, "Normal.dotm", StringComparison.OrdinalIgnoreCase)
                || string.Equals(leaf, "Normal.dot", StringComparison.OrdinalIgnoreCase)
                || string.Equals(leaf, "NormalEmail.dotm", StringComparison.OrdinalIgnoreCase)
                || (path is null && string.Equals(leaf, "Normal", StringComparison.OrdinalIgnoreCase));
        }

        if (string.Equals(hostName, "project", StringComparison.OrdinalIgnoreCase))
        {
            var leaf = LeafName(path ?? displayName);
            return string.Equals(leaf, "Global.mpt", StringComparison.OrdinalIgnoreCase)
                || (path is null && string.Equals(leaf, "Global", StringComparison.OrdinalIgnoreCase));
        }

        return false;
    }

    /// <summary>
    /// Returns <see langword="true"/> when <paramref name="filePath"/> resides directly inside
    /// <paramref name="directoryPath"/> or any nested subdirectory under it.
    /// </summary>
    public static bool IsInsideDirectory(string? filePath, string? directoryPath)
    {
        if (string.IsNullOrWhiteSpace(filePath) || string.IsNullOrWhiteSpace(directoryPath))
        {
            return false;
        }

        var normalizedFile = NormalizePath(filePath);
        var normalizedDir = NormalizePath(directoryPath).TrimEnd('\\');

        if (normalizedDir.Length == 0 || normalizedFile.Length <= normalizedDir.Length + 1)
        {
            return false;
        }

        return normalizedFile.StartsWith(normalizedDir, StringComparison.OrdinalIgnoreCase)
            && normalizedFile[normalizedDir.Length] == '\\';
    }

    private static bool HasDirectorySegment(string filePath, string segment)
    {
        var dir = DirectoryPart(filePath);

        if (string.IsNullOrEmpty(dir))
        {
            return false;
        }

        var parts = dir.Split('\\', StringSplitOptions.RemoveEmptyEntries);

        for (var i = 0; i < parts.Length; i++)
        {
            if (string.Equals(parts[i], segment, StringComparison.OrdinalIgnoreCase))
            {
                return true;
            }
        }

        return false;
    }

    private static bool HasDirectoryPair(string filePath, string parentSegment, string childSegment)
    {
        var dir = DirectoryPart(filePath);

        if (string.IsNullOrEmpty(dir))
        {
            return false;
        }

        var parts = dir.Split('\\', StringSplitOptions.RemoveEmptyEntries);

        for (var i = 0; i + 1 < parts.Length; i++)
        {
            if (
                string.Equals(parts[i], parentSegment, StringComparison.OrdinalIgnoreCase)
                && string.Equals(parts[i + 1], childSegment, StringComparison.OrdinalIgnoreCase)
            )
            {
                return true;
            }
        }

        return false;
    }

    private static bool HasOfficeStartupDirectory(string filePath)
    {
        var dir = DirectoryPart(filePath);

        if (string.IsNullOrEmpty(dir))
        {
            return false;
        }

        var parts = dir.Split('\\', StringSplitOptions.RemoveEmptyEntries);

        for (var i = 0; i + 1 < parts.Length; i++)
        {
            if (
                parts[i].StartsWith("Office", StringComparison.OrdinalIgnoreCase)
                && string.Equals(parts[i + 1], "STARTUP", StringComparison.OrdinalIgnoreCase)
            )
            {
                return true;
            }
        }

        return false;
    }

    private static string DirectoryPart(string filePath)
    {
        var normalized = NormalizePath(filePath);
        var lastSep = normalized.LastIndexOf('\\');
        return lastSep > 0 ? normalized[..lastSep] : string.Empty;
    }

    private static string LeafName(string? pathOrName)
    {
        if (string.IsNullOrWhiteSpace(pathOrName))
        {
            return string.Empty;
        }

        var normalized = NormalizePath(pathOrName).TrimEnd('\\');
        var lastSep = normalized.LastIndexOf('\\');
        return lastSep >= 0 ? normalized[(lastSep + 1)..] : normalized;
    }

    private static string NormalizePath(string raw)
    {
        var trimmed = raw
            .Trim()
            .Replace('/', '\\');

        if (trimmed.StartsWith(@"\\?\UNC\", StringComparison.OrdinalIgnoreCase))
        {
            trimmed = @"\\" + trimmed[8..];
        }

        else if (trimmed.StartsWith(@"\\?\", StringComparison.Ordinal))
        {
            trimmed = trimmed[4..];
        }

        var isUnc = trimmed.StartsWith(@"\\", StringComparison.Ordinal);

        while (trimmed.IndexOf(@"\\", isUnc ? 2 : 0, StringComparison.Ordinal) is var dup && dup >= 0)
        {
            trimmed = trimmed.Remove(dup, 1);
        }

        if (trimmed.Contains("..", StringComparison.Ordinal) || trimmed.Contains(@"\.\", StringComparison.Ordinal))
        {
            try
            {
                return Path.GetFullPath(trimmed);
            }

            catch
            {
                // Fall back to cleaned raw string for non-local or synthetic paths.
            }
        }

        return trimmed;
    }
}
