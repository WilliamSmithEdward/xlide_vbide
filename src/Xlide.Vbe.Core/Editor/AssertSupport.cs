using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Pure comparison and front-matter preservation helpers for the generated <c>XlideAssert</c>
/// test support module.
///
/// Developers may place organizational annotations or doc comments (such as <c>'@Folder("...")</c>
/// or <c>'''&lt;summary&gt;</c>) above the generated revision banner. Those lines survive updates
/// and do not cause the module to be flagged as outdated.
/// </summary>
public static partial class AssertSupport
{
    [GeneratedRegex(@"^'\s*XLIDE test support module,\s*revision\s*(?<revision>\d+)\.",
        RegexOptions.Multiline | RegexOptions.IgnoreCase)]
    private static partial Regex SupportRevision();

    /// <summary>
    /// The revision the module's own stamp claims, or 0 for a copy from before stamps existed.
    /// </summary>
    public static int RevisionOf(string source)
    {
        var stamp = SupportRevision().Match(source);
        return stamp.Success && int.TryParse(stamp.Groups["revision"].Value, out var revision) ? revision : 0;
    }

    /// <summary>
    /// Returns "missing", "outdated", or "installed" by comparing <paramref name="held"/> against
    /// <paramref name="expectedSource"/>. Valid comment/annotation front-matter above the revision
    /// banner is ignored when comparing the generated body.
    /// </summary>
    public static string SupportStateOf(string? held, string expectedSource)
    {
        if (held is null)
        {
            return "missing";
        }

        if (RevisionOf(held) != RevisionOf(expectedSource))
        {
            return "outdated";
        }

        var bodyToCompare = TryStripValidFrontMatter(held, out var bodyFromBanner)
            ? bodyFromBanner
            : held;

        return string.Equals(Normalized(bodyToCompare), Normalized(expectedSource), StringComparison.OrdinalIgnoreCase)
            ? "installed"
            : "outdated";
    }

    /// <summary>
    /// Prepends any valid comment/annotation front-matter from <paramref name="existingSource"/>
    /// above <paramref name="generatedSource"/> so organizational headers survive updates.
    /// </summary>
    public static string MergeFrontMatter(string? existingSource, string generatedSource)
    {
        var frontMatter = ExtractFrontMatter(existingSource);
        return frontMatter.Length == 0
            ? generatedSource
            : frontMatter + generatedSource;
    }

    /// <summary>
    /// Extracts leading comment, annotation, and blank lines above the generated revision banner
    /// (or above the first code/Option Explicit line for pre-banner copies), excluding host-injected
    /// <c>Attribute</c> and <c>Option Compare</c> lines. Returns empty if no valid front-matter exists.
    /// </summary>
    public static string ExtractFrontMatter(string? existingSource)
    {
        if (string.IsNullOrEmpty(existingSource))
        {
            return string.Empty;
        }

        var normalized = existingSource
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n');
        var lines = normalized.Split('\n');

        var bannerLine = FindBannerLineIndex(lines);
        if (bannerLine == 0)
        {
            return string.Empty;
        }

        var kept = new List<string>();
        var limit = bannerLine > 0 ? bannerLine : lines.Length;
        for (var i = 0; i < limit; i++)
        {
            var line = lines[i];
            var trimmed = line.TrimStart();

            if (IsHostManagedPreamble(trimmed))
            {
                continue;
            }

            if (trimmed.Length == 0 || IsCommentLine(trimmed))
            {
                kept.Add(line);
                continue;
            }

            // When a banner exists, non-comment code before the banner invalidates front-matter.
            // For pre-banner copies (bannerLine < 0), stop at the first code/Option line.
            if (bannerLine > 0)
            {
                return string.Empty;
            }

            break;
        }

        if (!kept.Any(line => line.Trim().Length > 0))
        {
            return string.Empty;
        }

        return string.Join("\r\n", kept) + "\r\n";
    }

    private static bool TryStripValidFrontMatter(string source, out string bodyFromBanner)
    {
        var normalized = source
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n');
        var lines = normalized.Split('\n');

        var bannerLine = FindBannerLineIndex(lines);
        if (bannerLine <= 0)
        {
            bodyFromBanner = source;
            return false;
        }

        for (var i = 0; i < bannerLine; i++)
        {
            var trimmed = lines[i].TrimStart();
            if (trimmed.Length == 0 || IsCommentLine(trimmed) || IsHostManagedPreamble(trimmed))
            {
                continue;
            }

            bodyFromBanner = source;
            return false;
        }

        bodyFromBanner = string.Join('\n', lines.Skip(bannerLine));
        return true;
    }

    private static int FindBannerLineIndex(string[] lines)
    {
        for (var i = 0; i < lines.Length; i++)
        {
            if (SupportRevision().IsMatch(lines[i]))
            {
                return i;
            }
        }

        return -1;
    }

    private static bool IsHostManagedPreamble(string trimmedStart) =>
        trimmedStart.StartsWith("Attribute ", StringComparison.OrdinalIgnoreCase)
        || trimmedStart.StartsWith("Option Compare", StringComparison.OrdinalIgnoreCase);

    private static bool IsCommentLine(string trimmedStart) =>
        trimmedStart.StartsWith('\'')
        || (trimmedStart.StartsWith("Rem", StringComparison.OrdinalIgnoreCase)
            && (trimmedStart.Length == 3 || char.IsWhiteSpace(trimmedStart[3])));

    /// <summary>EOL-normalized, attribute and Option Compare lines dropped, trimmed.</summary>
    internal static string Normalized(string source) =>
        string.Join('\n', source
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n')
            .Split('\n')
            .Where(line => !IsHostManagedPreamble(line.TrimStart())))
        .Trim();
}
