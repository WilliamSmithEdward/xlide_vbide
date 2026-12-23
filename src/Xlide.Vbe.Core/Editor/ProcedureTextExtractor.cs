using System.Text;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Editor;

/// <summary>
/// Extracts the full plain-text source of a VBA Sub, Function, or Property procedure from a
/// module's text, including immediately attached leading comments, for plain-text drag-and-drop.
/// </summary>
public static partial class ProcedureTextExtractor
{
    [GeneratedRegex(
        @"^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(Sub|Function|Property\s+(?:Get|Let|Set))\s+([\p{L}][\p{L}\p{N}\p{M}_]*)",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex HeaderRegex();

    [GeneratedRegex(
        @"(?:^|:)\s*(?:(?:\d+|[\p{L}_][\p{L}\p{N}\p{M}_]*:)\s*)?End\s+(?:Sub|Function|Property)\b",
        RegexOptions.IgnoreCase | RegexOptions.CultureInvariant
    )]
    private static partial Regex EndRegex();

    [GeneratedRegex(@"^\s*(?:'|Rem(?:\s|$))", RegexOptions.IgnoreCase | RegexOptions.CultureInvariant)]
    private static partial Regex CommentRegex();

    /// <summary>
    /// Extracts the procedure starting at 1-based <paramref name="headerLine"/> (or matching
    /// <paramref name="memberName"/> if the line shifted slightly). Returns <c>null</c> if no
    /// procedure header is found.
    /// </summary>
    public static string? Extract(string moduleSource, int headerLine, string? memberName = null)
    {
        if (string.IsNullOrEmpty(moduleSource) || headerLine < 1)
        {
            return null;
        }

        var lines = moduleSource
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace("\r", "\n", StringComparison.Ordinal)
            .Split('\n');

        if (lines.Length == 0)
        {
            return null;
        }

        var headerIndex = ResolveHeaderIndex(lines, headerLine - 1, memberName);

        if (headerIndex < 0)
        {
            return null;
        }

        // Include contiguous leading comment lines directly attached to the procedure header.
        var startIndex = headerIndex;

        while (startIndex > 0 && CommentRegex().IsMatch(lines[startIndex - 1]))
        {
            startIndex--;
        }

        var headerMatch = HeaderRegex().Match(lines[headerIndex]);
        var tail = headerMatch.Success
            ? StripStringsAndComments(lines[headerIndex].AsSpan(headerMatch.Index + headerMatch.Length))
            : string.Empty;

        var endIndex = headerIndex;

        if (!EndRegex().IsMatch(tail))
        {
            for (var i = headerIndex + 1; i < lines.Length; i++)
            {
                if (HeaderRegex().IsMatch(lines[i]))
                {
                    // Guard against malformed code missing an End statement.
                    endIndex = i - 1;
                    break;
                }

                endIndex = i;

                if (EndRegex().IsMatch(StripStringsAndComments(lines[i])))
                {
                    break;
                }
            }
        }

        var sb = new StringBuilder();

        for (var i = startIndex; i <= endIndex; i++)
        {
            if (i > startIndex)
            {
                sb.Append("\r\n");
            }

            sb.Append(lines[i]);
        }

        return sb.ToString();
    }

    private static int ResolveHeaderIndex(string[] lines, int preferredIndex, string? memberName)
    {
        if (preferredIndex >= 0 && preferredIndex < lines.Length)
        {
            var match = HeaderRegex().Match(lines[preferredIndex]);

            if (
                match.Success
                && (string.IsNullOrEmpty(memberName)
                    || string.Equals(match.Groups[2].Value, memberName, StringComparison.OrdinalIgnoreCase))
            )
            {
                return preferredIndex;
            }
        }

        if (!string.IsNullOrEmpty(memberName))
        {
            var bestIndex = -1;
            var bestDist = int.MaxValue;

            for (var i = 0; i < lines.Length; i++)
            {
                var match = HeaderRegex().Match(lines[i]);

                if (
                    match.Success
                    && string.Equals(match.Groups[2].Value, memberName, StringComparison.OrdinalIgnoreCase)
                )
                {
                    var dist = Math.Abs(i - preferredIndex);

                    if (dist < bestDist)
                    {
                        bestDist = dist;
                        bestIndex = i;
                    }
                }
            }

            if (bestIndex >= 0)
            {
                return bestIndex;
            }
        }

        if (preferredIndex >= 0 && preferredIndex < lines.Length && HeaderRegex().IsMatch(lines[preferredIndex]))
        {
            return preferredIndex;
        }

        return -1;
    }

    private static string StripStringsAndComments(ReadOnlySpan<char> line)
    {
        var sb = new StringBuilder(line.Length);
        var inString = false;

        for (var i = 0; i < line.Length; i++)
        {
            var ch = line[i];

            if (inString)
            {
                if (ch == '"')
                {
                    if (i + 1 < line.Length && line[i + 1] == '"')
                    {
                        i++;
                    }

                    else
                    {
                        inString = false;
                    }
                }

                sb.Append(' ');
                continue;
            }

            if (ch == '"')
            {
                inString = true;
                sb.Append(' ');
                continue;
            }

            if (ch == '\'')
            {
                break;
            }

            sb.Append(ch);
        }

        return sb.ToString();
    }
}
