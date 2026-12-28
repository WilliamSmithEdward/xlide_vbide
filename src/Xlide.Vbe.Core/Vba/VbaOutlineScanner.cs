using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;

namespace Xlide.Vbe.Core.Vba;

/// <summary>
/// One top-level declaration extracted by <see cref="VbaOutlineScanner"/>, matching the Explorer
/// outline shape served by the analysis engine.
/// </summary>
public sealed record VbaOutlineItem(string Name, string Kind, int Line, int EndLine, string Visibility);

/// <summary>
/// Lightweight, AOT-safe local VBA outline scanner used as an instant fallback whenever the
/// background analysis engine is still starting, busy, timed out, or unavailable (#562).
///
/// Extracts the same Explorer-visible declaration kinds as <c>engine/src/outline.ts</c>
/// (<c>Sub</c>, <c>Function</c>, <c>Property Get/Let/Set</c>, <c>Enum</c>, <c>Type</c>, and
/// module-level <c>Const</c>) with matching default visibility rules and full Unicode identifier
/// support. Never throws on malformed or mid-edit VBA.
/// </summary>
public static partial class VbaOutlineScanner
{
    private const RegexOptions Options = RegexOptions.IgnoreCase | RegexOptions.CultureInvariant;

    [GeneratedRegex(
        @"^\s*(?:(?<vis>Public|Private|Friend|Global)\s+(?:Static\s+)?|Static\s+(?:(?<vis>Public|Private|Friend|Global)\s+)?)?(?<kind>Sub|Function|Property\s+(?:Get|Let|Set))\s+(?<name>[\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])",
        Options
    )]
    private static partial Regex ProcHeaderRegex();

    [GeneratedRegex(
        @"(?:^|:)\s*(?:(?:\d+|[\p{L}_][\p{L}\p{M}\p{N}_]*:)\s*)?End\s+(?<kind>Sub|Function|Property)\b",
        Options
    )]
    private static partial Regex ProcEndRegex();

    [GeneratedRegex(
        @"^\s*(?:(?<vis>Public|Private|Friend|Global)\s+)?(?<kind>Enum|Type)\s+(?<name>[\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])",
        Options
    )]
    private static partial Regex BlockHeaderRegex();

    [GeneratedRegex(@"(?:^|:)\s*End\s+(?<kind>Enum|Type)\b", Options)]
    private static partial Regex BlockEndRegex();

    [GeneratedRegex(@"^\s*(?:(?<vis>Public|Private|Friend|Global|Dim)\s+)?Const\s+(?<rest>.+)$", Options)]
    private static partial Regex ConstHeaderRegex();

    [GeneratedRegex(@"^(?<name>[\p{L}_][\p{L}\p{M}\p{N}_]*)(?![\p{L}\p{M}\p{N}_])", Options)]
    private static partial Regex LeadingIdentifierRegex();

    /// <summary>
    /// Scans <paramref name="source"/> for Explorer-visible top-level VBA declarations in source
    /// order. Returns an empty array when <paramref name="source"/> is null or blank.
    /// </summary>
    public static VbaOutlineItem[] Scan(string? source)
    {
        if (string.IsNullOrWhiteSpace(source))
        {
            return [];
        }

        var lines = SplitLines(source);

        if (lines.Length == 0)
        {
            return [];
        }

        var items = new List<VbaOutlineItem>();
        var openProcIndex = -1;
        string? openBlockKind = null;
        var openBlockIndex = -1;

        for (var i = 0; i < lines.Length; i++)
        {
            var startLine = i + 1;
            var logical = ReadLogicalLine(lines, ref i);
            var endLine = i + 1;
            var code = StripStringsAndComments(logical);
            var trimmed = code.Trim();

            if (trimmed.Length == 0 || trimmed[0] == '#')
            {
                continue;
            }

            if (openBlockKind is not null)
            {
                var blockEnd = BlockEndRegex().Match(trimmed);

                if (
                    blockEnd.Success
                    && string.Equals(blockEnd.Groups["kind"].Value, openBlockKind, StringComparison.OrdinalIgnoreCase)
                )
                {
                    if (openBlockIndex >= 0)
                    {
                        items[openBlockIndex] = items[openBlockIndex] with { EndLine = endLine };
                    }

                    openBlockKind = null;
                    openBlockIndex = -1;
                    continue;
                }

                // Recover if an unclosed Type/Enum runs straight into a new procedure header.
                if (ProcHeaderRegex().IsMatch(trimmed))
                {
                    if (openBlockIndex >= 0)
                    {
                        items[openBlockIndex] = items[openBlockIndex] with
                        {
                            EndLine = Math.Max(items[openBlockIndex].Line, startLine - 1)
                        };
                    }

                    openBlockKind = null;
                    openBlockIndex = -1;
                }

                else
                {
                    continue;
                }
            }

            if (openProcIndex >= 0)
            {
                if (ProcEndRegex().IsMatch(trimmed))
                {
                    items[openProcIndex] = items[openProcIndex] with { EndLine = endLine };
                    openProcIndex = -1;
                    continue;
                }

                // A new procedure header inside an unclosed procedure closes the previous one
                // on the preceding line, matching procedureat.ts and the analyzer's recovery.
                var nestedHeader = ProcHeaderRegex().Match(trimmed);

                if (nestedHeader.Success)
                {
                    items[openProcIndex] = items[openProcIndex] with
                    {
                        EndLine = Math.Max(items[openProcIndex].Line, startLine - 1)
                    };
                    openProcIndex = AddProcedure(items, nestedHeader, trimmed, startLine, endLine);
                }

                continue;
            }

            var procMatch = ProcHeaderRegex().Match(trimmed);

            if (procMatch.Success)
            {
                openProcIndex = AddProcedure(items, procMatch, trimmed, startLine, endLine);
                continue;
            }

            var blockMatch = BlockHeaderRegex().Match(trimmed);

            if (blockMatch.Success)
            {
                var kind = string.Equals(blockMatch.Groups["kind"].Value, "Enum", StringComparison.OrdinalIgnoreCase)
                    ? "Enum"
                    : "Type";
                var vis = NormalizeVisibility(blockMatch.Groups["vis"].Value, "Public");
                var name = blockMatch.Groups["name"].Value;
                items.Add(new VbaOutlineItem(name, kind, startLine, endLine, vis));
                var tail = trimmed[(blockMatch.Index + blockMatch.Length)..];

                if (!BlockEndRegex().IsMatch(tail))
                {
                    openBlockKind = kind;
                    openBlockIndex = items.Count - 1;
                }

                continue;
            }

            var constMatch = ConstHeaderRegex().Match(trimmed);

            if (constMatch.Success)
            {
                var vis = NormalizeVisibility(constMatch.Groups["vis"].Value, "Private");
                var rest = constMatch.Groups["rest"].Value;

                foreach (var constName in ExtractConstNames(rest))
                {
                    items.Add(new VbaOutlineItem(constName, "Const", startLine, endLine, vis));
                }
            }
        }

        if (openProcIndex >= 0)
        {
            items[openProcIndex] = items[openProcIndex] with { EndLine = lines.Length };
        }

        if (openBlockIndex >= 0)
        {
            items[openBlockIndex] = items[openBlockIndex] with { EndLine = lines.Length };
        }

        return [.. items];
    }

    private static int AddProcedure(
        List<VbaOutlineItem> items,
        Match match,
        string trimmedCode,
        int startLine,
        int endLine
    )
    {
        var kind = NormalizeProcedureKind(match.Groups["kind"].Value);
        var vis = NormalizeVisibility(match.Groups["vis"].Value, "Public");
        var name = match.Groups["name"].Value;
        items.Add(new VbaOutlineItem(name, kind, startLine, endLine, vis));

        var tail = trimmedCode[(match.Index + match.Length)..];
        return ProcEndRegex().IsMatch(tail) ? -1 : items.Count - 1;
    }

    private static string NormalizeProcedureKind(string raw)
    {
        if (raw.StartsWith("Sub", StringComparison.OrdinalIgnoreCase))
        {
            return "Sub";
        }

        if (raw.StartsWith("Function", StringComparison.OrdinalIgnoreCase))
        {
            return "Function";
        }

        if (raw.EndsWith("Get", StringComparison.OrdinalIgnoreCase))
        {
            return "Property Get";
        }

        if (raw.EndsWith("Let", StringComparison.OrdinalIgnoreCase))
        {
            return "Property Let";
        }

        return "Property Set";
    }

    private static string NormalizeVisibility(string raw, string fallback)
    {
        if (string.IsNullOrEmpty(raw))
        {
            return fallback;
        }

        if (
            string.Equals(raw, "Private", StringComparison.OrdinalIgnoreCase)
            || string.Equals(raw, "Dim", StringComparison.OrdinalIgnoreCase)
        )
        {
            return "Private";
        }

        if (string.Equals(raw, "Friend", StringComparison.OrdinalIgnoreCase))
        {
            return "Friend";
        }

        if (
            string.Equals(raw, "Public", StringComparison.OrdinalIgnoreCase)
            || string.Equals(raw, "Global", StringComparison.OrdinalIgnoreCase)
        )
        {
            return "Public";
        }

        return fallback;
    }

    private static List<string> ExtractConstNames(string rest)
    {
        var names = new List<string>();
        var depth = 0;
        var segmentStart = 0;

        for (var i = 0; i <= rest.Length; i++)
        {
            var atEnd = i == rest.Length;
            var ch = atEnd ? ',' : rest[i];

            if (!atEnd)
            {
                if (ch == '(')
                {
                    depth++;
                    continue;
                }

                if (ch == ')')
                {
                    if (depth > 0)
                    {
                        depth--;
                    }

                    continue;
                }

                if (ch == ':' && depth == 0)
                {
                    // Colon ends the Const statement on a multi-statement line.
                    atEnd = true;
                }
            }

            if ((ch == ',' && depth == 0) || atEnd)
            {
                var segment = rest[segmentStart..i].Trim();
                var m = LeadingIdentifierRegex().Match(segment);

                if (m.Success)
                {
                    names.Add(m.Groups["name"].Value);
                }

                if (!atEnd && ch == ':')
                {
                    break;
                }

                segmentStart = i + 1;

                if (atEnd)
                {
                    break;
                }
            }
        }

        return names;
    }

    private static string[] SplitLines(string source) =>
        source
            .Replace("\r\n", "\n", StringComparison.Ordinal)
            .Replace('\r', '\n')
            .Split('\n');

    private static string ReadLogicalLine(string[] lines, ref int index)
    {
        var first = lines[index];

        if (!DeclarationSyntax.HasLineContinuation(first))
        {
            return first;
        }

        var sb = new StringBuilder(first.Length * 2);

        while (true)
        {
            var current = lines[index];
            var stripped = StripStringsAndComments(current);

            if (DeclarationSyntax.EndsWithLineContinuation(stripped) && index + 1 < lines.Length)
            {
                var trimmedEnd = stripped.TrimEnd();
                // Drop the trailing '_' continuation marker while keeping one space separator.
                sb.Append(trimmedEnd[..^1]);
                sb.Append(' ');
                index++;
                continue;
            }

            sb.Append(current);
            break;
        }

        return sb.ToString();
    }

    private static string StripStringsAndComments(ReadOnlySpan<char> line)
    {
        var trimmed = line.TrimStart();

        if (trimmed.IsEmpty || trimmed[0] == '\'')
        {
            return string.Empty;
        }

        if (
            trimmed.StartsWith("Rem", StringComparison.OrdinalIgnoreCase)
            && (trimmed.Length == 3 || char.IsWhiteSpace(trimmed[3]))
        )
        {
            return string.Empty;
        }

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
