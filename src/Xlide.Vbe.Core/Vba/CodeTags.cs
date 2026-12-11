namespace Xlide.Vbe.Core.Vba;

/// <summary>
/// A structured comment tag extracted from VBA source text (#352):
/// <c>'TAG</c>, <c>'TAG|Category</c>, or <c>'TAG|Category|Subcategory</c>
/// (optional whitespace after the leading apostrophe, case-insensitive tag keyword,
/// optional trailing colon before the note text).
/// </summary>
public sealed record CodeTag(
    int Line,
    int Column,
    string Tag,
    string? Category,
    string? Subcategory,
    string Text);

/// <summary>
/// Pure scanner for structured VBA comment tags (<c>TODO</c>, <c>BUG</c>, <c>FIXME</c>,
/// <c>NOTE</c>, <c>HACK</c>, <c>TAG</c>) with optional pipe-separated category and subcategory.
/// Skips <c>'''</c> XML doc comments, string literals, and carried comment continuation lines.
/// </summary>
public static class CodeTags
{
    private static readonly string[] KnownTags = ["TODO", "BUG", "FIXME", "NOTE", "HACK", "TAG"];

    /// <summary>Scans a module's VBA source and returns every recognized comment tag in line order.</summary>
    public static IReadOnlyList<CodeTag> Scan(string? source)
    {
        if (string.IsNullOrEmpty(source) || !source.Contains('\''))
        {
            return [];
        }

        List<CodeTag>? found = null;
        var lineNumber = 0;
        var inCarriedComment = false;
        var pos = 0;

        while (pos < source.Length)
        {
            var lineStart = pos;
            var relEnd = source.AsSpan(pos).IndexOfAny('\r', '\n');
            var lineEnd = relEnd < 0 ? -1 : pos + relEnd;
            if (lineEnd < 0)
            {
                lineEnd = source.Length;
                pos = source.Length;
            }
            else
            {
                pos = source[lineEnd] == '\r' && lineEnd + 1 < source.Length && source[lineEnd + 1] == '\n'
                    ? lineEnd + 2
                    : lineEnd + 1;
            }

            lineNumber++;
            var line = source.AsSpan(lineStart, lineEnd - lineStart);

            if (inCarriedComment)
            {
                inCarriedComment = EndsWithLineContinuation(line);
                continue;
            }

            // Fast path: skip lines with no apostrophe and no line continuation.
            if (line.IndexOf('\'') < 0 && !EndsWithLineContinuation(line))
            {
                continue;
            }

            var commentOffset = FindCommentStart(line);
            if (commentOffset < 0)
            {
                continue;
            }

            var comment = line[commentOffset..];
            inCarriedComment = EndsWithLineContinuation(comment);

            // Only single-apostrophe comments (not XML doc comments `'''` and not `Rem`).
            if (comment.Length < 2 || comment[0] != '\'' || (comment.Length >= 3 && comment[1] == '\'' && comment[2] == '\''))
            {
                continue;
            }

            if (TryParseCommentTag(comment, lineNumber, commentOffset + 1, out var tag))
            {
                found ??= [];
                found.Add(tag);
            }
        }

        return found is null ? [] : found;
    }

    private static bool TryParseCommentTag(
        ReadOnlySpan<char> comment,
        int lineNumber,
        int commentColumn,
        out CodeTag tag)
    {
        tag = null!;

        // Skip leading apostrophe and optional spaces/tabs.
        var i = 1;
        while (i < comment.Length && (comment[i] == ' ' || comment[i] == '\t'))
        {
            i++;
        }

        if (i >= comment.Length)
        {
            return false;
        }

        var tagStart = i;

        // Match one of the known base tags case-insensitively.
        string? canonicalTag = null;
        foreach (var candidate in KnownTags)
        {
            if (comment.Length - i >= candidate.Length
                && comment.Slice(i, candidate.Length).Equals(candidate.AsSpan(), StringComparison.OrdinalIgnoreCase))
            {
                var after = i + candidate.Length;
                if (after == comment.Length
                    || comment[after] == '|'
                    || comment[after] == ':'
                    || comment[after] == ' '
                    || comment[after] == '\t')
                {
                    canonicalTag = candidate;
                    i = after;
                    break;
                }
            }
        }

        if (canonicalTag is null)
        {
            return false;
        }

        string? category = null;
        string? subcategory = null;

        // Optional |Category and |Subcategory segments.
        if (i < comment.Length && comment[i] == '|')
        {
            var catStart = i + 1;
            var catEnd = ScanSegmentEnd(comment, catStart);
            if (catEnd == catStart)
            {
                return false;
            }

            category = comment[catStart..catEnd].ToString();
            i = catEnd;

            if (i < comment.Length && comment[i] == '|')
            {
                var subStart = i + 1;
                var subEnd = ScanSegmentEnd(comment, subStart);
                if (subEnd == subStart)
                {
                    return false;
                }

                subcategory = comment[subStart..subEnd].ToString();
                i = subEnd;
            }
        }

        // The tag header must end cleanly at EOL, whitespace, or `:`.
        if (i < comment.Length && comment[i] != ' ' && comment[i] != '\t' && comment[i] != ':')
        {
            return false;
        }

        // Optional colon and whitespace before the note text.
        if (i < comment.Length && comment[i] == ':')
        {
            i++;
        }

        var text = comment[i..].Trim().ToString();
        tag = new CodeTag(lineNumber, commentColumn + tagStart, canonicalTag, category, subcategory, text);
        return true;
    }

    private static int ScanSegmentEnd(ReadOnlySpan<char> comment, int start)
    {
        var i = start;
        while (i < comment.Length)
        {
            var ch = comment[i];
            if (ch == '|' || ch == ':' || ch == ' ' || ch == '\t')
            {
                break;
            }

            i++;
        }

        return i;
    }

    /// <summary>
    /// Returns the index of the first VBA comment starter (<c>'</c> or <c>Rem</c>) outside string
    /// literals on <paramref name="line"/>, or -1 if the line has no comment.
    /// </summary>
    private static int FindCommentStart(ReadOnlySpan<char> line)
    {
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

                continue;
            }

            if (ch == '"')
            {
                inString = true;
                continue;
            }

            if (ch == '\'')
            {
                return i;
            }

            if ((ch == 'R' || ch == 'r')
                && i + 2 < line.Length
                && (line[i + 1] == 'E' || line[i + 1] == 'e')
                && (line[i + 2] == 'M' || line[i + 2] == 'm')
                && (i + 3 == line.Length || line[i + 3] == ' ' || line[i + 3] == '\t')
                && IsStatementStartBefore(line, i))
            {
                return i;
            }
        }

        return -1;
    }

    private static bool IsStatementStartBefore(ReadOnlySpan<char> line, int index)
    {
        for (var j = index - 1; j >= 0; j--)
        {
            var ch = line[j];
            if (ch == ' ' || ch == '\t')
            {
                continue;
            }

            return ch == ':';
        }

        return true;
    }

    private static bool EndsWithLineContinuation(ReadOnlySpan<char> text)
    {
        var end = text.Length;
        while (end > 0 && (text[end - 1] == ' ' || text[end - 1] == '\t'))
        {
            end--;
        }

        return end >= 2 && text[end - 1] == '_' && (text[end - 2] == ' ' || text[end - 2] == '\t');
    }
}
