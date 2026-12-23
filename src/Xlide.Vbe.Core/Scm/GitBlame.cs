using System.Globalization;
using Xlide.Vbe.Core.Sync;

namespace Xlide.Vbe.Core.Scm;

/// <summary>Who last touched one line, in the numbering of the text it was read from.</summary>
/// <param name="ShortHash">The abbreviated hash; the wire calls it `short`.</param>
/// <param name="When">The author date, ISO 8601 with its offset.</param>
/// <param name="Summary">The commit's subject.</param>
public sealed record BlameLine(int Line, string Hash, string ShortHash, string Author, string When, string Summary);

/// <summary>
/// Blame in the editor's numbering: committed lines, and the live lines no commit holds.
/// </summary>
public sealed record BlameMap(IReadOnlyList<BlameLine> Lines, IReadOnlyList<int> Uncommitted);

/// <summary>Reads `git blame --porcelain` output and maps it onto the live module.</summary>
public static class GitBlame
{
    /// <summary>
    /// Parses the porcelain into one entry per FINAL line, the file's own numbering. A group
    /// opens with a header of hash, original line and final line (and a count), carries the
    /// commit's facts the first time git mentions it (and often again), and ends with the line's
    /// text behind a tab. `boundary`, `previous` and `filename` are read past. ShortHash is the
    /// first seven characters of the hash.
    /// </summary>
    public static IReadOnlyList<BlameLine> ParsePorcelain(string output)
    {
        ArgumentNullException.ThrowIfNull(output);

        var lines = new List<BlameLine>();
        var facts = new Dictionary<string, CommitFacts>(StringComparer.Ordinal);
        string? hash = null;
        var finalLine = 0;

        foreach (var raw in output.Split('\n'))
        {
            var line = raw.TrimEnd('\r');

            if (line.StartsWith('\t'))
            {
                if (hash is not null)
                {
                    var known = facts[hash];
                    lines.Add(
                        new BlameLine(finalLine, hash, known.ShortHash, known.Author, known.When(), known.Summary)
                    );
                    hash = null;
                }

                continue;
            }

            if (line.Length == 0)
            {
                continue;
            }

            if (Header(line.AsSpan()) is var(headerHash, headerLine))
            {
                hash = headerHash;
                finalLine = headerLine;

                if (!facts.ContainsKey(hash))
                {
                    facts[hash] = new CommitFacts(hash);
                }

                continue;
            }

            if (hash is null)
            {
                continue;
            }

            var space = line.IndexOf(' ', StringComparison.Ordinal);
            var key = space < 0 ? line : line[..space];
            var value = space < 0 ? string.Empty : line[(space + 1)..];
            var current = facts[hash];

            switch (key)
            {
                case "author":
                    current.Author = value;
                    break;

                case "author-time":
                    current.Seconds = Seconds(value);
                    break;

                case "author-tz":
                    current.Zone = value;
                    break;

                case "summary":
                    current.Summary = value;
                    break;

                default:
                    break;
            }
        }

        return lines;
    }

    /// <summary>
    /// Maps the file's lines onto the live text with the comparison the rows are drawn with: an
    /// Equal pair carries the file line's blame to the live line, and every other live line -
    /// added, rewritten, or a pair that was never committed - is uncommitted. One mechanism
    /// accounts for the attribute header the file carries and the module does not, for an
    /// attribute line inside a procedure, and for local edits. Lines come back in live numbering,
    /// ascending.
    /// </summary>
    public static BlameMap MapToLive(IReadOnlyList<BlameLine> fileLines, string fileText, string liveText)
    {
        ArgumentNullException.ThrowIfNull(fileLines);
        ArgumentNullException.ThrowIfNull(fileText);
        ArgumentNullException.ThrowIfNull(liveText);

        var byFileLine = new Dictionary<int, BlameLine>();

        foreach (var line in fileLines)
        {
            byFileLine[line.Line] = line;
        }

        var lines = new List<BlameLine>();
        var uncommitted = new List<int>();

        // Strip exported headers and hidden in-body Attribute lines before diffing against the
        // live editor text, keeping a 1-based line map back into fileText. Leaving those lines in
        // stops ModuleSync.Diff's common-head trim at line 0, so edits past line 2,000 fall into
        // the over-cap path and mark the whole module uncommitted.
        var normalisedLive = ModuleSync
            .NormaliseEol(liveText)
            .TrimEnd('\n');
        var (strippedFile, originalLines) = StripHiddenLines(
            ModuleSync
                .NormaliseEol(fileText)
                .TrimEnd('\n'),
            FirstLineIsBlank(normalisedLive)
        );

        var comparison = ModuleSync.Diff(strippedFile, normalisedLive);

        foreach (var pair in comparison)
        {
            if (pair.RightNumber is not int live)
            {
                continue;
            }

            if (
                pair.Kind == DiffKind.Equal
                && pair.LeftNumber is int strippedLine
                && strippedLine >= 1
                && strippedLine <= originalLines.Count
                && byFileLine.TryGetValue(originalLines[strippedLine - 1], out var blame)
            )
            {
                lines.Add(blame with { Line = live });
            }

            else
            {
                uncommitted.Add(live);
            }
        }

        lines.Sort((left, right) => left.Line.CompareTo(right.Line));
        uncommitted.Sort();
        return new BlameMap(lines, uncommitted);
    }

    private static bool FirstLineIsBlank(string normalisedText)
    {
        if (normalisedText.Length == 0)
        {
            return false;
        }

        var newline = normalisedText.IndexOf('\n');
        var first = newline < 0 ? normalisedText.AsSpan() : normalisedText.AsSpan(0, newline);
        return first.Trim().IsEmpty;
    }

    /// <summary>
    /// Drops exported header preambles, header-gap blanks, and hidden Attribute lines while
    /// recording each surviving line's 1-based line number in <paramref name="normalisedFile"/>.
    /// </summary>
    private static (string Text, List<int> OriginalLines) StripHiddenLines(
        string normalisedFile,
        bool liveStartsWithBlank
    )
    {
        if (normalisedFile.Length == 0)
        {
            return (string.Empty, []);
        }

        var kept = new List<string>();
        var numbers = new List<int>();
        var leadingBlanks = new List<(string Text, int Number)>();
        var stillInHeader = true;
        var header = new ModuleSync.HeaderPreambleScanner();

        var lineNumber = 0;
        var start = 0;

        while (start <= normalisedFile.Length)
        {
            var end = normalisedFile.IndexOf('\n', start);
            string line;

            if (end < 0)
            {
                line = normalisedFile[start..];
                start = normalisedFile.Length + 1;
            }

            else
            {
                line = normalisedFile[start..end];
                start = end + 1;
            }

            lineNumber++;

            if (stillInHeader)
            {
                if (header.IsHeaderLine(line.AsSpan()))
                {
                    leadingBlanks.Clear();
                    continue;
                }

                if (ModuleSync.IsAttributeLine(line))
                {
                    leadingBlanks.Clear();
                    continue;
                }

                if (
                    line
                        .AsSpan()
                        .Trim().IsEmpty
                )
                {
                    leadingBlanks.Add((line, lineNumber));
                    continue;
                }

                stillInHeader = false;

                if (liveStartsWithBlank && leadingBlanks.Count > 0)
                {
                    foreach (var blank in leadingBlanks)
                    {
                        kept.Add(blank.Text);
                        numbers.Add(blank.Number);
                    }
                }

                leadingBlanks.Clear();
                kept.Add(line);
                numbers.Add(lineNumber);
                continue;
            }

            if (ModuleSync.IsAttributeLine(line))
            {
                continue;
            }

            kept.Add(line);
            numbers.Add(lineNumber);
        }

        return (kept.Count == 0 ? string.Empty : string.Join('\n', kept), numbers);
    }

    /// <summary>
    /// author-time as git prints it: seconds since the epoch, or zero when unreadable.
    /// </summary>
    private static long Seconds(string value) =>
        long.TryParse(value, NumberStyles.Integer, CultureInfo.InvariantCulture, out var seconds) ? seconds : 0;

    /// <summary>The hash and final line of a group header, or null for any other line.</summary>
    private static (string Hash, int FinalLine)? Header(ReadOnlySpan<char> line)
    {
        // Fast-reject metadata lines ("filename ...", "author ...", etc.) without allocating.
        if (line.Length < 44 || (!char.IsAsciiHexDigitLower(line[0]) && !char.IsAsciiDigit(line[0])))
        {
            return null;
        }

        var firstSpace = line.IndexOf(' ');

        if (firstSpace < 40)
        {
            return null;
        }

        var hashSpan = line[..firstSpace];

        foreach (var letter in hashSpan)
        {
            if (!char.IsAsciiHexDigitLower(letter) && !char.IsAsciiDigit(letter))
            {
                return null;
            }
        }

        var rest = line[(firstSpace + 1)..];
        var secondSpace = rest.IndexOf(' ');

        if (secondSpace <= 0)
        {
            return null;
        }

        var origSpan = rest[..secondSpace];
        var afterOrig = rest[(secondSpace + 1)..];
        var thirdSpace = afterOrig.IndexOf(' ');
        ReadOnlySpan<char> finalSpan;

        if (thirdSpace < 0)
        {
            finalSpan = afterOrig;
        }

        else
        {
            finalSpan = afterOrig[..thirdSpace];
            var fourthPart = afterOrig[(thirdSpace + 1)..];

            // A header has 3 or 4 space-separated tokens, never 5+.
            if (fourthPart.IndexOf(' ') >= 0)
            {
                return null;
            }
        }

        var culture = CultureInfo.InvariantCulture;
        return int.TryParse(origSpan, NumberStyles.None, culture, out _)
            && int.TryParse(finalSpan, NumberStyles.None, culture, out var finalLine)
            ? (new string(hashSpan), finalLine)
            : null;
    }

    /// <summary>What the porcelain says about one commit, filled in as its lines arrive.</summary>
    private sealed class CommitFacts(string hash)
    {
        private long _seconds;
        private string _zone = "+0000";
        private string? _cachedWhen;

        public string ShortHash { get; } = hash.Length > 7 ? hash[..7] : hash;
        public string Author { get; set; } = string.Empty;

        public long Seconds
        {
            get => _seconds;
            set
            {
                if (_seconds != value)
                {
                    _seconds = value;
                    _cachedWhen = null;
                }
            }
        }

        public string Zone
        {
            get => _zone;
            set
            {
                if (!string.Equals(_zone, value, StringComparison.Ordinal))
                {
                    _zone = value;
                    _cachedWhen = null;
                }
            }
        }

        public string Summary { get; set; } = string.Empty;

        /// <summary>
        /// author-time and author-tz as one ISO 8601 stamp in the author's own offset.
        /// </summary>
        public string When()
        {
            if (_cachedWhen is not null)
            {
                return _cachedWhen;
            }

            var culture = CultureInfo.InvariantCulture;
            var offset = TimeSpan.Zero;

            if (
                _zone.Length == 5
                && (_zone[0] == '+' || _zone[0] == '-')
                && int.TryParse(_zone.AsSpan(1, 2), NumberStyles.None, culture, out var hours)
                && int.TryParse(_zone.AsSpan(3, 2), NumberStyles.None, culture, out var minutes)
                && hours <= 14
                && minutes < 60
                && (hours < 14 || minutes == 0)
            )
            {
                offset = new TimeSpan(hours, minutes, 0);

                if (_zone[0] == '-')
                {
                    offset = offset.Negate();
                }
            }

            var clamped = Math.Clamp(
                _seconds,
                DateTimeOffset.MinValue.ToUnixTimeSeconds(),
                DateTimeOffset.MaxValue.ToUnixTimeSeconds()
            );
            var utc = DateTimeOffset.FromUnixTimeSeconds(clamped);

            if (
                utc.UtcTicks + offset.Ticks < DateTime.MinValue.Ticks
                || utc.UtcTicks + offset.Ticks > DateTime.MaxValue.Ticks
            )
            {
                offset = TimeSpan.Zero;
            }

            // Z for a zero offset, as git's own %aI spells it, so a commit's date reads the same
            // from the log and from blame.
            _cachedWhen = utc
                .ToOffset(offset)
                .ToString(
                    offset == TimeSpan.Zero ? "yyyy-MM-dd'T'HH:mm:ss'Z'" : "yyyy-MM-dd'T'HH:mm:ssK",
                    CultureInfo.InvariantCulture
                );
            return _cachedWhen;
        }
    }
}
